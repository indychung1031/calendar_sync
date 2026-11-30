"""
Outlook ↔ Google 캘린더 양방향 동기화 진입점.

사용법:
  python main.py --login               # Google 대화형 로그인 (브라우저). 토큰만 저장
  python main.py --dry-run             # 미리 보기: 실제 변경·상태 저장 없이 예정 작업 출력
  python main.py --record-fingerprint  # 현재 Google 계정·Outlook 저장소를 기준 지문으로 등록
  python main.py                       # 동기화 (지문 일치 + 대량 변경 한도 안일 때만 실제 반영)
  python main.py --quiet               # 로그 파일만 (pythonw / 스케줄러용)
  python main.py --allow-mass-change   # 미리 보기로 확인한 대량 변경을 1회 허용
  python main.py --init                # 상태 파일이 없는 진짜 첫 실행만 허용
  python main.py --rebuild-map         # event_map 재구성 (중복 발생 시 복구용)
  python main.py --list-calendars      # Google 캘린더 목록과 ID 출력

종료 코드: 0 정상 / 1 오류 / 2 재로그인 필요 / 3 안전장치로 중단(상태·지문·대량 변경)
"""

import argparse
import logging
import sys
from pathlib import Path

# Programs/ 기준으로 패키지 import가 동작하도록 경로 추가
sys.path.insert(0, str(Path(__file__).parent))

from auth.google_auth import REAUTH_HINT, ReauthRequired, get_credentials
from config import Config
from sync import state as st
from sync.guard import Limits, plan_sync, run_guarded_sync
from sync.state import EventMap, LastSync, StateError, acquire_lock, release_lock
from sync.sync_engine import MassChangeAbort, StateSaveError, SyncEngine

_LOG_DIR = Path(__file__).parent / "logs"

EXIT_OK = 0
EXIT_ERROR = 1
EXIT_REAUTH = 2
EXIT_SAFETY = 3

# 기준 지문 등록을 거부하는 '조회 안 됨(missing)' 비율 — 계정·저장소가 다를 가능성이 큼
_MAX_MISSING_RATIO_FOR_RECORD = 0.10


class OutlookConnectError(RuntimeError):
    """Outlook COM 연결(Dispatch·MAPI) 실패."""


class SafetyAbort(Exception):
    """안전장치(상태 파일·지문)로 동기화를 시작하지 않음."""


class FingerprintAbort(SafetyAbort):
    """지문 미등록·불일치·폴더 대체로 동기화하지 않음. cause는 알림 원인 코드."""

    def __init__(self, message: str, cause: str):
        super().__init__(message)
        self.cause = cause


def _has_console() -> bool:
    """Windows 콘솔 창이 있는지 (pythonw / VBS 숨김 실행이면 False)."""
    if sys.platform != "win32":
        return bool(sys.stdout and sys.stdout.isatty())
    try:
        import ctypes
        return bool(ctypes.windll.kernel32.GetConsoleWindow())
    except Exception:
        return False


def setup_logging(*, quiet: bool = False) -> None:
    _LOG_DIR.mkdir(exist_ok=True)
    handlers: list[logging.Handler] = [
        logging.FileHandler(_LOG_DIR / "sync.log", encoding="utf-8"),
    ]
    if not quiet and _has_console():
        handlers.insert(0, logging.StreamHandler(sys.stdout))
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        handlers=handlers,
    )


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Outlook ↔ Google 캘린더 동기화")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--login", action="store_true",
                      help="Google 대화형 로그인(브라우저)만 실행하고 토큰 저장")
    mode.add_argument("--dry-run", "--preview", action="store_true", dest="dry_run",
                      help="미리 보기: 실제 변경·상태 저장 없이 예정 작업만 출력")
    mode.add_argument("--record-fingerprint", action="store_true", dest="record_fingerprint",
                      help="현재 Google 계정·캘린더와 Outlook 저장소를 기준 지문으로 등록")
    mode.add_argument("--rebuild-map", action="store_true", dest="rebuild_map",
                      help="event_map을 재구성 (중복 이벤트 발생 후 복구용)")
    mode.add_argument("--list-calendars", action="store_true", dest="list_calendars",
                      help="Google 캘린더 목록과 ID를 출력 (GOOGLE_CALENDAR_ID 설정 참고용)")
    parser.add_argument("--init", action="store_true",
                        help="상태 파일이 없는 진짜 첫 실행 허용 (기본은 상태 파일 없으면 중단)")
    parser.add_argument("--allow-mass-change", action="store_true", dest="allow_mass_change",
                        help="대량 변경 한도를 이번 1회만 해제 (미리 보기 확인 후 사용)")
    parser.add_argument("--quiet", action="store_true",
                        help="콘솔 출력 없음 (Task Scheduler / pythonw 실행용, 로그는 sync.log)")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    setup_logging(quiet=args.quiet or not _has_console())
    logger = logging.getLogger(__name__)

    # ── 동시 실행 방지 ────────────────────────────────────────────────────
    if not acquire_lock():
        logger.warning("다른 동기화 프로세스 실행 중. 종료합니다.")
        return EXIT_OK

    cause = None  # 알림 원인 코드 (notify.MESSAGES 키 또는 outlook_off)
    try:
        code = _run(args, logger)
        if code == EXIT_ERROR:
            cause = "connect_fail"  # 설정 오류 등 예외 없이 끝난 종료 코드 1
    except ReauthRequired as e:
        logger.critical("%s", e)
        code, cause = EXIT_REAUTH, "reauth"
    except (SafetyAbort, StateError, MassChangeAbort, StateSaveError) as e:
        logger.critical("안전장치로 중단: %s", e)
        code, cause = EXIT_SAFETY, _abort_cause(e)
    except Exception as e:
        if _is_refresh_error(e):
            # 실행 도중 토큰이 폐기·만료되어 갱신 실패 → 재로그인 필요로 분류
            logger.critical("Google 토큰 갱신 실패(실행 중): %s — %s", e, REAUTH_HINT)
            code, cause = EXIT_REAUTH, "reauth"
        else:
            logger.error("동기화 중 예외 발생: %s", e, exc_info=True)
            code, cause = EXIT_ERROR, _error_cause(e)
    finally:
        release_lock()

    # 잠금을 푼 뒤에 알림 (토스트를 기다리는 동안 다음 회차를 막지 않게)
    _after_run(args, code, cause)
    return code


def _abort_cause(e: BaseException) -> str:
    if isinstance(e, FingerprintAbort):
        return e.cause
    if isinstance(e, MassChangeAbort):
        return "mass_change"
    return "state"  # StateError·StateSaveError·기타 SafetyAbort(--init 오용 등)


def _outlook_process_running() -> bool | None:
    """OUTLOOK.EXE 프로세스가 있는지 (Windows 프로세스 목록 조회, 읽기 전용). 확인 불가면 None."""
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD), ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", ctypes.c_long),
                ("dwFlags", wintypes.DWORD), ("szExeFile", ctypes.c_wchar * 260),
            ]

        k = ctypes.WinDLL("kernel32", use_last_error=True)
        k.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
        k.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
        k.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        k.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        k.CloseHandle.argtypes = [wintypes.HANDLE]
        snap = k.CreateToolhelp32Snapshot(0x00000002, 0)  # TH32CS_SNAPPROCESS
        if not snap or snap == wintypes.HANDLE(-1).value:
            return None
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            ok = k.Process32FirstW(snap, ctypes.byref(entry))
            if not ok:
                return None
            while ok:
                if entry.szExeFile.lower() == "outlook.exe":
                    return True
                ok = k.Process32NextW(snap, ctypes.byref(entry))
            return False
        finally:
            k.CloseHandle(snap)
    except Exception:
        return None


def _is_outlook_com_failure(e: BaseException) -> bool:
    """Outlook 연결 실패(OutlookConnectError) 또는 COM 오류(원인 체인 포함)인지."""
    try:
        from pywintypes import com_error
    except ImportError:
        com_error = ()
    seen = 0
    while e is not None and seen < 5:
        if isinstance(e, OutlookConnectError) or (com_error and isinstance(e, com_error)):
            return True
        e = e.__cause__ or e.__context__
        seen += 1
    return False


def _error_cause(e: BaseException) -> str:
    """종료 코드 1 예외의 원인 코드.
    Outlook 연결·COM 오류이면서 OUTLOOK.EXE가 실행 중이 아닐 때만 'outlook_off'(알림 없음).
    프로세스 확인이 안 되면(None) 알리는 쪽으로 'connect_fail'."""
    if _is_outlook_com_failure(e) and _outlook_process_running() is False:
        return "outlook_off"
    return "connect_fail"


def _is_sync_mode(args) -> bool:
    return not (args.login or args.dry_run or args.record_fingerprint
                or args.rebuild_map or args.list_calendars)


def _after_run(args, code: int, cause: str | None) -> None:
    """동기화 모드에서만: 회차 결과를 상태 파일(sync_status.json)에 반영하고,
    예약 실행(--quiet)이면 반복 규칙에 따라 알림. 알림·상태 쪽 실패는 종료 코드에 영향을 주지 않는다."""
    try:
        if not _is_sync_mode(args):
            return
        import notify

        notify.record_run(code, cause, scheduled=args.quiet)
    except Exception as e:
        logging.getLogger(__name__).warning("알림 처리 생략: %s", e)


def _is_refresh_error(e: BaseException) -> bool:
    """google.auth RefreshError(원인 체인 포함)인지."""
    try:
        from google.auth.exceptions import RefreshError
    except ImportError:
        return False
    seen = 0
    while e is not None and seen < 5:
        if isinstance(e, RefreshError):
            return True
        e = e.__cause__ or e.__context__
        seen += 1
    return False


# ── 준비 단계 ──────────────────────────────────────────────────────────────

def _load_state(args) -> tuple[EventMap, LastSync]:
    """상태 파일 로드. 없거나 손상이면 중단(조용히 최초 동기화로 넘어가지 않음)."""
    map_exists = st.EVENT_MAP_PATH.exists()
    last_exists = st.LAST_SYNC_PATH.exists()
    if args.init:
        if map_exists or last_exists:
            raise SafetyAbort("--init은 상태 파일이 하나도 없을 때만 사용 (기존 상태 파일 있음)")
        return EventMap.load(), LastSync.load()
    return EventMap.load(strict=True), LastSync.load(strict=True)


def _make_google(cfg: Config):
    from calendar_api.google_calendar import GoogleCalendarClient

    creds = get_credentials(cfg.google_credentials_path, cfg.google_token_path)
    return GoogleCalendarClient(creds, cfg.google_calendar_id, cfg.sync_recurring_horizon_days)


def _make_outlook(cfg: Config):
    from calendar_api.ms_calendar import OutlookComClient

    try:
        return OutlookComClient(cfg.ms_calendar_id, cfg.sync_recurring_horizon_days)
    except Exception as e:
        raise OutlookConnectError(
            f"Outlook COM 연결 실패. Outlook이 설치·실행되어 있는지 확인하세요: {e}"
        ) from e


def current_fingerprint(google, ms) -> dict:
    fp = {}
    fp.update(google.fingerprint())
    fp.update(ms.fingerprint())
    return fp


_FP_KEYS = ("google_account", "google_calendar", "outlook_store", "outlook_folder")


def compare_fingerprint(stored: dict | None, current: dict) -> list[str]:
    """다른 항목 이름 목록. stored가 None이면 ['미등록']."""
    if stored is None:
        return ["미등록"]
    return [k for k in _FP_KEYS if stored.get(k) != current.get(k)]


def check_fingerprint(google, ms, *, allow_record_on_init: bool) -> None:
    """실제 동기화 전 지문 확인. 다르거나 미등록이면 SafetyAbort."""
    current = current_fingerprint(google, ms)
    if current.get("outlook_folder_fallback"):
        raise FingerprintAbort(
            "MS_CALENDAR_ID 폴더를 찾지 못해 기본 캘린더로 넘어감 — 설정 확인 필요",
            "folder_fallback",
        )
    stored = st.load_fingerprint()
    if stored is None and allow_record_on_init:
        st.save_fingerprint(current)
        logging.getLogger(__name__).info("첫 실행(--init): 기준 지문 등록")
        return
    diff = compare_fingerprint(stored, current)
    if diff == ["미등록"]:
        raise FingerprintAbort(
            "기준 지문 미등록 — --dry-run으로 확인 후 --record-fingerprint 실행 필요",
            "fingerprint_unregistered",
        )
    if diff:
        raise FingerprintAbort(
            f"연결된 계정·캘린더가 기준과 다름({', '.join(diff)}) — 동기화하지 않음",
            "fingerprint_mismatch",
        )


def mapping_health(google, ms, event_map: EventMap) -> dict:
    """매핑된 ID가 양쪽에서 실제로 조회되는지 집계 (읽기 전용)."""
    g = {"active": 0, "cancelled": 0, "missing": 0, "unknown": 0}
    o = {"exists": 0, "missing": 0, "unknown": 0}
    for g_id, entry in list(event_map.items()):
        gs = google.check_event_status(g_id)
        g[gs if gs in g else "unknown"] += 1
        os_ = ms.check_event_status(entry["outlook_id"])
        o[os_ if os_ in o else "unknown"] += 1
    return {"total": len(event_map), "google": g, "outlook": o}


def _missing_ratio(health: dict) -> tuple[float, float]:
    total = health["total"] or 1
    g_missing = health["google"]["missing"] + health["google"]["cancelled"]
    return g_missing / total, health["outlook"]["missing"] / total


# ── 실행 ──────────────────────────────────────────────────────────────────

def _run(args: argparse.Namespace, logger: logging.Logger) -> int:
    try:
        cfg = Config.load()
    except ValueError as e:
        logger.critical("설정 오류: %s", e)
        return EXIT_ERROR

    limits = Limits(cfg.sync_max_creates, cfg.sync_max_updates, cfg.sync_max_deletes)

    if args.login:
        get_credentials(cfg.google_credentials_path, cfg.google_token_path,
                        force_reauth=True, interactive=True)
        print("Google 로그인 완료. 다음 단계: python main.py --dry-run")
        return EXIT_OK

    if args.list_calendars:
        google = _make_google(cfg)
        print("\n=== Google 캘린더 목록 ===")
        for cal in google.list_calendars():
            print(f"  이름: {cal.get('summary', '')}")
            print(f"  ID:   {cal.get('id', '')}")
            print()
        print("→ .env 파일의 GOOGLE_CALENDAR_ID에 원하는 ID를 입력하세요.")
        return EXIT_OK

    event_map, last_sync = _load_state(args)
    google = _make_google(cfg)
    ms = _make_outlook(cfg)

    if args.dry_run:
        return _dry_run(google, ms, event_map, last_sync, limits, init=args.init)

    if args.record_fingerprint:
        return _record_fingerprint(google, ms, event_map)

    check_fingerprint(google, ms, allow_record_on_init=args.init)

    if args.rebuild_map:
        logger.info("--rebuild-map 모드: event_map 재구성")
        SyncEngine(google, ms, event_map, last_sync).rebuild_map()
        return EXIT_OK

    stats = run_guarded_sync(
        google, ms, event_map, last_sync,
        None if args.allow_mass_change else limits,
    )
    logger.info("동기화 완료: %s", stats.summary())
    return EXIT_OK


def _record_fingerprint(google, ms, event_map: EventMap) -> int:
    current = current_fingerprint(google, ms)
    if current.get("outlook_folder_fallback"):
        raise SafetyAbort("MS_CALENDAR_ID 폴더를 찾지 못함 — 지문 등록 거부")
    health = mapping_health(google, ms, event_map)
    g_ratio, o_ratio = _missing_ratio(health)
    print(_format_health(health))
    if g_ratio > _MAX_MISSING_RATIO_FOR_RECORD or o_ratio > _MAX_MISSING_RATIO_FOR_RECORD:
        raise SafetyAbort(
            f"매핑 일정 조회 실패 비율이 높음(Google {g_ratio:.0%}, Outlook {o_ratio:.0%}) — "
            "다른 계정·Outlook 프로필일 가능성. 지문 등록 거부"
        )
    st.save_fingerprint(current)
    print("기준 지문 등록 완료. 다음 단계: python main.py --dry-run 으로 다시 확인")
    return EXIT_OK


def _format_health(h: dict) -> str:
    g, o = h["google"], h["outlook"]
    return (
        f"매핑 {h['total']}건 조회 결과 — "
        f"Google: 활성 {g['active']} / 취소 {g['cancelled']} / 없음 {g['missing']} / 확인불가 {g['unknown']}, "
        f"Outlook: 있음 {o['exists']} / 없음 {o['missing']} / 확인불가 {o['unknown']}"
    )


def _dry_run(google, ms, event_map, last_sync, limits: Limits, *, init: bool) -> int:
    """미리 보기. 실제 캘린더 쓰기·상태 파일 저장 없음."""
    print("=== 미리 보기 (실제 변경 없음) ===")
    print(f"마지막 동기화 기준 시각: {last_sync.last_sync_at or '(없음 — 첫 실행)'}")

    current = current_fingerprint(google, ms)
    stored = st.load_fingerprint()
    diff = compare_fingerprint(stored, current)
    if current.get("outlook_folder_fallback"):
        print("[경고] MS_CALENDAR_ID 폴더를 찾지 못해 기본 캘린더로 넘어감")
    if diff == ["미등록"]:
        print("지문: 미등록 → 내용 확인 후 --record-fingerprint 필요")
    elif diff:
        print(f"[경고] 지문 불일치: {', '.join(diff)} → 실제 동기화는 중단됨")
    else:
        print("지문: 기준과 일치")

    if len(event_map):
        print(_format_health(mapping_health(google, ms, event_map)))

    plan = plan_sync(google, ms, event_map, last_sync)
    print(f"\n예정 작업: {plan.summary()}")
    print(f"한도: {limits.as_text()}")
    reasons = plan.exceeded(limits)
    if reasons:
        print("[차단] 한도 초과 — 실제 실행 시 변경 없이 중단: " + "; ".join(reasons))
    else:
        print("한도 안 — 실제 실행 시 반영 가능")

    side_name = {"google": "Google", "outlook": "Outlook"}
    op_name = {"create": "추가", "update": "수정", "delete": "삭제"}
    for o in plan.ops:
        title, start = o.title, o.start
        if o.op == "delete":
            title, start = _lookup_title(google if o.side == "google" else ms, o.target_id)
        print(f"  [{side_name[o.side]} {op_name[o.op]}] {start}  {title}")
    for g_id in plan.new_delete_marks:
        title, start = _lookup_title(google, g_id)
        print(f"  [삭제 보류 표시(1차)] {start}  {title}")
    if plan.errors:
        print(f"[주의] 모의 실행 중 오류 {plan.errors}건 — 로그 확인")
    return EXIT_OK


def _lookup_title(client, event_id: str) -> tuple[str, str]:
    """읽기 전용 조회로 제목·시작 시각 표시. 실패하면 ID 끝부분만."""
    try:
        ev = client.get_event(event_id)
    except Exception:
        ev = None
    if not ev:
        return f"(조회 불가 id=…{event_id[-8:]})", ""
    title = ev.get("summary") or ev.get("subject") or ""
    start = ev.get("start", {}) or {}
    return title, start.get("dateTime") or start.get("date") or ""


if __name__ == "__main__":
    sys.exit(main())
