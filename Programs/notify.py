"""
예약 실행 상태 기록 + 바탕화면 알림.

■ 상태 파일: Programs/sync/sync_status.json (git 제외, 원자적 쓰기)
  원인 코드·시각·횟수만 저장한다(비밀·일정 내용·예외 메시지·로그 본문 없음).
  루트AI 30분 보고가 이 파일을 읽는다. 필드는 Docs/03 5장 참조.

■ 회차 판정 (동기화 모드만, record_run)
  - 정상(종료 코드 0): 연속 실패 0으로 초기화, 마지막 성공 시각 기록, 알림 반복 기록 비움.
  - Outlook 꺼짐(outlook_off): 알림 없음, 로그·상태만. 연속 실패 횟수는 늘리지도 비우지도 않는다.
  - 연결 실패(connect_fail, 그 밖의 종료 코드 1): 예약 실행이 연속 CONNECT_FAIL_THRESHOLD(4)회
    실패하면 알림, 이후 해결될 때까지 REPEAT_AFTER["connect_fail"](2시간)마다 다시 알림.
  - 멈춤 원인(reauth·지문·대량 변경·상태 파일, 종료 코드 2·3): 첫 회차에 바로 알림,
    같은 원인이 계속되면 _DEFAULT_REPEAT(2시간)마다 다시 알림. 원인이 바뀌면 바로 알림.
    (2026-12-01 사용자 결정: 하루 → 2시간. 팝업이 110분 뒤 닫히므로 하루 간격이면 대부분 시간 안 보임)
  - 직접 실행(--quiet 아님)의 실패는 화면에 보이므로 상태·알림을 건드리지 않는다(성공은 초기화).

■ 표시 방식 (Windows 기본 기능만, 새 패키지 없음)
  1. 토스트(PowerShell + WinRT) — 알림 센터에 기록이 남는다. 알림 설정 값(Setting)을 로그에 남긴다.
  2. 팝업 창(notify_popup.py, 별도 프로세스) — 토스트 성공 여부와 무관하게 항상 띄운다.
     토스트는 집중 모드·알림 꺼짐에서도 '성공'으로 끝나 실제 표시 여부를 알 수 없기 때문.
     맨 위에 뜨지만 포커스를 가져가지 않고, 클릭하거나 110분이 지나면 닫힌다.
  둘 중 하나라도 띄웠으면 성공으로 본다. 둘 다 실패하면 기록하지 않아 다음 회차에 다시 시도한다.

■ 알림 실패는 동기화 결과·종료 코드에 영향을 주지 않는다(모든 예외를 기록만 하고 삼킨다).
■ 알림 문구는 고정 문장만 쓴다(예외 메시지·경로·계정 정보를 넣지 않는다).
"""

from __future__ import annotations

import base64
import ctypes
import json
import logging
import os
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path

from sync.state import atomic_write_text

logger = logging.getLogger(__name__)

STATUS_PATH = Path(__file__).parent / "sync" / "sync_status.json"
POPUP_SCRIPT = Path(__file__).parent / "notify_popup.py"

CONNECT_FAIL_THRESHOLD = 4  # 30분 주기 × 4 ≈ 2시간
# 원인별 반복 간격. 여기 없는 원인(멈춤 4종)은 _DEFAULT_REPEAT.
_DEFAULT_REPEAT = timedelta(hours=2)
REPEAT_AFTER: dict[str, timedelta] = {"connect_fail": timedelta(hours=2)}
# 스케줄러 실행 시각이 몇 초~몇 분 어긋나도 반복 회차를 놓치지 않게 두는 여유
REPEAT_SLACK = timedelta(minutes=5)

OUTLOOK_OFF = "outlook_off"
CONNECT_FAIL = "connect_fail"

_TITLE_PREFIX = "캘린더 동기화 멈춤"
_LOG_HINT = "자세한 내용: Programs\\logs\\sync.log"

# 원인 코드 → (짧은 제목, 다음 할 일 한 줄)
MESSAGES: dict[str, tuple[str, str]] = {
    "reauth": (
        "구글 재로그인 필요",
        "구글 재로그인 필요 — Programs에서 python main.py --login",
    ),
    "fingerprint_unregistered": (
        "기준 지문 미등록",
        "기준 지문 미등록 — Programs에서 python main.py --dry-run 확인 후 --record-fingerprint",
    ),
    "fingerprint_mismatch": (
        "계정·캘린더 불일치",
        "연결된 구글 계정·Outlook 캘린더가 기준과 다름 — 설정 확인 후 Programs에서 python main.py --dry-run",
    ),
    "folder_fallback": (
        "Outlook 캘린더 폴더 못 찾음",
        "Outlook 캘린더 폴더를 못 찾음 — .env의 MS_CALENDAR_ID 확인 후 Programs에서 python main.py --dry-run",
    ),
    "mass_change": (
        "대량 변경 차단",
        "한 번에 바뀌는 일정이 한도를 넘어 차단 — Programs에서 python main.py --dry-run으로 확인, 맞으면 --allow-mass-change로 1회",
    ),
    "state": (
        "상태 파일 문제",
        "상태 파일 없음·손상 또는 저장 실패로 중단 — sync.log 확인 후 전산팀에 문의",
    ),
    CONNECT_FAIL: (
        "연결 실패 계속됨",
        "약 2시간 넘게 동기화 실패(연결 실패 등 오류) — Outlook·인터넷 연결 확인, 계속되면 전산팀에 문의",
    ),
}

_DEMO_TITLE = "[시연] 캘린더 동기화 알림"
_DEMO_BODY = "시연용 가짜 알림입니다 — 동기화·캘린더와 무관, 아무것도 하지 않아도 됩니다"

# Windows 프로세스 생성 플래그 (subprocess 상수가 없는 환경 대비 직접 정의)
_CREATE_NO_WINDOW = 0x08000000
_DETACHED_PROCESS = 0x00000008

_POWERSHELL = str(
    Path(os.environ.get("SystemRoot", r"C:\Windows"))
    / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
)
# PowerShell의 기본 AppUserModelID — 별도 앱 등록 없이 토스트를 띄울 수 있다
_TOAST_APP_ID = r"{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe"

# 문구는 명령줄이 아니라 환경 변수로 넘기고, XML에 넣기 전에 이스케이프한다.
# 알림 설정 값(Enabled / DisabledForUser / DisabledForApplication 등)을 stdout에 낸다.
_TOAST_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
[void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]
$t = [Security.SecurityElement]::Escape($env:CALSYNC_NOTIFY_TITLE)
$b = [Security.SecurityElement]::Escape($env:CALSYNC_NOTIFY_BODY)
$h = [Security.SecurityElement]::Escape($env:CALSYNC_NOTIFY_HINT)
$x = New-Object Windows.Data.Xml.Dom.XmlDocument
$x.LoadXml("<toast duration='long'><visual><binding template='ToastGeneric'><text>$t</text><text>$b</text><text>$h</text></binding></visual></toast>")
$n = [Windows.UI.Notifications.ToastNotification]::new($x)
$notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($env:CALSYNC_NOTIFY_APPID)
$s = 'unknown'
try { $s = [string]$notifier.Setting } catch { }
Write-Output ('setting=' + $s)
$notifier.Show($n)
"""

_KNOWN_SETTINGS = {"Enabled", "DisabledForApplication", "DisabledForUser",
                   "DisabledByGroupPolicy", "DisabledByManifest", "unknown"}


# ── 상태 파일 ─────────────────────────────────────────────────────────────

def _status_path() -> Path:
    return globals()["STATUS_PATH"]


def empty_status() -> dict:
    return {
        "consecutive_failures": 0,
        "last_run_at": None,
        "last_exit_code": None,
        "last_success_at": None,
        "last_failure_at": None,
        "last_failure_cause": None,
        "last_notified_at": None,
        "last_notified_cause": None,
        "alert_cause": None,   # 현재 실패 구간에서 마지막으로 알린 원인 (반복 판정용, 성공 시 비움)
        "alert_at": None,
        "last_notify_detail": None,
    }


def load_status() -> dict:
    data = empty_status()
    try:
        saved = json.loads(_status_path().read_text(encoding="utf-8"))
        if isinstance(saved, dict):
            data.update({k: v for k, v in saved.items() if k in data})
    except Exception:
        pass
    n = data["consecutive_failures"]
    if not isinstance(n, int) or isinstance(n, bool) or n < 0:
        data["consecutive_failures"] = 0
    return data


def _save_status(data: dict) -> None:
    atomic_write_text(_status_path(), json.dumps(data, ensure_ascii=False, indent=2))


def _iso(now: datetime) -> str:
    return now.isoformat(timespec="seconds")


# ── 판정 ─────────────────────────────────────────────────────────────────

def repeat_interval(cause: str) -> timedelta:
    return REPEAT_AFTER.get(cause, _DEFAULT_REPEAT)


def repeat_due(cause: str, now: datetime, status: dict) -> bool:
    """현재 실패 구간에서 같은 원인을 반복 간격 안에 이미 알렸으면 False."""
    if status.get("alert_cause") != cause:
        return True
    try:
        last = datetime.fromisoformat(status["alert_at"])
        return now - last >= repeat_interval(cause) - REPEAT_SLACK
    except Exception:
        return True


def should_notify(cause: str, now: datetime, status: dict) -> bool:
    """이번 회차 실패(status에 이미 반영됨)에 알림을 띄울지."""
    if cause == OUTLOOK_OFF or cause not in MESSAGES:
        return False
    if cause == CONNECT_FAIL and status["consecutive_failures"] < CONNECT_FAIL_THRESHOLD:
        return False
    return repeat_due(cause, now, status)


# ── 전송 ──────────────────────────────────────────────────────────────────

def _env(title: str, body: str, popup_seconds: int | None = None) -> dict:
    env = dict(os.environ)
    env["CALSYNC_NOTIFY_TITLE"] = title
    env["CALSYNC_NOTIFY_BODY"] = body
    env["CALSYNC_NOTIFY_HINT"] = _LOG_HINT
    env["CALSYNC_NOTIFY_APPID"] = _TOAST_APP_ID
    if popup_seconds is not None:
        env["CALSYNC_POPUP_SECONDS"] = str(int(popup_seconds))
    return env


def _parse_setting(stdout) -> str:
    try:
        text = stdout.decode("utf-8", "replace") if isinstance(stdout, bytes) else str(stdout or "")
    except Exception:
        return "unknown"
    for line in text.splitlines():
        line = line.strip()
        if line.startswith("setting="):
            value = line[len("setting="):].strip()
            return value if value in _KNOWN_SETTINGS else "unknown"
    return "unknown"


def _toast(title: str, body: str) -> tuple[bool, str]:
    """(성공 여부, 알림 설정 값). 성공은 '표시 요청이 받아들여짐'일 뿐 화면 표시 보장은 아니다."""
    encoded = base64.b64encode(_TOAST_SCRIPT.encode("utf-16-le")).decode("ascii")
    try:
        r = subprocess.run(
            [_POWERSHELL, "-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden",
             "-EncodedCommand", encoded],
            env=_env(title, body),
            capture_output=True,
            timeout=30,
            creationflags=_CREATE_NO_WINDOW,
        )
    except Exception as e:
        logger.warning("토스트 알림 실패: %s", type(e).__name__)
        return False, "unknown"
    setting = _parse_setting(getattr(r, "stdout", b""))
    if r.returncode != 0:
        logger.warning("토스트 알림 실패: 종료 코드 %s (알림 설정 %s)", r.returncode, setting)
        return False, setting
    if setting != "Enabled":
        logger.warning("토스트 요청은 됐으나 알림 설정이 %s — 화면에 안 보일 수 있음", setting)
    return True, setting


def _popup(title: str, body: str, seconds: int | None = None) -> bool:
    """별도 프로세스로 띄우고 기다리지 않는다(창을 닫을 때까지 동기화가 멈추지 않게)."""
    try:
        subprocess.Popen(
            [sys.executable, str(POPUP_SCRIPT)],
            env=_env(title, body, seconds),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=_DETACHED_PROCESS | _CREATE_NO_WINDOW,
            close_fds=True,
        )
    except Exception as e:
        logger.warning("팝업 알림 실패: %s", type(e).__name__)
        return False
    return True


def interactive_session() -> bool | None:
    """현재 프로세스가 사용자 화면이 있는 세션(세션 번호 ≠ 0)에서 도는지. 확인 불가면 None.
    작업 스케줄러에 '사용자의 로그온 여부에 관계없이 실행'으로 등록되면 세션 0에서 돌아
    토스트·팝업 모두 화면에 보이지 않는다."""
    try:
        sid = ctypes.c_ulong()
        k = ctypes.windll.kernel32
        if not k.ProcessIdToSessionId(k.GetCurrentProcessId(), ctypes.byref(sid)):
            return None
        return sid.value != 0
    except Exception:
        return None


def _send(title: str, body: str, popup_seconds: int | None = None) -> dict:
    """토스트 + 팝업을 모두 시도. 결과 요약(문구 없음)을 돌려준다."""
    session = interactive_session()
    if session is False:
        logger.warning("비대화형 세션(세션 0)에서 실행 중 — 알림이 화면에 보이지 않음. "
                       "작업 스케줄러를 '사용자가 로그온할 때만 실행'으로 등록해야 함")
    toast_ok, setting = _toast(title, body)
    popup_ok = _popup(title, body, popup_seconds)
    return {
        "toast": "ok" if toast_ok else "fail",
        "toast_setting": setting,
        "popup": "ok" if popup_ok else "fail",
        "interactive_session": session,
        "shown": bool(toast_ok or popup_ok),
    }


# ── 진입점 ────────────────────────────────────────────────────────────────

def record_run(code: int, cause: str | None, *, scheduled: bool, now: datetime | None = None) -> bool:
    """동기화 모드 회차 결과를 상태 파일에 반영하고, 필요하면 알림을 띄운다.
    알림을 실제로 띄웠으면 True. 어떤 예외도 밖으로 내보내지 않는다."""
    try:
        now = now or datetime.now().astimezone()
        status = load_status()

        if code == 0:
            status.update(consecutive_failures=0, last_success_at=_iso(now),
                          alert_cause=None, alert_at=None,
                          last_run_at=_iso(now), last_exit_code=0)
            _save_status(status)
            return False

        if not scheduled:
            return False  # 직접 실행 실패는 화면에 보이므로 기록·알림 안 함

        cause = cause or CONNECT_FAIL
        status.update(last_run_at=_iso(now), last_exit_code=code,
                      last_failure_at=_iso(now), last_failure_cause=cause)
        if cause == OUTLOOK_OFF:
            logger.info("Outlook이 실행 중이 아니어서 연결 못 함 — 알림 없음(연속 실패 %d회 유지)",
                        status["consecutive_failures"])
            _save_status(status)
            return False
        status["consecutive_failures"] += 1

        shown = False
        if should_notify(cause, now, status):
            short, line = MESSAGES[cause]
            detail = _send(f"{_TITLE_PREFIX}: {short}", line)
            status["last_notify_detail"] = {k: v for k, v in detail.items() if k != "shown"}
            if detail["shown"]:
                status.update(alert_cause=cause, alert_at=_iso(now),
                              last_notified_at=_iso(now), last_notified_cause=cause)
                logger.info("바탕화면 알림 표시: %s (연속 실패 %d회)", cause, status["consecutive_failures"])
                shown = True
            else:
                logger.warning("바탕화면 알림을 띄우지 못함(%s) — 다음 회차에 다시 시도", cause)
        elif cause in MESSAGES:
            logger.info("알림 생략: %s (연속 실패 %d회, 반복 간격 전이거나 기준 미만)",
                        cause, status["consecutive_failures"])
        else:
            logger.warning("알 수 없는 알림 원인: %s", cause)
        _save_status(status)
        return shown
    except Exception as e:
        logger.warning("알림·상태 처리 중 오류(동기화 결과에는 영향 없음): %s", type(e).__name__)
        return False


def show_demo(popup_seconds: int = 300) -> dict:
    """시연: 고정된 가짜 문구로 표시 경로만 실행. 상태 파일·동기화·캘린더에 손대지 않는다."""
    return _send(_DEMO_TITLE, _DEMO_BODY, popup_seconds)
