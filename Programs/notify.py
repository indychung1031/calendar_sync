"""
예약 실행이 스스로 멈출 때 바탕화면 알림.

- 알림 대상(원인 코드): 재로그인 필요, 지문 미등록·불일치·폴더 대체, 대량 변경 차단, 상태 파일 문제.
- 중복 방지: 같은 원인은 REPEAT_AFTER(하루)가 지나기 전에는 다시 띄우지 않는다.
  원인이 바뀌면 바로 띄운다. 동기화가 정상으로 끝나면 clear()로 기록을 비운다.
- 방식: Windows 기본 기능만 쓴다. 1순위 토스트(PowerShell + WinRT),
  실패하면 2순위 팝업(별도 프로세스의 MessageBox — 동기화 프로세스를 붙잡지 않음).
- 알림 실패는 동기화 결과·종료 코드에 영향을 주지 않는다(모든 예외를 기록만 하고 삼킨다).
- 알림 문구는 고정 문장만 쓴다(예외 메시지·경로·계정 정보를 넣지 않는다).
"""

from __future__ import annotations

import base64
import json
import logging
import os
import subprocess
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from sync.state import atomic_write_text

logger = logging.getLogger(__name__)

NOTIFY_STATE_PATH = Path(__file__).parent / "sync" / "notify_state.json"
REPEAT_AFTER = timedelta(hours=24)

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
}

# Windows 프로세스 생성 플래그 (subprocess 상수가 없는 환경 대비 직접 정의)
_CREATE_NO_WINDOW = 0x08000000
_DETACHED_PROCESS = 0x00000008

_POWERSHELL = str(
    Path(os.environ.get("SystemRoot", r"C:\Windows"))
    / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
)
# PowerShell의 기본 AppUserModelID — 별도 앱 등록 없이 토스트를 띄울 수 있다
_TOAST_APP_ID = r"{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe"

# 문구는 명령줄이 아니라 환경 변수로 넘기고, XML에 넣기 전에 이스케이프한다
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
[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($env:CALSYNC_NOTIFY_APPID).Show($n)
"""

_POPUP_CODE = (
    "import ctypes, os\n"
    "ctypes.windll.user32.MessageBoxW(0, os.environ['CALSYNC_NOTIFY_BODY'] + '\\n\\n' + "
    "os.environ['CALSYNC_NOTIFY_HINT'], os.environ['CALSYNC_NOTIFY_TITLE'], 0x40 | 0x10000 | 0x40000)\n"
)


# ── 중복 방지 기록 ─────────────────────────────────────────────────────────

def _state_path() -> Path:
    return globals()["NOTIFY_STATE_PATH"]


def _load_state() -> dict:
    try:
        data = json.loads(_state_path().read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_state(data: dict) -> None:
    atomic_write_text(_state_path(), json.dumps(data, ensure_ascii=False, indent=2))


def should_notify(cause: str, now: datetime, state: dict) -> bool:
    """같은 원인을 REPEAT_AFTER 안에 이미 알렸으면 False."""
    if state.get("cause") != cause:
        return True
    try:
        last = datetime.fromisoformat(state["notified_at"])
    except Exception:
        return True
    return now - last >= REPEAT_AFTER


# ── 전송 ──────────────────────────────────────────────────────────────────

def _env(title: str, body: str) -> dict:
    env = dict(os.environ)
    env["CALSYNC_NOTIFY_TITLE"] = title
    env["CALSYNC_NOTIFY_BODY"] = body
    env["CALSYNC_NOTIFY_HINT"] = _LOG_HINT
    env["CALSYNC_NOTIFY_APPID"] = _TOAST_APP_ID
    return env


def _toast(title: str, body: str) -> bool:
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
        return False
    if r.returncode != 0:
        logger.warning("토스트 알림 실패: 종료 코드 %s", r.returncode)
        return False
    return True


def _popup(title: str, body: str) -> bool:
    """별도 프로세스로 띄우고 기다리지 않는다(창을 닫을 때까지 동기화가 멈추지 않게)."""
    try:
        subprocess.Popen(
            [sys.executable, "-c", _POPUP_CODE],
            env=_env(title, body),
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


def _send(title: str, body: str) -> bool:
    return _toast(title, body) or _popup(title, body)


# ── 진입점 ────────────────────────────────────────────────────────────────

def notify_stop(cause: str, *, now: datetime | None = None) -> bool:
    """멈춤 알림. 실제로 띄웠으면 True. 어떤 예외도 밖으로 내보내지 않는다."""
    try:
        if cause not in MESSAGES:
            logger.warning("알 수 없는 알림 원인: %s", cause)
            return False
        now = now or datetime.now(timezone.utc)
        state = _load_state()
        if not should_notify(cause, now, state):
            logger.info("같은 원인(%s) 알림을 이미 띄움 — 이번에는 생략", cause)
            return False
        short, line = MESSAGES[cause]
        if not _send(f"{_TITLE_PREFIX}: {short}", line):
            logger.warning("바탕화면 알림을 띄우지 못함(%s) — 다음 회차에 다시 시도", cause)
            return False
        _save_state({"cause": cause, "notified_at": now.isoformat()})
        logger.info("바탕화면 알림 표시: %s", cause)
        return True
    except Exception as e:
        logger.warning("알림 처리 중 오류(동기화 결과에는 영향 없음): %s", e)
        return False


def clear() -> None:
    """정상 회차 뒤 기록 초기화. 기록이 없으면 아무것도 쓰지 않는다."""
    try:
        if _load_state():
            _save_state({})
            logger.info("알림 기록 초기화(정상 동기화)")
    except Exception as e:
        logger.warning("알림 기록 초기화 실패(동기화 결과에는 영향 없음): %s", e)
