"""
테스트 격리 장치 (모든 테스트에 자동 적용).

1. 상태 파일 경로(last_sync·event_map·fingerprint·lock)를 테스트마다 임시 폴더로 바꾼다.
2. 실제 Outlook(COM Dispatch)·Google(API build)·브라우저 로그인 호출을 막는다.
3. 테스트 세션 전후로 실제 상태 파일의 해시가 같은지 확인한다.
"""

import hashlib
import sys
from pathlib import Path

import pytest

_PROGRAMS = Path(__file__).parent.parent
sys.path.insert(0, str(_PROGRAMS))

from sync import state  # noqa: E402

_REAL_STATE_FILES = [
    state.LAST_SYNC_PATH,
    state.EVENT_MAP_PATH,
    Path(str(state.EVENT_MAP_PATH) + ".bak"),
    state.FINGERPRINT_PATH,
    state.LOCK_PATH,
]


def _digest(path: Path) -> str | None:
    if not path.exists():
        return None
    return hashlib.sha256(path.read_bytes()).hexdigest()


@pytest.fixture(scope="session", autouse=True)
def _real_state_untouched():
    before = {p: _digest(p) for p in _REAL_STATE_FILES}
    yield
    after = {p: _digest(p) for p in _REAL_STATE_FILES}
    changed = [p.name for p in _REAL_STATE_FILES if before[p] != after[p]]
    assert not changed, f"테스트가 실제 상태 파일을 바꿨음: {changed}"


class _Blocked(Exception):
    pass


def _blocked(*_a, **_k):
    raise _Blocked("테스트에서 실제 캘린더·로그인 호출 금지")


@pytest.fixture(autouse=True)
def _isolate(tmp_path, monkeypatch):
    sync_dir = tmp_path / "sync_state"
    sync_dir.mkdir()
    monkeypatch.setattr(state, "LAST_SYNC_PATH", sync_dir / "last_sync.json")
    monkeypatch.setattr(state, "EVENT_MAP_PATH", sync_dir / "event_map.json")
    monkeypatch.setattr(state, "FINGERPRINT_PATH", sync_dir / "fingerprint.json")
    monkeypatch.setattr(state, "LOCK_PATH", sync_dir / "sync.lock")

    # 실제 외부 호출 차단 (모듈이 설치돼 있을 때만)
    try:
        import win32com.client

        monkeypatch.setattr(win32com.client, "Dispatch", _blocked)
    except ImportError:
        pass
    try:
        import googleapiclient.discovery

        monkeypatch.setattr(googleapiclient.discovery, "build", _blocked)
        import calendar_api.google_calendar as gc

        monkeypatch.setattr(gc, "build", _blocked)
    except ImportError:
        pass
    try:
        from google_auth_oauthlib.flow import InstalledAppFlow

        monkeypatch.setattr(InstalledAppFlow, "run_local_server", _blocked)
    except ImportError:
        pass
    yield sync_dir
