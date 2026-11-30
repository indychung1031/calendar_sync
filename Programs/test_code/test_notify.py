"""
멈춤 알림 테스트 (가짜 객체만).

실제 토스트·팝업 프로세스는 conftest가 막는다(notify.subprocess 대체).
여기서는 전송 함수(_send) 또는 subprocess를 가짜로 바꿔 호출 내용만 확인한다.
"""

import base64
import json
import subprocess as real_subprocess
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import main as main_mod  # noqa: E402
import notify  # noqa: E402
from sync import state as st  # noqa: E402
from test_code.test_safety import FP, _fp_clients, _g, _incremental_state  # noqa: E402

T0 = datetime(2026, 11, 30, 9, 0, tzinfo=timezone.utc)


@pytest.fixture
def sent(monkeypatch):
    """_send를 가짜로: 호출 기록, 성공 반환."""
    calls = []

    def fake(title, body):
        calls.append((title, body))
        return True

    monkeypatch.setattr(notify, "_send", fake)
    return calls


# ── 중복 방지 판정 ───────────────────────────────────────────────────────

class TestShouldNotify:
    def test_first_time(self):
        assert notify.should_notify("reauth", T0, {})

    def test_same_cause_within_a_day_suppressed(self):
        s = {"cause": "reauth", "notified_at": T0.isoformat()}
        assert not notify.should_notify("reauth", T0 + timedelta(hours=23, minutes=59), s)

    def test_same_cause_after_a_day_repeats(self):
        s = {"cause": "reauth", "notified_at": T0.isoformat()}
        assert notify.should_notify("reauth", T0 + timedelta(hours=24), s)

    def test_cause_changed_notifies_immediately(self):
        s = {"cause": "reauth", "notified_at": T0.isoformat()}
        assert notify.should_notify("mass_change", T0 + timedelta(minutes=30), s)

    def test_broken_timestamp_notifies(self):
        assert notify.should_notify("reauth", T0, {"cause": "reauth", "notified_at": "깨짐"})


# ── notify_stop / clear ──────────────────────────────────────────────────

class TestNotifyStop:
    def test_every_cause_has_next_step(self):
        for cause, (short, line) in notify.MESSAGES.items():
            assert short and "—" in line, cause
        assert "python main.py --login" in notify.MESSAGES["reauth"][1]

    def test_shows_once_per_cause_per_day(self, sent):
        # 30분마다 48회 실행해도 하루 동안 1번만
        for i in range(48):
            notify.notify_stop("reauth", now=T0 + timedelta(minutes=30 * i))
        assert len(sent) == 1
        assert "재로그인" in sent[0][0] and "--login" in sent[0][1]
        # 하루가 지나면 다시 1번
        notify.notify_stop("reauth", now=T0 + timedelta(hours=24))
        assert len(sent) == 2

    def test_cause_change_shows_again(self, sent):
        notify.notify_stop("reauth", now=T0)
        notify.notify_stop("fingerprint_mismatch", now=T0 + timedelta(minutes=30))
        notify.notify_stop("fingerprint_mismatch", now=T0 + timedelta(minutes=60))
        assert len(sent) == 2

    def test_clear_after_recovery_allows_new_alert(self, sent):
        notify.notify_stop("mass_change", now=T0)
        notify.clear()
        notify.notify_stop("mass_change", now=T0 + timedelta(minutes=30))
        assert len(sent) == 2

    def test_clear_without_record_writes_nothing(self):
        notify.clear()
        assert not notify.NOTIFY_STATE_PATH.exists()

    def test_state_file_uses_temp_path_and_holds_no_text(self, sent):
        notify.notify_stop("state", now=T0)
        data = json.loads(notify.NOTIFY_STATE_PATH.read_text(encoding="utf-8"))
        assert data == {"cause": "state", "notified_at": T0.isoformat()}
        assert notify.NOTIFY_STATE_PATH.parent == st.EVENT_MAP_PATH.parent

    def test_corrupt_state_file_still_notifies(self, sent):
        notify.NOTIFY_STATE_PATH.write_text("{깨진", encoding="utf-8")
        assert notify.notify_stop("reauth", now=T0)
        assert len(sent) == 1

    def test_send_failure_not_recorded_and_retried(self, monkeypatch):
        calls = []
        monkeypatch.setattr(notify, "_send", lambda t, b: calls.append(t) or False)
        assert notify.notify_stop("reauth", now=T0) is False
        assert not notify.NOTIFY_STATE_PATH.exists()
        notify.notify_stop("reauth", now=T0 + timedelta(minutes=30))
        assert len(calls) == 2

    def test_send_exception_swallowed(self, monkeypatch):
        def boom(t, b):
            raise RuntimeError("알림 시스템 오류")

        monkeypatch.setattr(notify, "_send", boom)
        assert notify.notify_stop("reauth", now=T0) is False

    def test_state_save_failure_swallowed(self, sent, monkeypatch):
        def broken(data):
            raise OSError("쓰기 불가")

        monkeypatch.setattr(notify, "_save_state", broken)
        assert notify.notify_stop("reauth", now=T0) is False
        notify.clear()  # 예외 없음

    def test_unknown_cause_ignored(self, sent):
        assert notify.notify_stop("없는원인", now=T0) is False
        assert sent == []

    def test_real_process_blocked_in_tests(self):
        # conftest가 subprocess를 막았으므로 실제 전송 경로는 실패(False)로 끝나고 예외는 없다
        assert notify._send("t", "b") is False


# ── 전송 방식 (subprocess 가짜) ──────────────────────────────────────────

class _FakeSubprocess:
    DEVNULL = real_subprocess.DEVNULL

    def __init__(self, rc=0, run_exc=None, popen_exc=None):
        self.rc, self.run_exc, self.popen_exc = rc, run_exc, popen_exc
        self.run_calls, self.popen_calls = [], []

    def run(self, args, **kw):
        self.run_calls.append((args, kw))
        if self.run_exc:
            raise self.run_exc
        return SimpleNamespace(returncode=self.rc)

    def Popen(self, args, **kw):
        self.popen_calls.append((args, kw))
        if self.popen_exc:
            raise self.popen_exc
        return MagicMock()


TITLE = "캘린더 동기화 멈춤: 따옴표' \"<태그>&"
BODY = "본문 $(Remove-Item x) `; 줄"


class TestTransport:
    def test_toast_passes_text_via_env_not_command_line(self, monkeypatch):
        fake = _FakeSubprocess(rc=0)
        monkeypatch.setattr(notify, "subprocess", fake)
        assert notify._toast(TITLE, BODY)
        args, kw = fake.run_calls[0]
        assert args[0].lower().endswith("powershell.exe")
        assert TITLE not in " ".join(args) and BODY not in " ".join(args)
        assert kw["env"]["CALSYNC_NOTIFY_TITLE"] == TITLE
        assert kw["env"]["CALSYNC_NOTIFY_BODY"] == BODY
        assert kw["timeout"] <= 60
        assert kw["creationflags"] & notify._CREATE_NO_WINDOW
        script = base64.b64decode(args[args.index("-EncodedCommand") + 1]).decode("utf-16-le")
        assert "SecurityElement]::Escape($env:CALSYNC_NOTIFY_TITLE)" in script
        assert "SecurityElement]::Escape($env:CALSYNC_NOTIFY_BODY)" in script

    @pytest.mark.parametrize("kw", [{"rc": 1}, {"run_exc": OSError("없음")},
                                    {"run_exc": real_subprocess.TimeoutExpired("ps", 30)}])
    def test_toast_failure_returns_false(self, monkeypatch, kw):
        monkeypatch.setattr(notify, "subprocess", _FakeSubprocess(**kw))
        assert notify._toast(TITLE, BODY) is False

    def test_falls_back_to_popup_without_waiting(self, monkeypatch):
        fake = _FakeSubprocess(rc=1)
        monkeypatch.setattr(notify, "subprocess", fake)
        assert notify._send(TITLE, BODY)
        assert len(fake.run_calls) == 1 and len(fake.popen_calls) == 1
        args, kw = fake.popen_calls[0]
        assert TITLE not in " ".join(args)
        assert kw["env"]["CALSYNC_NOTIFY_TITLE"] == TITLE
        assert kw["creationflags"] & notify._DETACHED_PROCESS
        assert "MessageBoxW" in args[-1]

    def test_toast_ok_skips_popup(self, monkeypatch):
        fake = _FakeSubprocess(rc=0)
        monkeypatch.setattr(notify, "subprocess", fake)
        assert notify._send(TITLE, BODY)
        assert fake.popen_calls == []

    def test_both_fail_returns_false(self, monkeypatch):
        monkeypatch.setattr(notify, "subprocess", _FakeSubprocess(rc=1, popen_exc=OSError("x")))
        assert notify._send(TITLE, BODY) is False


# ── main 통합: 원인 분류·예약 실행에서만 알림·정상 시 초기화 ─────────────

@pytest.fixture
def env(monkeypatch, sent):
    cfg = SimpleNamespace(
        google_credentials_path=Path("x"), google_token_path=Path("y"),
        google_calendar_id="primary", ms_calendar_id="", sync_recurring_horizon_days=365,
        sync_max_creates=30, sync_max_updates=50, sync_max_deletes=10,
    )
    monkeypatch.setattr(main_mod.Config, "load", classmethod(lambda cls: cfg))
    google, ms = _fp_clients()
    monkeypatch.setattr(main_mod, "_make_google", lambda c: google)
    monkeypatch.setattr(main_mod, "_make_outlook", lambda c: ms)
    em, ls = _incremental_state(2)
    em.save(); ls.save()
    ms.check_event_status.return_value = "exists"
    return SimpleNamespace(google=google, ms=ms, sent=sent, monkeypatch=monkeypatch)


def _causes(sent):
    return [t for t, _ in sent]


class TestMainNotify:
    def test_reauth(self, env):
        from auth.google_auth import ReauthRequired

        def boom(c):
            raise ReauthRequired("재로그인 필요")

        env.monkeypatch.setattr(main_mod, "_make_google", boom)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_REAUTH
        assert len(env.sent) == 1 and "재로그인" in env.sent[0][0]

    def test_refresh_error_during_run(self, env):
        from google.auth.exceptions import RefreshError

        st.save_fingerprint(FP)
        env.google.list_events.side_effect = RefreshError("invalid_grant")
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_REAUTH
        assert "재로그인" in env.sent[0][0]

    def test_fingerprint_unregistered(self, env):
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert "지문 미등록" in env.sent[0][0] and "--record-fingerprint" in env.sent[0][1]

    def test_fingerprint_mismatch(self, env):
        st.save_fingerprint(dict(FP, google_account="다름"))
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert "불일치" in env.sent[0][0]

    def test_folder_fallback(self, env):
        st.save_fingerprint(FP)
        env.ms.fingerprint.return_value = dict(env.ms.fingerprint.return_value,
                                               outlook_folder_fallback=True)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert "폴더" in env.sent[0][0]

    def test_mass_change(self, env):
        st.save_fingerprint(FP)
        env.google.list_events.return_value = [_g(f"n{i}") for i in range(31)]
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert "대량 변경" in env.sent[0][0] and "--allow-mass-change" in env.sent[0][1]

    @pytest.mark.parametrize("broken", ["missing", "corrupt"])
    def test_state_problem(self, env, broken):
        if broken == "missing":
            st.LAST_SYNC_PATH.unlink()
        else:
            st.EVENT_MAP_PATH.write_text("{깨짐", encoding="utf-8")
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert "상태 파일" in env.sent[0][0]

    def test_state_save_failure_mid_run(self, env):
        st.save_fingerprint(FP)
        env.google.list_events.return_value = [_g("new")]
        env.ms.create_event.return_value = {"id": "o_new", "lastModifiedDateTime": ""}

        def broken(self):
            raise OSError("디스크 가득 참")

        env.monkeypatch.setattr(st.EventMap, "save", broken)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert "상태 파일" in env.sent[0][0]

    def test_repeated_scheduled_runs_alert_once(self, env):
        for _ in range(5):
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert len(env.sent) == 1

    def test_success_clears_then_new_failure_alerts(self, env):
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY  # 미등록
        st.save_fingerprint(FP)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_OK
        assert json.loads(notify.NOTIFY_STATE_PATH.read_text(encoding="utf-8")) == {}
        st.FINGERPRINT_PATH.unlink()
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert len(env.sent) == 2

    def test_interactive_run_does_not_alert(self, env):
        assert main_mod.main([]) == main_mod.EXIT_SAFETY
        assert env.sent == []

    @pytest.mark.parametrize("mode", ["--dry-run", "--record-fingerprint"])
    def test_other_modes_neither_alert_nor_clear(self, env, mode):
        notify._save_state({"cause": "reauth", "notified_at": T0.isoformat()})
        env.google.check_event_status.return_value = "active"
        main_mod.main([mode, "--quiet"])
        assert env.sent == []
        assert json.loads(notify.NOTIFY_STATE_PATH.read_text(encoding="utf-8"))["cause"] == "reauth"

    def test_general_error_does_not_alert(self, env):
        def boom(c):
            raise RuntimeError("Outlook COM 연결 실패")

        env.monkeypatch.setattr(main_mod, "_make_outlook", boom)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
        assert env.sent == []

    def test_lock_busy_neither_alerts_nor_clears(self, env):
        notify._save_state({"cause": "reauth", "notified_at": T0.isoformat()})
        assert st.acquire_lock()
        try:
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_OK
        finally:
            st.release_lock()
        assert env.sent == []
        assert json.loads(notify.NOTIFY_STATE_PATH.read_text(encoding="utf-8"))["cause"] == "reauth"

    def test_alert_failure_keeps_exit_code(self, env):
        def boom(t, b):
            raise RuntimeError("알림 불가")

        env.monkeypatch.setattr(notify, "_send", boom)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY

    def test_notify_import_failure_keeps_exit_code(self, env):
        env.monkeypatch.setitem(sys.modules, "notify", None)  # import notify → ImportError
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY

    def test_alert_runs_after_lock_released(self, env):
        seen = []
        env.monkeypatch.setattr(notify, "_send",
                                lambda t, b: seen.append(st.LOCK_PATH.exists()) or True)
        main_mod.main(["--quiet"])
        assert seen == [False]
