"""
알림·상태 기록 테스트 (가짜 객체만).

실제 토스트·팝업 프로세스는 conftest가 막는다(notify.subprocess 대체).
여기서는 전송 함수(_send) 또는 subprocess·Win32 API를 가짜로 바꿔 호출 내용만 확인한다.
시각은 모두 명시적으로 넘긴다(30분 간격 = 예약 실행 주기).
"""

import base64
import json
import logging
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
import notify_popup  # noqa: E402
from sync import state as st  # noqa: E402
from test_code.test_safety import FP, _fp_clients, _g, _incremental_state  # noqa: E402

T0 = datetime(2026, 11, 30, 9, 0, tzinfo=timezone(timedelta(hours=9)))
STEP = timedelta(minutes=30)


def at(i: int) -> datetime:
    """i번째 예약 실행 시각 (0부터)."""
    return T0 + STEP * i


@pytest.fixture
def sent(monkeypatch):
    """_send를 가짜로: 호출 기록, 표시 성공 반환."""
    calls = []

    def fake(title, body, popup_seconds=None):
        calls.append((title, body))
        return {"toast": "ok", "toast_setting": "Enabled", "popup": "ok",
                "interactive_session": True, "shown": True}

    monkeypatch.setattr(notify, "_send", fake)
    return calls


def status():
    return json.loads(notify.STATUS_PATH.read_text(encoding="utf-8"))


def fail(i, cause="connect_fail", code=1):
    return notify.record_run(code, cause, scheduled=True, now=at(i))


# ── 연결 실패 반복 규칙 ──────────────────────────────────────────────────

class TestConnectFailRule:
    def test_runs_1_to_3_silent_4th_alerts(self, sent):
        assert [fail(i) for i in range(3)] == [False, False, False]
        assert sent == []
        assert fail(3) is True  # 4회째 (T0+90분)
        assert len(sent) == 1 and "연결 실패" in sent[0][0]
        assert status()["consecutive_failures"] == 4

    def test_repeats_every_2_hours_and_never_stops(self, sent):
        alerted = [i + 1 for i in range(40) if fail(i)]  # 40회 = 20시간
        assert alerted == [4, 8, 12, 16, 20, 24, 28, 32, 36, 40]
        assert status()["consecutive_failures"] == 40

    def test_scheduler_jitter_does_not_skip_a_repeat(self, sent):
        for i in range(4):
            fail(i)
        # 2시간에서 1분 모자라게 돌아도(스케줄러 오차) 반복 알림
        assert notify.record_run(1, "connect_fail", scheduled=True,
                                 now=at(3) + timedelta(hours=2) - timedelta(minutes=1))
        assert len(sent) == 2

    def test_success_resets_counter(self, sent):
        for i in range(4):
            fail(i)
        assert len(sent) == 1
        notify.record_run(0, None, scheduled=True, now=at(4))
        s = status()
        assert s["consecutive_failures"] == 0 and s["alert_cause"] is None
        assert s["last_success_at"] == at(4).isoformat(timespec="seconds")
        assert [fail(i) for i in range(5, 8)] == [False, False, False]
        assert fail(8) is True  # 성공 뒤 다시 4회째
        assert len(sent) == 2

    def test_send_failure_retried_next_run(self, monkeypatch):
        calls = []

        def failing(title, body, popup_seconds=None):
            calls.append(title)
            return {"toast": "fail", "toast_setting": "unknown", "popup": "fail",
                    "interactive_session": True, "shown": False}

        monkeypatch.setattr(notify, "_send", failing)
        for i in range(4):
            fail(i)
        assert len(calls) == 1
        s = status()
        assert s["alert_at"] is None and s["last_notified_at"] is None
        assert s["last_notify_detail"]["popup"] == "fail"
        fail(4)  # 5회째: 기록이 없으므로 다시 시도
        assert len(calls) == 2

    def test_missing_cause_treated_as_connect_fail(self, sent):
        for i in range(4):
            notify.record_run(1, None, scheduled=True, now=at(i))
        assert len(sent) == 1
        assert status()["last_failure_cause"] == "connect_fail"


# ── Outlook 꺼짐 ─────────────────────────────────────────────────────────

class TestOutlookOff:
    def test_never_alerts(self, sent):
        for i in range(100):
            assert fail(i, "outlook_off") is False
        assert sent == []
        s = status()
        assert s["consecutive_failures"] == 0 and s["last_failure_cause"] == "outlook_off"

    def test_neither_increments_nor_resets(self, sent):
        for i in range(3):
            fail(i)
        for i in range(3, 10):
            fail(i, "outlook_off")
        assert status()["consecutive_failures"] == 3
        assert sent == []
        assert fail(10) is True  # 연결 실패 4회째
        assert status()["consecutive_failures"] == 4


# ── 멈춤 4종(2시간 반복, 2026-12-01 사용자 결정) ─────────────────────────

class TestStopCauses:
    @pytest.mark.parametrize("cause", ["reauth", "fingerprint_unregistered", "fingerprint_mismatch",
                                       "folder_fallback", "mass_change", "state"])
    def test_first_run_alerts_immediately(self, sent, cause):
        assert fail(0, cause, code=3) is True
        assert len(sent) == 1

    @pytest.mark.parametrize("cause,code", [("reauth", 2), ("fingerprint_unregistered", 3),
                                            ("fingerprint_mismatch", 3), ("folder_fallback", 3),
                                            ("mass_change", 3), ("state", 3)])
    def test_same_cause_repeats_every_2_hours_until_resolved(self, sent, cause, code):
        alerted = [i for i in range(48) if fail(i, cause, code=code)]  # 하루(30분 × 48회)
        assert alerted == list(range(0, 48, 4))  # 0·2·4…시간째, 멈추지 않음
        assert len(sent) == 12

    def test_stop_cause_scheduler_jitter_does_not_skip_a_repeat(self, sent):
        fail(0, "reauth", code=2)
        assert notify.record_run(2, "reauth", scheduled=True,
                                 now=at(0) + timedelta(hours=2) - timedelta(minutes=1))
        assert len(sent) == 2

    def test_stop_cause_not_repeated_before_slack(self, sent):
        fail(0, "reauth", code=2)
        assert notify.record_run(2, "reauth", scheduled=True,
                                 now=at(0) + timedelta(hours=2) - timedelta(minutes=6)) is False
        assert len(sent) == 1

    def test_success_resets_stop_cause_repeat(self, sent):
        fail(0, "reauth", code=2)
        fail(1, "reauth", code=2)
        notify.record_run(0, None, scheduled=True, now=at(2))
        assert status()["alert_cause"] is None and status()["consecutive_failures"] == 0
        assert fail(3, "reauth", code=2) is True  # 2시간 전이라도 새 실패 구간이면 바로
        assert len(sent) == 2

    def test_cause_change_alerts_immediately(self, sent):
        fail(0, "reauth", code=2)
        fail(1, "fingerprint_mismatch", code=3)
        fail(2, "fingerprint_mismatch", code=3)
        assert len(sent) == 2

    def test_success_then_same_cause_alerts_again(self, sent):
        fail(0, "mass_change", code=3)
        notify.record_run(0, None, scheduled=True, now=at(1))
        fail(2, "mass_change", code=3)
        assert len(sent) == 2

    def test_unknown_cause_counted_not_alerted(self, sent):
        assert fail(0, "없는원인") is False
        assert sent == []
        assert status()["consecutive_failures"] == 1

    def test_every_cause_has_next_step(self):
        for cause, (short, line) in notify.MESSAGES.items():
            assert short and "—" in line, cause
        assert "python main.py --login" in notify.MESSAGES["reauth"][1]
        assert notify.REPEAT_AFTER["connect_fail"] == timedelta(hours=2)
        for cause in ("reauth", "fingerprint_unregistered", "fingerprint_mismatch",
                      "folder_fallback", "mass_change", "state"):
            assert notify.repeat_interval(cause) == timedelta(hours=2), cause
        assert notify.REPEAT_SLACK == timedelta(minutes=5)


# ── 상태 파일 ────────────────────────────────────────────────────────────

class TestStatusFile:
    def test_fields_and_no_text(self, sent):
        for i in range(4):
            fail(i)
        s = status()
        assert set(s) == set(notify.empty_status())
        assert s["consecutive_failures"] == 4
        assert s["last_failure_cause"] == "connect_fail" and s["last_exit_code"] == 1
        assert s["last_notified_cause"] == "connect_fail"
        assert s["last_notified_at"] == at(3).isoformat(timespec="seconds")
        assert s["last_notify_detail"] == {"toast": "ok", "toast_setting": "Enabled",
                                           "popup": "ok", "interactive_session": True}
        raw = notify.STATUS_PATH.read_text(encoding="utf-8")
        for text in [m for pair in notify.MESSAGES.values() for m in pair]:
            assert text not in raw  # 알림 문구·경로가 파일에 없음
        assert notify.STATUS_PATH.parent == st.EVENT_MAP_PATH.parent

    def test_last_notified_kept_after_success(self, sent):
        for i in range(4):
            fail(i)
        notify.record_run(0, None, scheduled=True, now=at(4))
        s = status()
        assert s["last_notified_at"] == at(3).isoformat(timespec="seconds")
        assert s["last_success_at"] == at(4).isoformat(timespec="seconds")

    def test_corrupt_file_treated_as_empty(self, sent):
        notify.STATUS_PATH.write_text("{깨진", encoding="utf-8")
        assert fail(0, "reauth", code=2) is True
        assert status()["consecutive_failures"] == 1

    @pytest.mark.parametrize("bad", [-3, "4", True, None])
    def test_bad_counter_reset(self, sent, bad):
        notify.STATUS_PATH.write_text(json.dumps({"consecutive_failures": bad}), encoding="utf-8")
        fail(0)
        assert status()["consecutive_failures"] == 1

    def test_interactive_failure_changes_nothing(self, sent):
        assert notify.record_run(1, "connect_fail", scheduled=False, now=at(0)) is False
        assert not notify.STATUS_PATH.exists()
        for i in range(4):
            notify.record_run(3, "reauth", scheduled=False, now=at(i))
        assert sent == [] and not notify.STATUS_PATH.exists()

    def test_interactive_success_resets(self, sent):
        for i in range(3):
            fail(i)
        notify.record_run(0, None, scheduled=False, now=at(3))
        assert status()["consecutive_failures"] == 0

    def test_save_failure_swallowed(self, sent, monkeypatch):
        def broken(data):
            raise OSError("쓰기 불가")

        monkeypatch.setattr(notify, "_save_status", broken)
        assert fail(0, "reauth", code=2) is False
        assert notify.record_run(0, None, scheduled=True, now=at(1)) is False

    def test_send_exception_swallowed(self, monkeypatch):
        def boom(*a, **k):
            raise RuntimeError("알림 시스템 오류")

        monkeypatch.setattr(notify, "_send", boom)
        assert fail(0, "reauth", code=2) is False


# ── 전송 방식 (subprocess 가짜) ──────────────────────────────────────────

class _FakeSubprocess:
    DEVNULL = real_subprocess.DEVNULL

    def __init__(self, rc=0, stdout=b"setting=Enabled\r\n", run_exc=None, popen_exc=None):
        self.rc, self.stdout, self.run_exc, self.popen_exc = rc, stdout, run_exc, popen_exc
        self.run_calls, self.popen_calls = [], []

    def run(self, args, **kw):
        self.run_calls.append((args, kw))
        if self.run_exc:
            raise self.run_exc
        return SimpleNamespace(returncode=self.rc, stdout=self.stdout)

    def Popen(self, args, **kw):
        self.popen_calls.append((args, kw))
        if self.popen_exc:
            raise self.popen_exc
        return MagicMock()


TITLE = "캘린더 동기화 멈춤: 따옴표' \"<태그>&"
BODY = "본문 $(Remove-Item x) `; 줄"


class TestTransport:
    def test_toast_passes_text_via_env_and_reports_setting(self, monkeypatch):
        fake = _FakeSubprocess(rc=0)
        monkeypatch.setattr(notify, "subprocess", fake)
        assert notify._toast(TITLE, BODY) == (True, "Enabled")
        args, kw = fake.run_calls[0]
        assert args[0].lower().endswith("powershell.exe")
        assert TITLE not in " ".join(args) and BODY not in " ".join(args)
        assert kw["env"]["CALSYNC_NOTIFY_TITLE"] == TITLE
        assert kw["timeout"] <= 60
        assert kw["creationflags"] & notify._CREATE_NO_WINDOW
        script = base64.b64decode(args[args.index("-EncodedCommand") + 1]).decode("utf-16-le")
        assert "SecurityElement]::Escape($env:CALSYNC_NOTIFY_TITLE)" in script
        assert "$notifier.Setting" in script

    @pytest.mark.parametrize("out,expected", [
        (b"setting=DisabledForUser\r\n", "DisabledForUser"),
        (b"setting=DisabledForApplication", "DisabledForApplication"),
        (b"", "unknown"), (b"setting=<script>", "unknown"), (None, "unknown"),
    ])
    def test_setting_parsed_from_known_values_only(self, monkeypatch, out, expected):
        monkeypatch.setattr(notify, "subprocess", _FakeSubprocess(rc=0, stdout=out))
        assert notify._toast(TITLE, BODY) == (True, expected)

    @pytest.mark.parametrize("kw", [{"rc": 1}, {"run_exc": OSError("없음")},
                                    {"run_exc": real_subprocess.TimeoutExpired("ps", 30)}])
    def test_toast_failure_returns_false(self, monkeypatch, kw):
        monkeypatch.setattr(notify, "subprocess", _FakeSubprocess(**kw))
        assert notify._toast(TITLE, BODY)[0] is False

    def test_popup_always_shown_even_when_toast_ok(self, monkeypatch):
        fake = _FakeSubprocess(rc=0)
        monkeypatch.setattr(notify, "subprocess", fake)
        d = notify._send(TITLE, BODY)
        assert d["shown"] and d["toast"] == "ok" and d["popup"] == "ok"
        assert len(fake.run_calls) == 1 and len(fake.popen_calls) == 1

    def test_popup_runs_separate_script_without_waiting_or_focus(self, monkeypatch):
        fake = _FakeSubprocess(rc=1)
        monkeypatch.setattr(notify, "subprocess", fake)
        d = notify._send(TITLE, BODY, popup_seconds=300)
        assert d["shown"] and d["toast"] == "fail"
        args, kw = fake.popen_calls[0]
        assert Path(args[-1]) == notify.POPUP_SCRIPT
        assert TITLE not in " ".join(args)
        assert kw["env"]["CALSYNC_NOTIFY_TITLE"] == TITLE
        assert kw["env"]["CALSYNC_POPUP_SECONDS"] == "300"
        assert kw["creationflags"] & notify._DETACHED_PROCESS
        assert "MessageBox" not in " ".join(args)  # 포커스를 가져가는 메시지 상자 안 씀

    def test_both_fail_not_shown(self, monkeypatch):
        monkeypatch.setattr(notify, "subprocess", _FakeSubprocess(rc=1, popen_exc=OSError("x")))
        assert notify._send(TITLE, BODY)["shown"] is False

    def test_real_process_blocked_in_tests(self):
        assert notify._send("t", "b")["shown"] is False

    def test_non_interactive_session_logged(self, monkeypatch, caplog):
        monkeypatch.setattr(notify, "subprocess", _FakeSubprocess(rc=0))
        monkeypatch.setattr(notify, "interactive_session", lambda: False)
        with caplog.at_level(logging.WARNING, logger="notify"):
            d = notify._send(TITLE, BODY)
        assert d["interactive_session"] is False
        assert "세션 0" in caplog.text

    def test_demo_touches_no_status(self, monkeypatch):
        fake = _FakeSubprocess(rc=0)
        monkeypatch.setattr(notify, "subprocess", fake)
        d = notify.show_demo()
        assert d["shown"]
        assert not notify.STATUS_PATH.exists()
        env = fake.popen_calls[0][1]["env"]
        assert env["CALSYNC_NOTIFY_TITLE"].startswith("[시연]")


# ── 팝업 창 (Win32 API 가짜) ─────────────────────────────────────────────

class _FakeLib:
    """user32/gdi32/kernel32 대용: 호출만 기록하고 1을 돌려준다."""

    def __init__(self, overrides=None):
        self.calls = []
        self.overrides = overrides or {}

    def __getattr__(self, name):
        def fn(*a):
            self.calls.append((name, a))
            ov = self.overrides.get(name)
            return ov(*a) if callable(ov) else (ov if ov is not None else 1)
        return fn

    def names(self):
        return [n for n, _ in self.calls]


class TestPopupWindow:
    def _fake_api(self, monkeypatch, find=0):
        u = _FakeLib({"CreateWindowExW": 123, "GetMessageW": 0, "FindWindowW": find})
        g, k = _FakeLib(), _FakeLib()
        monkeypatch.setattr(notify_popup, "_api", lambda: (u, g, k))
        return u

    def test_topmost_without_activation(self, monkeypatch):
        u = self._fake_api(monkeypatch)
        assert notify_popup.show("제목", "본문", "힌트", 60) == 0
        (_, create_args), = [c for c in u.calls if c[0] == "CreateWindowExW"]
        ex = create_args[0]
        assert ex & notify_popup.WS_EX_TOPMOST and ex & notify_popup.WS_EX_NOACTIVATE
        assert ex & notify_popup.WS_EX_TOOLWINDOW
        (_, show_args), = [c for c in u.calls if c[0] == "ShowWindow"]
        assert show_args[1] == notify_popup.SW_SHOWNOACTIVATE
        (_, pos_args), = [c for c in u.calls if c[0] == "SetWindowPos"]
        assert pos_args[-1] & notify_popup.SWP_NOACTIVATE
        (_, timer_args), = [c for c in u.calls if c[0] == "SetTimer"]
        assert timer_args[2] == 60_000
        for banned in ("SetForegroundWindow", "SetFocus", "SetActiveWindow", "MessageBoxW"):
            assert banned not in u.names()

    def test_previous_popup_closed_first(self, monkeypatch):
        seq = iter([555, 0])
        u = self._fake_api(monkeypatch, find=lambda *a: next(seq, 0))
        notify_popup.show("제목", "본문", "힌트", 60)
        assert ("PostMessageW", (555, notify_popup.WM_CLOSE, 0, 0)) in u.calls
        assert u.names().index("PostMessageW") < u.names().index("CreateWindowExW")

    def test_selftest_never_shows(self, monkeypatch):
        u = self._fake_api(monkeypatch)
        assert notify_popup.main(["--selftest"]) == 0
        assert "ShowWindow" not in u.names() and "FindWindowW" not in u.names()

    def test_position_bottom_right_of_work_area(self):
        x, y = notify_popup.popup_position((0, 0, 1920, 1040))
        assert x == 1920 - notify_popup.WIDTH - notify_popup.MARGIN
        assert y == 1040 - notify_popup.HEIGHT - notify_popup.MARGIN

    def test_default_lifetime_shorter_than_repeat(self):
        assert notify_popup.DEFAULT_SECONDS < notify.REPEAT_AFTER["connect_fail"].total_seconds()

    @pytest.mark.skipif(sys.platform != "win32", reason="Windows 전용")
    def test_real_win32_signatures_hidden_window(self):
        # 실제 Win32로 창을 '보이지 않게' 만들었다가 바로 닫는다(화면 표시 없음)
        assert notify_popup.show("점검", "점검", "점검", visible=False) == 0


# ── main 통합: 원인 분류·예약 실행에서만 알림·상태 기록 ──────────────────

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


def _outlook_down(env, running):
    def boom(c):
        try:
            raise OSError("COM 서버 없음")
        except OSError as e:
            raise main_mod.OutlookConnectError("Outlook COM 연결 실패") from e

    env.monkeypatch.setattr(main_mod, "_make_outlook", boom)
    env.monkeypatch.setattr(main_mod, "_outlook_process_running", lambda: running)


class TestMainNotify:
    def test_reauth(self, env):
        from auth.google_auth import ReauthRequired

        def boom(c):
            raise ReauthRequired("재로그인 필요")

        env.monkeypatch.setattr(main_mod, "_make_google", boom)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_REAUTH
        assert len(env.sent) == 1 and "재로그인" in env.sent[0][0]
        assert status()["last_failure_cause"] == "reauth"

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

    def test_repeated_stop_runs_alert_once(self, env):
        for _ in range(5):
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert len(env.sent) == 1
        assert status()["consecutive_failures"] == 5

    def test_success_records_and_resets(self, env):
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY  # 미등록
        st.save_fingerprint(FP)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_OK
        s = status()
        assert s["consecutive_failures"] == 0 and s["last_success_at"] and s["last_exit_code"] == 0
        st.FINGERPRINT_PATH.unlink()
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY
        assert len(env.sent) == 2

    def test_connect_fail_alerts_from_4th_run(self, env):
        _outlook_down(env, running=True)  # Outlook은 켜져 있는데 연결 실패
        for n in range(1, 4):
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
            assert env.sent == [], n
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
        assert len(env.sent) == 1 and "연결 실패" in env.sent[0][0]
        s = status()
        assert s["consecutive_failures"] == 4 and s["last_failure_cause"] == "connect_fail"

    def test_outlook_off_never_alerts(self, env):
        _outlook_down(env, running=False)
        for _ in range(10):
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
        assert env.sent == []
        s = status()
        assert s["last_failure_cause"] == "outlook_off" and s["consecutive_failures"] == 0

    def test_process_check_unknown_counts_as_connect_fail(self, env):
        _outlook_down(env, running=None)
        main_mod.main(["--quiet"])
        assert status()["last_failure_cause"] == "connect_fail"

    def test_com_error_after_connect_with_outlook_closed_is_off(self, env):
        from pywintypes import com_error

        st.save_fingerprint(FP)
        env.ms.fingerprint.side_effect = com_error(-2147023174, "RPC 서버 없음", None, None)
        env.monkeypatch.setattr(main_mod, "_outlook_process_running", lambda: False)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
        assert status()["last_failure_cause"] == "outlook_off"

    def test_non_outlook_error_with_outlook_closed_is_connect_fail(self, env):
        st.save_fingerprint(FP)
        env.google.list_events.side_effect = RuntimeError("네트워크 끊김")
        env.monkeypatch.setattr(main_mod, "_outlook_process_running", lambda: False)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
        assert status()["last_failure_cause"] == "connect_fail"

    def test_config_error_counts_as_connect_fail(self, env):
        def bad(cls):
            raise ValueError("설정 없음")

        env.monkeypatch.setattr(main_mod.Config, "load", classmethod(bad))
        for _ in range(4):
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_ERROR
        assert len(env.sent) == 1

    def test_interactive_run_does_not_alert_or_record_failure(self, env):
        assert main_mod.main([]) == main_mod.EXIT_SAFETY
        assert env.sent == [] and not notify.STATUS_PATH.exists()

    @pytest.mark.parametrize("mode", ["--dry-run", "--record-fingerprint"])
    def test_other_modes_neither_alert_nor_record(self, env, mode):
        notify._save_status(dict(notify.empty_status(), consecutive_failures=2))
        before = notify.STATUS_PATH.read_bytes()
        env.google.check_event_status.return_value = "active"
        main_mod.main([mode, "--quiet"])
        assert env.sent == []
        assert notify.STATUS_PATH.read_bytes() == before

    def test_lock_busy_neither_alerts_nor_records(self, env):
        notify._save_status(dict(notify.empty_status(), consecutive_failures=2))
        before = notify.STATUS_PATH.read_bytes()
        assert st.acquire_lock()
        try:
            assert main_mod.main(["--quiet"]) == main_mod.EXIT_OK
        finally:
            st.release_lock()
        assert env.sent == []
        assert notify.STATUS_PATH.read_bytes() == before

    def test_alert_failure_keeps_exit_code(self, env):
        def boom(*a, **k):
            raise RuntimeError("알림 불가")

        env.monkeypatch.setattr(notify, "_send", boom)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY

    def test_notify_import_failure_keeps_exit_code(self, env):
        env.monkeypatch.setitem(sys.modules, "notify", None)  # import notify → ImportError
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_SAFETY

    def test_alert_runs_after_lock_released(self, env):
        seen = []

        def spy(t, b, popup_seconds=None):
            seen.append(st.LOCK_PATH.exists())
            return {"shown": True}

        env.monkeypatch.setattr(notify, "_send", spy)
        main_mod.main(["--quiet"])
        assert seen == [False]
