"""
1단계 안전 수정 테스트 (검토서 ①~⑥ + 미리 보기).

모든 캘린더는 가짜 객체(MagicMock)다. 상태 파일은 conftest가 임시 폴더로 돌린다.
"""

import json
import sys
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import main as main_mod
from sync import state as st
from sync.guard import Limits, WriteGuard, plan_sync, run_guarded_sync
from sync.state import EventMap, LastSync, StateError
from sync.sync_engine import MassChangeAbort, SyncEngine

WRITE_METHODS = ("create_event", "update_event", "delete_event")


def _g(gid, title="회의", start="2025-06-29T00:00:00Z", updated="2025-06-29T00:30:00Z", status="confirmed"):
    return {
        "id": gid, "summary": title, "status": status, "updated": updated,
        "start": {"dateTime": start, "timeZone": "UTC"},
        "end": {"dateTime": start, "timeZone": "UTC"},
    }


def _o(oid, title="회의", start="2025-06-29T00:00:00.0000000", mod="2025-06-29T00:30:00Z"):
    return {
        "id": oid, "subject": title, "isAllDay": False, "lastModifiedDateTime": mod,
        "start": {"dateTime": start, "timeZone": "UTC"},
        "end": {"dateTime": start, "timeZone": "UTC"},
        "body": {"contentType": "text", "content": ""}, "location": {"displayName": ""},
    }


def _clients(com=True):
    google, ms = MagicMock(), MagicMock()
    ms.supports_delta = not com
    google.list_events.return_value = []
    ms.list_events_delta.return_value = ([], "outlook_com_v1")
    google.get_event.return_value = None
    ms.get_event.return_value = None
    return google, ms


def _assert_no_writes(*clients):
    for c in clients:
        for m in WRITE_METHODS:
            getattr(c, m).assert_not_called()


def _incremental_state(n_mapped=0):
    em = EventMap()
    for i in range(n_mapped):
        em.set(f"g{i}", f"o{i}", "2025-06-29T00:30:00Z", "2025-06-29T00:30:00Z")
    ls = LastSync(
        last_sync_at="2025-06-29T00:30:00Z",
        google_updated_min="2025-06-29T00:30:00Z",
        ms_delta_link="outlook_com_v1",
    )
    return em, ls


def _hash(p: Path):
    return p.read_bytes() if p.exists() else None


LIMITS = Limits(max_creates=30, max_updates=50, max_deletes=10)


# ── ⑥ 테스트 격리 ─────────────────────────────────────────────────────────

class TestIsolation:
    def test_default_lastsync_writes_only_to_patched_path(self, _isolate):
        google, ms = _clients()
        ms.list_events_initial.return_value = ([], "outlook_com_v1")
        engine = SyncEngine(google, ms, EventMap(), LastSync())
        engine.run()
        assert st.LAST_SYNC_PATH.parent == _isolate
        assert st.LAST_SYNC_PATH.exists()

    def test_real_paths_are_not_module_defaults(self):
        # 모듈 상수가 임시 폴더로 바뀌어 있어야 함 (실제 Programs/sync 아님)
        real = Path(st.__file__).parent
        assert st.LAST_SYNC_PATH.parent != real
        assert st.EVENT_MAP_PATH.parent != real


# ── 미리 보기 + ① 대량 변경 차단 ──────────────────────────────────────────

class TestDryRunAndMassGuard:
    def test_plan_makes_no_writes_and_saves_nothing(self):
        google, ms = _clients()
        em, ls = _incremental_state(1)
        em.save(); ls.save()
        before = (_hash(st.EVENT_MAP_PATH), _hash(st.LAST_SYNC_PATH))
        google.list_events.return_value = [_g("g_new", "새 일정"), _g("g0", updated="2025-07-01T00:00:00Z")]
        ms.list_events_delta.return_value = ([_o("o0"), _o("o_new", "아웃룩 새 일정")], "outlook_com_v1")

        plan = plan_sync(google, ms, em, ls)

        _assert_no_writes(google, ms)
        assert plan.count("create") == 2
        assert plan.count("update") == 1
        assert (_hash(st.EVENT_MAP_PATH), _hash(st.LAST_SYNC_PATH)) == before
        assert em.get("g0")["google_modified"] == "2025-06-29T00:30:00Z"  # 원본 매핑 불변
        assert len(em) == 1

    def test_plan_does_not_persist_first_delete_mark(self):
        """미리 보기가 1차 삭제 보류를 저장하면 2회 확인의 1회로 계산돼 버린다."""
        google, ms = _clients()
        em, ls = _incremental_state(3)
        ms.check_event_status.return_value = "missing"
        plan = plan_sync(google, ms, em, ls)
        assert len(plan.new_delete_marks) == 3
        assert em.pending_ids() == set()

    def test_all_outlook_ids_missing_is_blocked_before_any_write(self):
        """PC 이전으로 EntryID가 전부 바뀐 상황: 226건 보류 표시 → 사전 차단."""
        google, ms = _clients()
        em, ls = _incremental_state(226)
        em.save()
        before = _hash(st.EVENT_MAP_PATH)
        ms.check_event_status.return_value = "missing"
        with pytest.raises(MassChangeAbort):
            run_guarded_sync(google, ms, em, ls, LIMITS)
        _assert_no_writes(google, ms)
        assert em.pending_ids() == set()
        assert _hash(st.EVENT_MAP_PATH) == before

    def test_mass_deletes_on_second_pass_blocked(self):
        """이미 1차 보류된 다수 일정의 실제 삭제도 한도로 막힌다."""
        google, ms = _clients()
        em, ls = _incremental_state(20)
        for gid, _ in list(em.items()):
            em.mark_outlook_missing(gid)
        ms.check_event_status.return_value = "missing"
        with pytest.raises(MassChangeAbort):
            run_guarded_sync(google, ms, em, ls, LIMITS)
        _assert_no_writes(google, ms)

    def test_mass_creates_blocked(self):
        google, ms = _clients()
        em, ls = _incremental_state(0)
        google.list_events.return_value = [_g(f"n{i}", f"일정{i}") for i in range(31)]
        with pytest.raises(MassChangeAbort):
            run_guarded_sync(google, ms, em, ls, LIMITS)
        _assert_no_writes(google, ms)

    def test_within_limits_applies(self):
        google, ms = _clients()
        em, ls = _incremental_state(0)
        google.list_events.return_value = [_g("n1", "일정")]
        ms.create_event.return_value = _o("o_n1")
        stats = run_guarded_sync(google, ms, em, ls, LIMITS)
        assert stats.added == 1
        ms.create_event.assert_called_once()

    def test_allow_mass_change_skips_limit(self):
        google, ms = _clients()
        em, ls = _incremental_state(0)
        google.list_events.return_value = [_g(f"n{i}") for i in range(40)]
        ms.create_event.side_effect = lambda body: _o("o-" + body["subject"] + str(ms.create_event.call_count))
        stats = run_guarded_sync(google, ms, em, ls, None)
        assert stats.added == 40

    def test_runtime_limit_not_swallowed_by_engine(self):
        """실행 중 한도 초과 예외는 개별 작업 오류처럼 삼켜지지 않고 회차를 중단한다."""
        google, ms = _clients()
        em, ls = _incremental_state(0)
        google.list_events.return_value = [_g("n1"), _g("n2"), _g("n3")]
        ms.create_event.side_effect = lambda body: _o(f"o{ms.create_event.call_count}")
        counter = {"create": 0, "update": 0, "delete": 0}
        lim = Limits(1, 50, 10)
        g = WriteGuard(google, "google", dry_run=False, limits=lim, counter=counter)
        m = WriteGuard(ms, "outlook", dry_run=False, limits=lim, counter=counter)
        with pytest.raises(MassChangeAbort):
            SyncEngine(g, m, em, ls).run()
        assert ms.create_event.call_count == 1

    def test_guard_blocks_unknown_attributes(self):
        g = WriteGuard(MagicMock(), "google", dry_run=True)
        with pytest.raises(AttributeError):
            g.some_new_write_method  # noqa: B018


# ── ③ 작업 단위 저장·원자적 쓰기·상태 파일 손상 ─────────────────────────

class TestStatePersistence:
    def test_mapping_saved_after_each_create_even_if_run_dies(self):
        google, ms = _clients()
        em, ls = _incremental_state(0)
        em.save(); ls.save()
        google.list_events.return_value = [_g("n1", "첫째"), _g("n2", "둘째")]

        def create(body):
            if ms.create_event.call_count == 1:
                return _o("o_n1")
            raise SystemExit("프로세스 강제 종료 흉내")  # except Exception에 안 잡히는 중단

        ms.create_event.side_effect = create
        with pytest.raises(SystemExit):
            SyncEngine(google, ms, em, ls).run()
        on_disk = json.loads(st.EVENT_MAP_PATH.read_text(encoding="utf-8"))
        assert on_disk["n1"]["outlook_id"] == "o_n1"
        # last_sync는 성공 회차 끝에서만 갱신 → 그대로
        assert json.loads(st.LAST_SYNC_PATH.read_text(encoding="utf-8"))["last_sync_at"] == "2025-06-29T00:30:00Z"

    def test_atomic_write_leaves_no_tmp(self):
        em = EventMap()
        em.set("g", "o", "t", "t")
        em.save()
        assert not Path(str(st.EVENT_MAP_PATH) + ".tmp").exists()

    @pytest.mark.parametrize("which", ["event_map", "last_sync"])
    def test_missing_state_aborts(self, which):
        em, ls = _incremental_state(1)
        em.save(); ls.save()
        (st.EVENT_MAP_PATH if which == "event_map" else st.LAST_SYNC_PATH).unlink()
        with pytest.raises(StateError):
            main_mod._load_state(SimpleNamespace(init=False))

    @pytest.mark.parametrize("which", ["event_map", "last_sync"])
    def test_corrupt_state_aborts(self, which):
        em, ls = _incremental_state(1)
        em.save(); ls.save()
        (st.EVENT_MAP_PATH if which == "event_map" else st.LAST_SYNC_PATH).write_text("{깨짐", encoding="utf-8")
        with pytest.raises(StateError):
            main_mod._load_state(SimpleNamespace(init=False))

    def test_init_refused_when_state_exists(self):
        em, _ = _incremental_state(1)
        em.save()
        with pytest.raises(main_mod.SafetyAbort):
            main_mod._load_state(SimpleNamespace(init=True))

    def test_init_allowed_when_no_state(self):
        em, ls = main_mod._load_state(SimpleNamespace(init=True))
        assert len(em) == 0 and ls.is_initial()


# ── ② 계정·캘린더 지문 ────────────────────────────────────────────────────

FP = {"google_account": "a", "google_calendar": "c", "outlook_store": "s", "outlook_folder": "f"}


def _fp_clients(fp=FP, fallback=False):
    google, ms = _clients()
    google.fingerprint.return_value = {k: fp[k] for k in ("google_account", "google_calendar")}
    ms.fingerprint.return_value = {
        "outlook_store": fp["outlook_store"], "outlook_folder": fp["outlook_folder"],
        "outlook_folder_fallback": fallback,
    }
    return google, ms


class TestFingerprint:
    def test_unregistered_aborts(self):
        google, ms = _fp_clients()
        with pytest.raises(main_mod.SafetyAbort, match="미등록"):
            main_mod.check_fingerprint(google, ms, allow_record_on_init=False)

    @pytest.mark.parametrize("key", ["google_account", "google_calendar", "outlook_store", "outlook_folder"])
    def test_any_difference_aborts(self, key):
        st.save_fingerprint(FP)
        changed = dict(FP, **{key: "다름"})
        google, ms = _fp_clients(changed)
        with pytest.raises(main_mod.SafetyAbort, match=key):
            main_mod.check_fingerprint(google, ms, allow_record_on_init=False)

    def test_match_passes(self):
        st.save_fingerprint(FP)
        google, ms = _fp_clients()
        main_mod.check_fingerprint(google, ms, allow_record_on_init=False)

    def test_folder_fallback_aborts(self):
        st.save_fingerprint(FP)
        google, ms = _fp_clients(fallback=True)
        with pytest.raises(main_mod.SafetyAbort):
            main_mod.check_fingerprint(google, ms, allow_record_on_init=False)

    def test_record_refused_when_many_mapped_missing(self):
        google, ms = _fp_clients()
        em, _ = _incremental_state(10)
        google.check_event_status.return_value = "active"
        ms.check_event_status.return_value = "missing"
        with pytest.raises(main_mod.SafetyAbort):
            main_mod._record_fingerprint(google, ms, em)
        assert st.load_fingerprint() is None

    def test_record_ok_when_healthy(self):
        google, ms = _fp_clients()
        em, _ = _incremental_state(10)
        google.check_event_status.return_value = "active"
        ms.check_event_status.return_value = "exists"
        main_mod._record_fingerprint(google, ms, em)
        assert main_mod.compare_fingerprint(st.load_fingerprint(), FP) == []

    def test_google_fingerprint_hashes_ids(self):
        from calendar_api.google_calendar import GoogleCalendarClient

        c = object.__new__(GoogleCalendarClient)
        c._cal_id = "primary"
        svc = MagicMock()
        svc.calendars.return_value.get.return_value.execute.return_value = {"id": "someone@example.com"}
        c._service = svc
        fp = c.fingerprint()
        assert "someone@example.com" not in json.dumps(fp)
        assert len(fp["google_account"]) == 16


# ── main 통합 (가짜 클라이언트) ───────────────────────────────────────────

class TestMainFlow:
    @pytest.fixture
    def env(self, monkeypatch):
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
        return google, ms

    def test_dry_run_changes_nothing(self, env, capsys):
        google, ms = env
        google.check_event_status.return_value = "active"
        ms.check_event_status.return_value = "missing"
        google.list_events.return_value = [_g("new", "새 일정")]
        before = (_hash(st.EVENT_MAP_PATH), _hash(st.LAST_SYNC_PATH), _hash(st.FINGERPRINT_PATH))
        assert main_mod.main(["--dry-run"]) == main_mod.EXIT_OK
        _assert_no_writes(google, ms)
        assert (_hash(st.EVENT_MAP_PATH), _hash(st.LAST_SYNC_PATH), _hash(st.FINGERPRINT_PATH)) == before
        out = capsys.readouterr().out
        assert "미리 보기" in out and "새 일정" in out and "삭제 보류" in out
        assert not st.LOCK_PATH.exists()

    def test_sync_without_fingerprint_aborts(self, env):
        google, ms = env
        google.list_events.return_value = [_g("new")]
        assert main_mod.main([]) == main_mod.EXIT_SAFETY
        _assert_no_writes(google, ms)

    def test_sync_with_fingerprint_runs(self, env):
        google, ms = env
        st.save_fingerprint(FP)
        ms.check_event_status.return_value = "exists"
        google.list_events.return_value = [_g("new")]
        ms.create_event.return_value = _o("o_new")
        assert main_mod.main([]) == main_mod.EXIT_OK
        ms.create_event.assert_called_once()

    def test_mass_change_exit_code(self, env):
        google, ms = env
        st.save_fingerprint(FP)
        ms.check_event_status.return_value = "exists"
        google.list_events.return_value = [_g(f"n{i}") for i in range(31)]
        assert main_mod.main([]) == main_mod.EXIT_SAFETY
        _assert_no_writes(google, ms)

    def test_missing_state_exit_code(self, env):
        st.LAST_SYNC_PATH.unlink()
        assert main_mod.main([]) == main_mod.EXIT_SAFETY

    def test_reauth_exit_code_and_lock_released(self, env, monkeypatch):
        from auth.google_auth import ReauthRequired

        def boom(c):
            raise ReauthRequired("재로그인 필요")

        monkeypatch.setattr(main_mod, "_make_google", boom)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_REAUTH
        assert not st.LOCK_PATH.exists()

# ── 검증 v1 후속: 저장 실패 전파·비율 검사·실행 중 토큰 갱신 실패 ────────

class TestVerificationFollowups:
    def test_persist_failure_in_reconcile_aborts(self, monkeypatch):
        """보정 경로의 except가 매핑 저장 실패를 삼키지 않는다."""
        from sync.sync_engine import StateSaveError

        google, ms = _clients()
        em, ls = _incremental_state(5)
        google.get_event.side_effect = lambda gid: _g(gid, updated="2025-07-01T00:00:00Z")
        ms.get_event.side_effect = lambda oid: _o(oid)
        ms.check_event_status.return_value = "exists"
        ms.update_event.side_effect = lambda oid, body: _o(oid, mod="2025-07-01T00:01:00Z")

        def broken_save():
            raise OSError("디스크 가득 참")

        monkeypatch.setattr(em, "save", broken_save)
        with pytest.raises(StateSaveError):
            SyncEngine(google, ms, em, ls).run()
        assert ms.update_event.call_count == 1

    def test_small_map_all_missing_blocked_by_ratio(self):
        """매핑이 건수 한도보다 적어도 절반 넘게 사라지면 차단."""
        google, ms = _clients()
        em, ls = _incremental_state(8)
        ms.check_event_status.return_value = "missing"
        with pytest.raises(MassChangeAbort, match="초과"):
            run_guarded_sync(google, ms, em, ls, LIMITS)
        _assert_no_writes(google, ms)
        assert em.pending_ids() == set()

    def test_few_deletes_in_large_map_allowed(self):
        google, ms = _clients()
        em, ls = _incremental_state(20)
        ms.list_events_delta.return_value = ([_o(f"o{i}") for i in range(1, 20)], "outlook_com_v1")
        google.get_event.side_effect = lambda gid: _g(gid)
        google.check_event_status.return_value = "active"
        ms.check_event_status.return_value = "missing"
        run_guarded_sync(google, ms, em, ls, LIMITS)
        assert em.is_outlook_missing_pending("g0")

    def test_refresh_error_during_run_exit_2(self, monkeypatch):
        from google.auth.exceptions import RefreshError

        cfg = SimpleNamespace(
            google_credentials_path=Path("x"), google_token_path=Path("y"),
            google_calendar_id="primary", ms_calendar_id="", sync_recurring_horizon_days=365,
            sync_max_creates=30, sync_max_updates=50, sync_max_deletes=10,
        )
        monkeypatch.setattr(main_mod.Config, "load", classmethod(lambda cls: cfg))
        google, ms = _fp_clients()
        google.list_events.side_effect = RefreshError("invalid_grant")
        monkeypatch.setattr(main_mod, "_make_google", lambda c: google)
        monkeypatch.setattr(main_mod, "_make_outlook", lambda c: ms)
        em, ls = _incremental_state(1)
        em.save(); ls.save()
        st.save_fingerprint(FP)
        assert main_mod.main(["--quiet"]) == main_mod.EXIT_REAUTH
        assert not st.LOCK_PATH.exists()
        _assert_no_writes(google, ms)
