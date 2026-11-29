"""
④ 한국어 not-found 인식, ⑤ 비대화형 인증, ③ Google 상태 확인 예외 처리 테스트.

실제 Outlook·Google에 연결하지 않는다. 클라이언트는 __init__을 건너뛰고 가짜 내부 객체를 넣는다.
"""

import sys
from pathlib import Path
from unittest.mock import MagicMock

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

pywintypes = pytest.importorskip("pywintypes")

from calendar_api import ms_calendar  # noqa: E402
from calendar_api.ms_calendar import OutlookComClient, _is_not_found  # noqa: E402

DISP_E_EXCEPTION = -2147352567
MAPI_E_NOT_FOUND = -2147221233


def _com_error(hresult, text, scode=None, desc=None):
    excepinfo = None if scode is None else (4096, "Microsoft Outlook", desc, None, 0, scode)
    return pywintypes.com_error(hresult, text, excepinfo, None)


# ── ④ not-found 판별 ──────────────────────────────────────────────────────

class TestNotFound:
    def test_korean_message_with_scode(self):
        e = _com_error(DISP_E_EXCEPTION, "예외가 발생했습니다.", MAPI_E_NOT_FOUND,
                       "지정한 메시지를 찾을 수 없습니다.")
        assert _is_not_found(e)

    def test_korean_message_without_code(self):
        e = _com_error(DISP_E_EXCEPTION, "예외가 발생했습니다.", 0, "지정한 메시지를 찾을 수 없습니다.")
        assert _is_not_found(e)

    def test_numeric_scode_only(self):
        e = _com_error(DISP_E_EXCEPTION, "예외가 발생했습니다.", MAPI_E_NOT_FOUND, "")
        assert _is_not_found(e)

    def test_top_level_hresult(self):
        assert _is_not_found(_com_error(MAPI_E_NOT_FOUND, "오류"))

    def test_unsigned_code(self):
        assert _is_not_found(_com_error(DISP_E_EXCEPTION, "x", MAPI_E_NOT_FOUND & 0xFFFFFFFF, ""))

    def test_english_message(self):
        e = _com_error(DISP_E_EXCEPTION, "Exception occurred.", 0,
                       "The operation failed. An object could not be found.")
        assert _is_not_found(e)

    @pytest.mark.parametrize("hresult,desc", [
        (-2147023174, "RPC 서버를 사용할 수 없습니다."),
        (DISP_E_EXCEPTION, "Outlook이 응답하지 않습니다."),
        (-2147417848, "개체가 연결된 클라이언트에서 연결이 끊어졌습니다."),
        (-2147467259, "The specified profile was not found."),
        (DISP_E_EXCEPTION, "Could not find the folder."),
    ])
    def test_other_errors_not_treated_as_missing(self, hresult, desc):
        assert not _is_not_found(_com_error(hresult, "오류", 0, desc))


def _outlook_with(get_item):
    c = object.__new__(OutlookComClient)
    c._ns = MagicMock()
    c._ns.GetItemFromID.side_effect = get_item
    return c


def test_broad_english_not_found_top_level_is_unknown():
    """다른 '찾을 수 없음' 오류(ERROR_NOT_FOUND 등)는 삭제로 보지 않는다."""
    assert not _is_not_found(pywintypes.com_error(-2147023728, "Element not found.", None, None))


class TestOutlookStatus:
    def test_korean_not_found_is_missing(self):
        err = _com_error(DISP_E_EXCEPTION, "예외가 발생했습니다.", MAPI_E_NOT_FOUND,
                         "지정한 메시지를 찾을 수 없습니다.")

        def raise_(eid):
            raise err

        c = _outlook_with(raise_)
        assert c.check_event_status("x") == "missing"
        assert c.get_event("x") is None

    def test_other_com_error_is_unknown(self):
        err = _com_error(-2147023174, "RPC 서버를 사용할 수 없습니다.")

        def raise_(eid):
            raise err

        c = _outlook_with(raise_)
        assert c.check_event_status("x") == "unknown"
        with pytest.raises(pywintypes.com_error):
            c.get_event("x")

    def test_exists(self):
        item = MagicMock()
        item.Class = 26
        c = _outlook_with(lambda eid: item)
        assert c.check_event_status("x") == "exists"

    def test_outlook_fingerprint_hashes(self):
        c = object.__new__(OutlookComClient)
        c._calendar = MagicMock(StoreID="STORE-RAW", EntryID="FOLDER-RAW")
        c._folder_fallback = False
        fp = c.fingerprint()
        assert "RAW" not in str(fp)
        assert fp["outlook_folder_fallback"] is False


# ── ③ Google 상태 확인: HttpError 외 예외도 unknown ─────────────────────

class TestGoogleStatus:
    def _client(self, exc=None, result=None):
        from calendar_api.google_calendar import GoogleCalendarClient

        c = object.__new__(GoogleCalendarClient)
        c._cal_id = "primary"
        svc = MagicMock()
        ex = svc.events.return_value.get.return_value.execute
        if exc:
            ex.side_effect = exc
        else:
            ex.return_value = result
        c._service = svc
        return c

    @pytest.mark.parametrize("exc", [TimeoutError("시간 초과"), OSError("소켓 오류"), ValueError("응답 이상")])
    def test_non_http_error_is_unknown(self, exc):
        assert self._client(exc=exc).check_event_status("g") == "unknown"

    def test_active_and_cancelled(self):
        assert self._client(result={"status": "confirmed"}).check_event_status("g") == "active"
        assert self._client(result={"status": "cancelled"}).check_event_status("g") == "cancelled"


# ── ⑤ 비대화형 인증 ───────────────────────────────────────────────────────

class _FakeCreds:
    def __init__(self, valid=False, expired=True, refresh_token="r", refresh_exc=None):
        self.valid, self.expired, self.refresh_token = valid, expired, refresh_token
        self._exc = refresh_exc

    def refresh(self, req):
        if self._exc:
            raise self._exc
        self.valid = True

    def to_json(self):
        return "{}"


class TestAuth:
    @pytest.fixture
    def auth(self, monkeypatch):
        from auth import google_auth

        flow = MagicMock()
        monkeypatch.setattr(google_auth.InstalledAppFlow, "from_client_secrets_file",
                            MagicMock(return_value=flow))
        return google_auth, flow

    def test_no_token_raises_reauth_without_browser(self, auth, tmp_path):
        ga, flow = auth
        cred = tmp_path / "credentials.json"
        cred.write_text("{}")
        with pytest.raises(ga.ReauthRequired):
            ga.get_credentials(cred, tmp_path / "token.json")
        flow.run_local_server.assert_not_called()

    def test_refresh_failure_raises_reauth_without_browser(self, auth, tmp_path, monkeypatch):
        ga, flow = auth
        tok = tmp_path / "token.json"
        tok.write_text("{}")
        monkeypatch.setattr(ga.Credentials, "from_authorized_user_file",
                            lambda *a, **k: _FakeCreds(refresh_exc=RuntimeError("invalid_grant")))
        with pytest.raises(ga.ReauthRequired):
            ga.get_credentials(tmp_path / "credentials.json", tok)
        flow.run_local_server.assert_not_called()

    def test_refresh_success_saves_token(self, auth, tmp_path, monkeypatch):
        ga, flow = auth
        tok = tmp_path / "token.json"
        tok.write_text("old")
        monkeypatch.setattr(ga.Credentials, "from_authorized_user_file", lambda *a, **k: _FakeCreds())
        ga.get_credentials(tmp_path / "c.json", tok)
        assert tok.read_text() == "{}"
        assert not (tmp_path / "token.json.tmp").exists()

    def test_interactive_login_uses_browser(self, auth, tmp_path):
        ga, flow = auth
        cred = tmp_path / "credentials.json"
        cred.write_text("{}")
        flow.run_local_server.return_value = _FakeCreds(valid=True)
        ga.get_credentials(cred, tmp_path / "token.json", force_reauth=True, interactive=True)
        flow.run_local_server.assert_called_once()

    def test_force_reauth_requires_interactive(self, auth, tmp_path):
        ga, _ = auth
        with pytest.raises(ValueError):
            ga.get_credentials(tmp_path / "c", tmp_path / "t", force_reauth=True)
