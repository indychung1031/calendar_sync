"""Google Calendar OAuth 2.0 인증 (Installed App flow).

동기화 실행(예약·수동)은 절대 브라우저를 열지 않는다(비대화형).
토큰이 없거나 갱신에 실패하면 ReauthRequired를 내고 끝낸다 — 예전처럼
run_local_server에서 브라우저를 기다리며 잠금을 쥔 채 멈추지 않게 하기 위함이다.
대화형 로그인은 `python main.py --login`으로만 한다.
"""

import logging
import os
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow

_SCOPES = ["https://www.googleapis.com/auth/calendar"]
logger = logging.getLogger(__name__)

REAUTH_HINT = "Google 재로그인 필요: Programs 폴더에서 `python main.py --login` 실행 (브라우저 로그인)"


class ReauthRequired(Exception):
    """저장된 토큰으로 인증할 수 없음 — 사용자가 대화형 로그인을 해야 함."""


def get_credentials(
    credentials_path: Path,
    token_path: Path,
    force_reauth: bool = False,
    *,
    interactive: bool = False,
) -> Credentials:
    """
    저장된 토큰으로 자격증명 반환.

    interactive=False(기본, 동기화 실행): 토큰 없음·손상·갱신 실패 시 ReauthRequired.
    interactive=True(--login 전용): 필요하면 브라우저 인증을 실행한다.
    force_reauth=True 이면 기존 토큰을 무시하고 재인증한다(interactive 필수).
    """
    if force_reauth and not interactive:
        raise ValueError("force_reauth는 대화형 로그인에서만 사용")

    creds: Credentials | None = None

    if not force_reauth and token_path.exists():
        try:
            creds = Credentials.from_authorized_user_file(str(token_path), _SCOPES)
        except Exception as e:
            logger.warning("Google 토큰 파일 읽기 실패: %s", e)
            creds = None

    if creds and creds.valid:
        return creds

    if creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
            _save_token(creds, token_path)
            logger.info("Google 액세스 토큰 갱신 완료")
            return creds
        except Exception as e:
            logger.warning("Google 토큰 갱신 실패: %s", e)

    if not interactive:
        raise ReauthRequired(REAUTH_HINT)

    # ── 대화형 로그인 (--login) ──
    if not credentials_path.exists():
        raise FileNotFoundError(
            f"Google credentials.json 파일 없음: {credentials_path}\n"
            "Google Cloud Console에서 OAuth 2.0 클라이언트 ID를 다운로드하세요."
        )

    flow = InstalledAppFlow.from_client_secrets_file(str(credentials_path), _SCOPES)
    creds = flow.run_local_server(port=0)
    _save_token(creds, token_path)
    logger.info("Google 인증 완료, 토큰 저장")
    return creds


def _save_token(creds: Credentials, token_path: Path) -> None:
    """임시 파일에 쓴 뒤 교체 (쓰는 중 중단돼도 토큰 파일이 깨지지 않게)."""
    tmp = token_path.with_name(token_path.name + ".tmp")
    tmp.write_text(creds.to_json(), encoding="utf-8")
    os.replace(tmp, token_path)
