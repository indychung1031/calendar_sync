import os
from dataclasses import dataclass
from pathlib import Path

from dotenv import load_dotenv

# Programs/ 기준 프로젝트 루트의 .env 로드
_PROJECT_ROOT = Path(__file__).parent.parent
load_dotenv(_PROJECT_ROOT / ".env")

# 대량 변경 차단 기본 한도 (.env에서 바꿀 수 있음). 30분 주기 평상시 변경량보다 넉넉히,
# 계정 교체·상태 손상 같은 사고(수십~수백 건)는 걸리도록 정했다.
_DEFAULT_MAX_CREATES = 30
_DEFAULT_MAX_UPDATES = 50
_DEFAULT_MAX_DELETES = 10


def _req(key: str) -> str:
    val = os.getenv(key, "").strip()
    if not val:
        raise ValueError(f"필수 환경 변수 누락: {key} (.env 파일 확인)")
    return val


def _int(key: str, default: int) -> int:
    raw = os.getenv(key, "").strip()
    if not raw:
        return default
    try:
        val = int(raw)
    except ValueError as e:
        raise ValueError(f"환경 변수 {key}는 정수여야 함") from e
    if val < 0:
        raise ValueError(f"환경 변수 {key}는 0 이상이어야 함")
    return val


@dataclass
class Config:
    google_credentials_path: Path
    google_token_path: Path
    google_calendar_id: str

    ms_calendar_id: str  # 빈 문자열 = Outlook 기본 캘린더

    sync_recurring_horizon_days: int

    sync_max_creates: int = _DEFAULT_MAX_CREATES
    sync_max_updates: int = _DEFAULT_MAX_UPDATES
    sync_max_deletes: int = _DEFAULT_MAX_DELETES

    @classmethod
    def load(cls) -> "Config":
        return cls(
            google_credentials_path=_PROJECT_ROOT / _req("GOOGLE_CREDENTIALS_PATH"),
            google_token_path=_PROJECT_ROOT / _req("GOOGLE_TOKEN_PATH"),
            google_calendar_id=os.getenv("GOOGLE_CALENDAR_ID", "primary"),
            ms_calendar_id=os.getenv("MS_CALENDAR_ID", "").strip(),
            sync_recurring_horizon_days=int(
                os.getenv("SYNC_RECURRING_HORIZON_DAYS", "365")
            ),
            sync_max_creates=_int("SYNC_MAX_CREATES", _DEFAULT_MAX_CREATES),
            sync_max_updates=_int("SYNC_MAX_UPDATES", _DEFAULT_MAX_UPDATES),
            sync_max_deletes=_int("SYNC_MAX_DELETES", _DEFAULT_MAX_DELETES),
        )
