"""
로컬 동기화 상태 관리: last_sync.json, event_map.json, fingerprint.json, sync.lock.

경로 기본값은 호출 시점에 모듈 상수에서 읽는다(인자 기본값으로 고정하지 않음).
테스트가 모듈 상수를 임시 폴더로 바꿔 실제 상태 파일을 덮어쓰지 않게 하기 위함이다.
"""

from __future__ import annotations  # 클래스 안의 set() 메서드가 내장 set 타입 표기를 가리지 않게

import json
import os
import shutil
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

_SYNC_DIR = Path(__file__).parent

LOCK_PATH = _SYNC_DIR / "sync.lock"
LAST_SYNC_PATH = _SYNC_DIR / "last_sync.json"
EVENT_MAP_PATH = _SYNC_DIR / "event_map.json"
FINGERPRINT_PATH = _SYNC_DIR / "fingerprint.json"

# 2시간 경과한 lock 파일은 비정상 종료로 간주하고 무시
_LOCK_TIMEOUT_SECONDS = 7200


class StateError(Exception):
    """상태 파일이 없거나 손상되어 안전하게 동기화할 수 없음."""


def _resolve(path: Path | None, default_name: str) -> Path:
    """path가 None이면 호출 시점의 모듈 상수를 사용."""
    if path is not None:
        return Path(path)
    return globals()[default_name]


def atomic_write_text(path: Path, text: str) -> None:
    """임시 파일에 쓴 뒤 교체한다. 쓰는 중 중단돼도 기존 파일이 반쯤 깨지지 않는다."""
    path = Path(path)
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, path)


# ── 잠금 파일 ──────────────────────────────────────────────────────────────

def acquire_lock(lock_path: Path | None = None) -> bool:
    """잠금 파일 생성. 유효한 잠금이 이미 존재하면 False 반환."""
    lock_path = _resolve(lock_path, "LOCK_PATH")
    if lock_path.exists():
        try:
            data = json.loads(lock_path.read_text(encoding="utf-8"))
            started_at = datetime.fromisoformat(data["started_at"])
            elapsed = (datetime.now(timezone.utc) - started_at).total_seconds()
            if elapsed < _LOCK_TIMEOUT_SECONDS:
                return False
        except (json.JSONDecodeError, KeyError, ValueError):
            pass  # 손상된 잠금 파일은 무시

    lock_path.write_text(
        json.dumps(
            {"pid": os.getpid(), "started_at": datetime.now(timezone.utc).isoformat()},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    return True


def release_lock(lock_path: Path | None = None) -> None:
    _resolve(lock_path, "LOCK_PATH").unlink(missing_ok=True)


# ── 마지막 동기화 상태 ─────────────────────────────────────────────────────

@dataclass
class LastSync:
    last_sync_at: str = ""
    google_updated_min: str = ""   # 다음 Google 증분 조회의 updatedMin
    ms_delta_link: str = ""        # COM 방식 마커 (MS Graph 잔재)
    path: Path | None = field(default=None, repr=False, compare=False)
    readonly: bool = field(default=False, repr=False, compare=False)

    def is_initial(self) -> bool:
        return not self.last_sync_at

    def save(self, path: Path | None = None) -> None:
        if self.readonly:
            return  # 미리 보기: 상태를 저장하지 않음
        target = Path(path) if path is not None else _resolve(self.path, "LAST_SYNC_PATH")
        atomic_write_text(
            target,
            json.dumps(
                {
                    "last_sync_at": self.last_sync_at,
                    "google_updated_min": self.google_updated_min,
                    "ms_delta_link": self.ms_delta_link,
                },
                indent=2,
                ensure_ascii=False,
            ),
        )

    @classmethod
    def load(cls, path: Path | None = None, *, strict: bool = False) -> "LastSync":
        """strict=True이면 파일이 없거나 손상됐을 때 StateError (조용히 최초 동기화로 넘어가지 않음)."""
        path = _resolve(path, "LAST_SYNC_PATH")
        if not path.exists():
            if strict:
                raise StateError(f"상태 파일 없음: {path.name}")
            return cls(path=path)
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                raise ValueError("JSON 객체가 아님")
            obj = cls(
                last_sync_at=data.get("last_sync_at", ""),
                google_updated_min=data.get("google_updated_min", ""),
                ms_delta_link=data.get("ms_delta_link", ""),
                path=path,
            )
        except (json.JSONDecodeError, KeyError, ValueError) as e:
            if strict:
                raise StateError(f"상태 파일 손상: {path.name} ({e})") from e
            return cls(path=path)
        if strict and obj.is_initial():
            raise StateError(f"상태 파일에 last_sync_at 없음: {path.name}")
        return obj


# ── 이벤트 매핑 테이블 ─────────────────────────────────────────────────────

class EventMap:
    """
    Google ↔ Outlook 이벤트 ID + 수정 시각 매핑 테이블.

    구조:
      {
        "<google_id>": {
          "outlook_id": "<outlook_id>",
          "google_modified": "<UTC ISO>",
          "outlook_modified": "<UTC ISO>"
        }
      }

    google_modified / outlook_modified에는 서버가 반환한 실제 수정 시각을 저장한다.
    API 응답값을 그대로 저장해야 무한 루프 방지 로직이 정상 동작한다.
    """

    def __init__(
        self,
        data: dict | None = None,
        path: Path | None = None,
        *,
        readonly: bool = False,
    ):
        self._data: dict = data or {}
        self._path = _resolve(path, "EVENT_MAP_PATH")
        self._bak_path = Path(str(self._path) + ".bak")
        self.readonly = readonly

    @classmethod
    def load(cls, path: Path | None = None, *, strict: bool = False) -> "EventMap":
        """strict=True이면 파일이 없거나 손상됐을 때 StateError.

        손상 시 .bak으로 조용히 되돌리지 않는다 — 오래된 매핑으로 돌면 중복·삭제가
        생길 수 있으므로 사람이 확인하고 복구하게 한다.
        """
        path = _resolve(path, "EVENT_MAP_PATH")
        if not path.exists():
            if strict:
                raise StateError(f"상태 파일 없음: {path.name}")
            return cls(path=path)
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                raise ValueError("JSON 객체가 아님")
            return cls(data=data, path=path)
        except (json.JSONDecodeError, ValueError) as e:
            if strict:
                raise StateError(
                    f"상태 파일 손상: {path.name} ({e}). "
                    f"백업 {path.name}.bak 확인 후 수동 복구 필요"
                ) from e
            # 비엄격 모드(하위 호환): .bak 복구 시도
            bak = Path(str(path) + ".bak")
            if bak.exists():
                try:
                    data = json.loads(bak.read_text(encoding="utf-8"))
                    return cls(data=data, path=path)
                except json.JSONDecodeError:
                    pass
            return cls(path=path)

    def snapshot(self) -> dict:
        """현재 매핑의 깊은 복사본 (미리 보기·사전 시뮬레이션용)."""
        return json.loads(json.dumps(self._data))

    def save(self) -> None:
        if self.readonly:
            return  # 미리 보기: 상태를 저장하지 않음
        # 덮어쓰기 전 백업
        if self._path.exists():
            shutil.copy2(self._path, self._bak_path)
        atomic_write_text(
            self._path, json.dumps(self._data, indent=2, ensure_ascii=False)
        )

    def get(self, google_id: str) -> dict | None:
        return self._data.get(google_id)

    def set(
        self,
        google_id: str,
        outlook_id: str,
        google_modified: str,
        outlook_modified: str,
    ) -> None:
        existing = self._data.get(google_id, {})
        self._data[google_id] = {
            "outlook_id": outlook_id,
            "google_modified": google_modified,
            "outlook_modified": outlook_modified,
            "outlook_missing_since": existing.get("outlook_missing_since"),
            "google_delete_pending_since": existing.get("google_delete_pending_since"),
        }

    def mark_outlook_missing(self, google_id: str) -> None:
        """Outlook 삭제 1차 감지 — 다음 동기화까지 보류."""
        entry = self._data.get(google_id)
        if entry and not entry.get("outlook_missing_since"):
            entry["outlook_missing_since"] = datetime.now(timezone.utc).isoformat()

    def clear_outlook_missing(self, google_id: str) -> None:
        entry = self._data.get(google_id)
        if entry:
            entry.pop("outlook_missing_since", None)

    def is_outlook_missing_pending(self, google_id: str) -> bool:
        return bool(self._data.get(google_id, {}).get("outlook_missing_since"))

    def mark_google_delete_pending(self, google_id: str) -> None:
        """Google 삭제 1차 감지 — 다음 동기화까지 보류."""
        entry = self._data.get(google_id)
        if entry and not entry.get("google_delete_pending_since"):
            entry["google_delete_pending_since"] = datetime.now(timezone.utc).isoformat()

    def clear_google_delete_pending(self, google_id: str) -> None:
        entry = self._data.get(google_id)
        if entry:
            entry.pop("google_delete_pending_since", None)

    def is_google_delete_pending(self, google_id: str) -> bool:
        return bool(self._data.get(google_id, {}).get("google_delete_pending_since"))

    def pending_ids(self) -> set[str]:
        """삭제 보류(어느 방향이든) 중인 google_id 집합."""
        return {
            gid
            for gid, e in self._data.items()
            if e.get("outlook_missing_since") or e.get("google_delete_pending_since")
        }

    def remove(self, google_id: str) -> None:
        self._data.pop(google_id, None)

    def find_by_outlook_id(self, outlook_id: str) -> str | None:
        """outlook_id로 google_id 역조회."""
        for gid, entry in self._data.items():
            if entry.get("outlook_id") == outlook_id:
                return gid
        return None

    def clear(self) -> None:
        self._data.clear()

    def items(self):
        return self._data.items()

    def __len__(self) -> int:
        return len(self._data)

    def __contains__(self, google_id: str) -> bool:
        return google_id in self._data


# ── 계정·캘린더 지문 ───────────────────────────────────────────────────────

def load_fingerprint(path: Path | None = None) -> dict | None:
    """저장된 지문. 없으면 None, 손상이면 StateError."""
    path = _resolve(path, "FINGERPRINT_PATH")
    if not path.exists():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError("JSON 객체가 아님")
        return data
    except (json.JSONDecodeError, ValueError) as e:
        raise StateError(f"지문 파일 손상: {path.name} ({e})") from e


def save_fingerprint(fp: dict, path: Path | None = None) -> None:
    path = _resolve(path, "FINGERPRINT_PATH")
    data = dict(fp)
    data["recorded_at"] = datetime.now(timezone.utc).isoformat()
    atomic_write_text(path, json.dumps(data, indent=2, ensure_ascii=False))


# ── 동기화 통계 ────────────────────────────────────────────────────────────

@dataclass
class SyncStats:
    added: int = 0
    updated: int = 0
    deleted: int = 0
    errors: int = 0

    def summary(self) -> str:
        return (
            f"추가 {self.added}건 / 수정 {self.updated}건 / "
            f"삭제 {self.deleted}건 / 오류 {self.errors}건"
        )
