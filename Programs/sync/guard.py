"""
쓰기 보호 장치: 미리 보기(dry-run)와 대량 변경 차단.

- WriteGuard: 캘린더 클라이언트를 감싸 쓰기 호출(create·update·delete)을 센다.
  dry_run=True이면 실제로 호출하지 않고 기록만 하며 가짜 결과를 돌려준다.
  허용 목록에 없는 속성은 막는다(새 쓰기 메서드가 생겨도 미리 보기에서 새지 않게).
- plan_sync(): 상태 사본으로 엔진을 한 번 모의 실행해 예정 작업을 모은다.
  미리 보기 출력과 대량 변경 사전 판정에 같이 쓴다.
- run_guarded_sync(): 사전 판정 → 임계값 안이면 실제 실행(실행 중에도 같은 한도로 감시).
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field

from sync.state import EventMap, LastSync
from sync.sync_engine import MassChangeAbort, SyncEngine

logger = logging.getLogger(__name__)

# 비율 검사: 매핑이 이 건수 이상일 때, 한 회차 삭제(보류 포함)가 이 비율을 넘으면 차단
_RATIO_MIN_MAPPED = 5
_MAX_DELETE_RATIO = 0.5

_WRITE_METHODS = {"create_event", "update_event", "delete_event"}
# 읽기 전용으로 확인된 메서드·속성만 통과시킨다
_READ_ATTRS = {
    "list_events",
    "list_events_initial",
    "list_events_delta",
    "get_event",
    "check_event_status",
    "event_exists",
    "ensure_gsync_categories",  # COM 방식: 로그만 남김(쓰기 없음)
    "list_calendars",
    "supports_delta",
}


@dataclass
class Limits:
    max_creates: int
    max_updates: int
    max_deletes: int  # 실제 삭제 + 새 삭제 보류 표시를 합친 한도

    def as_text(self) -> str:
        return (
            f"추가 {self.max_creates} / 수정 {self.max_updates} / "
            f"삭제(보류 표시 포함) {self.max_deletes}"
        )


@dataclass
class PlannedOp:
    side: str      # "google" | "outlook" (쓰기가 일어나는 쪽)
    op: str        # "create" | "update" | "delete"
    title: str
    start: str
    target_id: str = ""


class WriteGuard:
    def __init__(
        self,
        client,
        side: str,
        *,
        dry_run: bool,
        limits: Limits | None = None,
        counter: dict | None = None,
    ):
        self._client = client
        self._side = side
        self._dry_run = dry_run
        self._limits = limits
        # 두 클라이언트가 한도를 함께 쓰도록 카운터를 공유한다
        self._counter = counter if counter is not None else {"create": 0, "update": 0, "delete": 0}
        self.ops: list[PlannedOp] = []
        self._fake_seq = 0

    def __getattr__(self, name):
        if name in _WRITE_METHODS:
            return getattr(self, "_w_" + name)
        if name in _READ_ATTRS:
            return getattr(self._client, name)
        raise AttributeError(f"WriteGuard: 허용되지 않은 속성 {name!r}")

    # ── 한도 ──
    def _count(self, op: str) -> None:
        self._counter[op] += 1
        if self._limits is None:
            return
        limit = {
            "create": self._limits.max_creates,
            "update": self._limits.max_updates,
            "delete": self._limits.max_deletes,
        }[op]
        if self._counter[op] > limit:
            raise MassChangeAbort(
                f"실행 중 대량 변경 한도 초과: {op} {self._counter[op]}건 > {limit}건 — 중단"
            )

    # ── 쓰기 가로채기 ──
    def _w_create_event(self, body: dict) -> dict:
        self._count("create")
        title, start = _describe(body)
        self.ops.append(PlannedOp(self._side, "create", title, start))
        if not self._dry_run:
            return self._client.create_event(body)
        self._fake_seq += 1
        return {
            "id": f"dryrun-{self._side}-{self._fake_seq}",
            "updated": "",
            "lastModifiedDateTime": "",
        }

    def _w_update_event(self, event_id: str, body: dict) -> dict:
        self._count("update")
        title, start = _describe(body)
        self.ops.append(PlannedOp(self._side, "update", title, start, event_id))
        if not self._dry_run:
            return self._client.update_event(event_id, body)
        return {"id": event_id, "updated": "", "lastModifiedDateTime": ""}

    def _w_delete_event(self, event_id: str) -> None:
        self._count("delete")
        self.ops.append(PlannedOp(self._side, "delete", "", "", event_id))
        if not self._dry_run:
            self._client.delete_event(event_id)


def _describe(body: dict) -> tuple[str, str]:
    title = body.get("summary") or body.get("subject") or ""
    start = body.get("start", {}) or {}
    return title, start.get("dateTime") or start.get("date") or ""


@dataclass
class Plan:
    ops: list[PlannedOp] = field(default_factory=list)
    new_delete_marks: list[str] = field(default_factory=list)  # 이번 회차에 새로 삭제 보류 표시될 google_id
    errors: int = 0
    total_mapped: int = 0  # 모의 실행 전 매핑 건수 (비율 검사용)

    def count(self, op: str) -> int:
        return sum(1 for o in self.ops if o.op == op)

    def exceeded(self, limits: Limits) -> list[str]:
        reasons = []
        if self.count("create") > limits.max_creates:
            reasons.append(f"추가 {self.count('create')}건 > 한도 {limits.max_creates}")
        if self.count("update") > limits.max_updates:
            reasons.append(f"수정 {self.count('update')}건 > 한도 {limits.max_updates}")
        deletes = self.count("delete") + len(self.new_delete_marks)
        if deletes > limits.max_deletes:
            reasons.append(
                f"삭제 {self.count('delete')}건 + 새 삭제 보류 {len(self.new_delete_marks)}건 "
                f"> 한도 {limits.max_deletes}"
            )
        # 비율 검사: 매핑이 적어 건수 한도에 안 걸려도, 절반 넘게 한꺼번에 사라지면
        # 계정·저장소가 바뀐 사고일 가능성이 크다 (지문이 같아도 막는다)
        if (
            self.total_mapped >= _RATIO_MIN_MAPPED
            and deletes > self.total_mapped * _MAX_DELETE_RATIO
        ):
            reasons.append(
                f"삭제·삭제 보류 {deletes}건이 매핑 {self.total_mapped}건의 "
                f"{_MAX_DELETE_RATIO:.0%} 초과"
            )
        return reasons

    def summary(self) -> str:
        return (
            f"추가 {self.count('create')}건 / 수정 {self.count('update')}건 / "
            f"삭제 {self.count('delete')}건 / 새 삭제 보류 {len(self.new_delete_marks)}건 / "
            f"오류 {self.errors}건"
        )


def plan_sync(google, ms, event_map: EventMap, last_sync: LastSync) -> Plan:
    """상태 사본으로 모의 실행. 실제 캘린더·상태 파일은 바꾸지 않는다."""
    counter = {"create": 0, "update": 0, "delete": 0}
    g = WriteGuard(google, "google", dry_run=True, counter=counter)
    m = WriteGuard(ms, "outlook", dry_run=True, counter=counter)
    em = EventMap(data=event_map.snapshot(), path=event_map._path, readonly=True)
    ls = LastSync(
        last_sync_at=last_sync.last_sync_at,
        google_updated_min=last_sync.google_updated_min,
        ms_delta_link=last_sync.ms_delta_link,
        readonly=True,
    )
    before = event_map.pending_ids()
    before_map = event_map.snapshot()
    engine = SyncEngine(g, m, em, ls)
    engine.run()
    after = em.pending_ids()
    return Plan(
        ops=g.ops + m.ops,
        new_delete_marks=sorted(after - before),
        errors=engine.stats.errors,
        total_mapped=len(before_map),
    )


def run_guarded_sync(
    google,
    ms,
    event_map: EventMap,
    last_sync: LastSync,
    limits: Limits | None,
):
    """limits가 None이면 대량 변경 한도 없이 실행(--allow-mass-change)."""
    if limits is not None:
        plan = plan_sync(google, ms, event_map, last_sync)
        reasons = plan.exceeded(limits)
        logger.info("사전 판정: %s (한도 %s)", plan.summary(), limits.as_text())
        if reasons:
            raise MassChangeAbort(
                "대량 변경 차단 — 실제 변경 없이 중단: " + "; ".join(reasons)
                + " → --dry-run으로 내용을 확인하고, 맞으면 --allow-mass-change로 1회 실행"
            )
    counter = {"create": 0, "update": 0, "delete": 0}
    g = WriteGuard(google, "google", dry_run=False, limits=limits, counter=counter)
    m = WriteGuard(ms, "outlook", dry_run=False, limits=limits, counter=counter)
    engine = SyncEngine(g, m, event_map, last_sync)
    return engine.run()
