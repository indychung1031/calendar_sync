"""
양방향 동기화 핵심 엔진.

최초 동기화: 제목 + UTC 시작 시각으로 짝짓기 후 나머지 복사.
증분 동기화: 변경 이벤트만 처리. 무한 루프는 서버 반환 수정 시각 비교로 방지.
충돌: 양쪽 모두 변경 시 더 최신 수정 시각 쪽이 승리.
"""

import logging
from datetime import datetime, timezone

from calendar_api.event_mapper import (
    google_event_to_outlook,
    is_google_deleted,
    is_outlook_deleted,
    match_key_for_google,
    match_key_for_outlook,
    outlook_event_to_google,
)
from sync.state import EventMap, LastSync, SyncStats
from sync.timestamps import modified_equal, modified_gte

logger = logging.getLogger(__name__)


class MassChangeAbort(Exception):
    """대량 변경 한도 초과 — 개별 작업 오류처럼 삼키지 않고 회차 전체를 중단한다."""


class StateSaveError(Exception):
    """매핑 저장 실패 — 저장 없이 쓰기를 계속하면 중복이 생기므로 회차 전체를 중단한다."""


_ABORT_ERRORS = (MassChangeAbort, StateSaveError)


class SyncEngine:
    def __init__(
        self,
        google_client,
        ms_client,
        event_map: EventMap,
        last_sync: LastSync,
    ):
        self._google = google_client
        self._ms = ms_client
        self._map = event_map
        self._last_sync = last_sync
        self.stats = SyncStats()

    # ── 진입점 ────────────────────────────────────────────────────────────

    def run(self) -> SyncStats:
        # 색상 동기화에 필요한 GSync 카테고리를 Outlook에 사전 준비
        self._ms.ensure_gsync_categories()

        if self._last_sync.is_initial():
            self._initial_sync()
        else:
            self._incremental_sync()
        return self.stats

    def rebuild_map(self) -> None:
        """
        event_map 재구성 (--rebuild-map 플래그).

        기존 매핑을 지우고 제목+시각 기반으로 재짝짓기만 실행한다.
        새 이벤트 생성은 하지 않는다.
        """
        logger.info("event_map 재구성 시작")
        self._map.clear()

        google_events = [
            e for e in self._google.list_events() if not is_google_deleted(e)
        ]
        ms_events, _ = self._ms.list_events_initial()
        ms_events = [e for e in ms_events if not is_outlook_deleted(e)]

        matched_g, matched_ms = self._pair_events(google_events, ms_events)
        self._map.save()

        unmatched_g = len(google_events) - matched_g
        unmatched_ms = len(ms_events) - matched_ms
        logger.info(
            "재구성 완료: 매핑 %d건, 미매칭 Google %d건 / MS %d건",
            len(self._map),
            unmatched_g,
            unmatched_ms,
        )
        if unmatched_g or unmatched_ms:
            logger.warning(
                "미매칭 이벤트는 다음 동기화 시 신규로 처리됩니다. "
                "캘린더에서 중복이 발생하면 수동 정리 후 다시 --rebuild-map 실행."
            )

    # ── 최초 동기화 ───────────────────────────────────────────────────────

    def _initial_sync(self) -> None:
        logger.info("최초 동기화 시작")
        now_utc = datetime.now(timezone.utc).isoformat()

        google_events = self._google.list_events()
        ms_events, delta_link = self._ms.list_events_initial()

        active_google = [e for e in google_events if not is_google_deleted(e)]
        active_ms = [e for e in ms_events if not is_outlook_deleted(e)]

        matched_g_ids, matched_ms_ids = self._pair_and_register(active_google, active_ms)

        # 짝 없는 Google 이벤트 → Outlook 생성
        for event in active_google:
            if event["id"] not in matched_g_ids:
                self._create_in_outlook(event)

        # 짝 없는 MS 이벤트 → Google 생성
        for event in active_ms:
            if event["id"] not in matched_ms_ids:
                self._create_in_google(event)

        self._save_state(now_utc, now_utc, delta_link)
        logger.info("최초 동기화 완료: %s", self.stats.summary())

    def _pair_and_register(
        self,
        google_events: list[dict],
        ms_events: list[dict],
    ) -> tuple[set[str], set[str]]:
        """
        제목 + UTC 시작 시각으로 짝짓기 후 event_map에 등록.
        반환: (매칭된 google_id 집합, 매칭된 outlook_id 집합)
        """
        matched_g: set[str] = set()
        matched_ms: set[str] = set()

        # MS 이벤트 인덱스: match_key → [event, ...]
        ms_index: dict[str, list[dict]] = {}
        for event in ms_events:
            key = match_key_for_outlook(event)
            if key:
                ms_index.setdefault(key, []).append(event)

        for g_event in google_events:
            key = match_key_for_google(g_event)
            if not key or key not in ms_index:
                continue

            candidates = ms_index[key]
            if len(candidates) > 1:
                logger.warning(
                    "중복 매칭 발견 (키=%s) — 수동 확인 필요, 자동 매핑 건너뜀", key
                )
                continue

            ms_event = candidates[0]
            self._map.set(
                g_event["id"],
                ms_event["id"],
                g_event.get("updated", ""),
                ms_event.get("lastModifiedDateTime", ""),
            )
            matched_g.add(g_event["id"])
            matched_ms.add(ms_event["id"])

        return matched_g, matched_ms

    def _pair_events(
        self, google_events: list[dict], ms_events: list[dict]
    ) -> tuple[int, int]:
        """짝짓기 후 매칭 건수 반환 (rebuild_map 전용)."""
        matched_g, matched_ms = self._pair_and_register(google_events, ms_events)
        return len(matched_g), len(matched_ms)

    # ── 증분 동기화 ───────────────────────────────────────────────────────

    def _incremental_sync(self) -> None:
        logger.info("증분 동기화 시작 (마지막 동기화: %s)", self._last_sync.last_sync_at)
        now_utc = datetime.now(timezone.utc).isoformat()

        # 이번 sync 시작 전부터 보류 중이던 항목만 2차 삭제 대상
        outlook_pending_before = {
            g_id for g_id, _ in self._map.items() if self._map.is_outlook_missing_pending(g_id)
        }
        google_pending_before = {
            g_id for g_id, _ in self._map.items() if self._map.is_google_delete_pending(g_id)
        }

        google_changes = self._google.list_events(
            updated_min=self._last_sync.google_updated_min
        )
        ms_changes, new_delta_link = self._ms.list_events_delta(
            self._last_sync.ms_delta_link
        )

        # COM 방식(전체 스캔)은 삭제 이벤트가 목록에서 사라지므로 별도 감지 필요
        # MS Graph 방식(delta)은 @removed 필드로 감지하므로 불필요
        if not getattr(self._ms, "supports_delta", True):
            self._detect_and_apply_outlook_deletions(
                ms_changes, outlook_pending_before
            )

        # MS 변경을 outlook_id로 인덱싱 (충돌 해결에 사용)
        ms_change_by_id: dict[str, dict] = {e["id"]: e for e in ms_changes}
        google_by_id: dict[str, dict] = {e["id"]: e for e in google_changes}

        # 매핑 일정 불일치·윈도우 밖 이동을 apply보다 먼저 처리 (되돌림 방지)
        reconciled_g, reconciled_ms = self._reconcile_mapped_events(
            google_by_id, ms_change_by_id, google_pending_before
        )
        google_remaining = [
            e for e in google_changes if e["id"] not in reconciled_g
        ]
        for ms_id in reconciled_ms:
            ms_change_by_id.pop(ms_id, None)

        # Google 변경 처리 (충돌 시 ms_change_by_id에서 제거)
        self._apply_google_changes(
            google_remaining, ms_change_by_id, google_pending_before
        )

        # 남은 MS 변경 처리 (Google에서 이미 처리된 항목 제외)
        self._apply_ms_changes(
            list(ms_change_by_id.values()), outlook_pending_before
        )

        # 1차 보류된 Google 삭제 2차 확인 (변경 feed에 없어도 처리)
        self._process_pending_google_deletions(google_pending_before)

        self._save_state(now_utc, now_utc, new_delta_link or self._last_sync.ms_delta_link)
        logger.info("증분 동기화 완료: %s", self.stats.summary())

    def _detect_and_apply_outlook_deletions(
        self,
        current_outlook: list[dict],
        pending_before: set[str] | None = None,
    ) -> None:
        """event_map에 있지만 Outlook 스캔 목록에 없는 이벤트 처리.

        COM 오류(unknown) 시 삭제하지 않음.
        missing 확인 시 2회 연속(2 sync 주기) 후에만 Google 삭제.
        """
        pending_before = pending_before or set()
        current_ids = {e["id"] for e in current_outlook}
        check_status = getattr(self._ms, "check_event_status", None)

        for g_id, entry in list(self._map.items()):
            ms_id = entry["outlook_id"]

            if ms_id in current_ids:
                self._map.clear_outlook_missing(g_id)
                continue

            if check_status:
                status = check_status(ms_id)
            else:
                status = "exists" if self._ms.event_exists(ms_id) else "missing"

            if status == "exists":
                self._map.clear_outlook_missing(g_id)
                logger.debug(
                    "Outlook 일정 스캔 목록에 없지만 존재함 (id=%s) → Google 삭제 안 함",
                    ms_id,
                )
                continue

            if status == "unknown":
                logger.warning(
                    "Outlook 존재 확인 불가 (google_id=%s, outlook_id=%s) → 삭제 보류",
                    g_id,
                    ms_id,
                )
                continue

            # status == "missing" — 2회 연속 확인 후 삭제
            if not self._map.is_outlook_missing_pending(g_id):
                self._map.mark_outlook_missing(g_id)
                logger.info(
                    "Outlook 삭제 1차 감지 (google_id=%s) — 다음 동기화까지 보류",
                    g_id,
                )
                continue

            if g_id not in pending_before:
                continue

            logger.info(
                "Outlook 삭제 2차 확인 (google_id=%s) → Google에서 삭제",
                g_id,
            )
            self._delete_from_google(g_id, ms_id)

    def _apply_google_changes(
        self,
        changes: list[dict],
        ms_change_by_id: dict[str, dict],
        google_pending_before: set[str] | None = None,
    ) -> None:
        google_pending_before = google_pending_before or set()
        for event in changes:
            g_id = event["id"]
            entry = self._map.get(g_id)

            if is_google_deleted(event):
                if entry:
                    if self._should_delete_outlook(g_id, event, google_pending_before):
                        self._delete_from_outlook(g_id, entry["outlook_id"])
                    ms_change_by_id.pop(entry["outlook_id"], None)
                continue

            current_g_modified = event.get("updated", "")

            if entry is None:
                self._create_in_outlook(event)
                continue

            self._map.clear_google_delete_pending(g_id)

            # Outlook 삭제 보류 중인 이벤트에 변경을 전파하면 COM 오류 발생
            if self._map.is_outlook_missing_pending(g_id):
                continue

            if modified_equal(current_g_modified, entry["google_modified"]):
                # 우리가 동기화한 결과물 → 무한 루프 방지를 위해 건너뜀
                continue

            # 충돌 검사: 같은 이벤트가 MS 쪽도 변경됐는지 확인
            ms_counterpart = ms_change_by_id.get(entry["outlook_id"])
            if ms_counterpart and not is_outlook_deleted(ms_counterpart):
                ms_modified = ms_counterpart.get("lastModifiedDateTime", "")
                if modified_gte(current_g_modified, ms_modified):
                    # Google이 더 최신 → Outlook 업데이트, MS 변경은 처리 완료로 표시
                    self._update_in_outlook(event, entry)
                    ms_change_by_id.pop(entry["outlook_id"])
                # else: MS가 더 최신 → ms_change_by_id에 남겨 _apply_ms_changes에서 처리
            else:
                self._update_in_outlook(event, entry)

    def _apply_ms_changes(
        self,
        changes: list[dict],
        outlook_pending_before: set[str] | None = None,
    ) -> None:
        outlook_pending_before = outlook_pending_before or set()
        for event in changes:
            ms_id = event["id"]
            g_id = self._map.find_by_outlook_id(ms_id)
            entry = self._map.get(g_id) if g_id else None

            if is_outlook_deleted(event):
                if g_id and self._should_delete_google(
                    g_id, ms_id, outlook_pending_before
                ):
                    self._delete_from_google(g_id, ms_id)
                continue

            current_ms_modified = event.get("lastModifiedDateTime", "")

            if g_id is None or entry is None:
                self._create_in_google(event)
                continue

            self._map.clear_outlook_missing(g_id)

            # Google 삭제 보류 중인 이벤트를 update하면 취소된 Google 이벤트가 복원될 수 있음
            if self._map.is_google_delete_pending(g_id):
                continue

            if modified_equal(current_ms_modified, entry["outlook_modified"]):
                continue

            self._update_in_google(event, g_id, entry)

    def _reconcile_mapped_events(
        self,
        google_by_id: dict[str, dict],
        ms_by_id: dict[str, dict],
        google_pending_before: set[str],
    ) -> tuple[set[str], set[str]]:
        """매핑된 일정의 윈도우 밖 이동·불일치를 ID 조회로 선처리.

        반환: (처리된 google_id 집합, 처리된 outlook_id 집합)
        — 이후 apply 단계에서 중복 반영되지 않도록 change set에서 제외한다.
        """
        reconciled_g: set[str] = set()
        reconciled_ms: set[str] = set()
        get_google = getattr(self._google, "get_event", None)
        get_ms = getattr(self._ms, "get_event", None)
        if not get_google or not get_ms:
            return reconciled_g, reconciled_ms

        for g_id, entry in list(self._map.items()):
            ms_id = entry["outlook_id"]
            g_in_feed = g_id in google_by_id
            ms_in_scan = ms_id in ms_by_id

            # 양쪽 스캔에 모두 있으면 apply에서 last-modified로 처리
            if g_in_feed and ms_in_scan:
                continue

            try:
                handled = self._reconcile_one_mapped(
                    g_id,
                    entry,
                    google_by_id.get(g_id),
                    ms_by_id.get(ms_id),
                    google_pending_before,
                )
                if handled:
                    reconciled_g.add(g_id)
                    reconciled_ms.add(ms_id)
            except _ABORT_ERRORS:
                raise
            except Exception as e:
                logger.error(
                    "매핑 일정 보정 실패 (google_id=%s): %s", g_id, e
                )
                self.stats.errors += 1

        return reconciled_g, reconciled_ms

    def _reconcile_one_mapped(
        self,
        g_id: str,
        entry: dict,
        g_from_feed: dict | None,
        ms_from_scan: dict | None,
        google_pending_before: set[str],
    ) -> bool:
        """단일 매핑 보정. 전파·삭제 보류를 처리했으면 True."""
        # 삭제 보류 중이면 apply에 맡기고 건드리지 않음
        if self._map.is_outlook_missing_pending(g_id):
            return False
        if self._map.is_google_delete_pending(g_id):
            return False

        if g_from_feed is not None and is_google_deleted(g_from_feed):
            return False  # 삭제 흐름(_apply_google_changes)에 위임
        if ms_from_scan is not None and is_outlook_deleted(ms_from_scan):
            return False

        g_event = g_from_feed
        if g_event is None:
            g_event = self._google.get_event(g_id)

        if g_event is None or is_google_deleted(g_event):
            # 윈도우 밖 Google 삭제 — 2회 확인 삭제 흐름에 연결
            synthetic = g_event or {"id": g_id, "status": "cancelled"}
            if self._should_delete_outlook(g_id, synthetic, google_pending_before):
                self._delete_from_outlook(g_id, entry["outlook_id"])
                return True
            # 1차 보류만 했더라도 apply가 다른 방향으로 덮지 않게 처리 완료로 표시
            return True

        ms_event = ms_from_scan
        if ms_event is None:
            ms_event = self._ms.get_event(entry["outlook_id"])

        if ms_event is None:
            # Outlook이 진짜 없으면 삭제 감지가 담당. 여기서는 Google로 덮지 않음
            return False

        g_mod = g_event.get("updated", "")
        ms_mod = ms_event.get("lastModifiedDateTime", "")
        g_changed = not modified_equal(g_mod, entry["google_modified"])
        ms_changed = not modified_equal(ms_mod, entry["outlook_modified"])

        if not g_changed and not ms_changed:
            return False

        if g_changed and ms_changed:
            if modified_gte(g_mod, ms_mod):
                logger.info(
                    "매핑 일정 Google 변경 → Outlook 반영 (google_id=%s)", g_id
                )
                self._update_in_outlook(g_event, entry)
            else:
                logger.info(
                    "매핑 일정 Outlook 변경 → Google 반영 (google_id=%s)", g_id
                )
                self._update_in_google(ms_event, g_id, entry)
            return True

        if g_changed:
            logger.info(
                "매핑 일정 Google 변경 → Outlook 반영 (google_id=%s)", g_id
            )
            self._update_in_outlook(g_event, entry)
            return True

        logger.info(
            "매핑 일정 Outlook 변경 → Google 반영 (google_id=%s)", g_id
        )
        self._update_in_google(ms_event, g_id, entry)
        return True

    # ── 삭제 안전장치 ─────────────────────────────────────────────────────

    def _should_delete_google(
        self, g_id: str, outlook_id: str, pending_before: set[str]
    ) -> bool:
        """Outlook 삭제 전 Google API로 재확인 + 2회 연속 pending."""
        check_status = getattr(self._ms, "check_event_status", None)
        if check_status:
            status = check_status(outlook_id)
            if status == "exists":
                self._map.clear_outlook_missing(g_id)
                return False
            if status == "unknown":
                logger.warning(
                    "Outlook 삭제 신호였으나 존재 확인 불가 (outlook_id=%s) → Google 삭제 보류",
                    outlook_id,
                )
                return False
        if not self._map.is_outlook_missing_pending(g_id):
            self._map.mark_outlook_missing(g_id)
            logger.info(
                "Outlook 삭제 1차 감지 (google_id=%s) — 다음 동기화까지 보류", g_id
            )
            return False
        if g_id not in pending_before:
            return False
        return True

    def _should_delete_outlook(
        self, g_id: str, event: dict, pending_before: set[str]
    ) -> bool:
        """Google 삭제(cancelled) 전 API 재확인 + 2회 연속 pending."""
        check_status = getattr(self._google, "check_event_status", None)
        if check_status:
            status = check_status(g_id)
            if status == "active":
                self._map.clear_google_delete_pending(g_id)
                logger.info(
                    "Google cancelled 신호였으나 일정 활성 (google_id=%s) → Outlook 삭제 안 함",
                    g_id,
                )
                return False
            if status == "unknown":
                logger.warning(
                    "Google 삭제 확인 불가 (google_id=%s) → Outlook 삭제 보류", g_id
                )
                return False
        elif not is_google_deleted(event):
            return False

        if not self._map.is_google_delete_pending(g_id):
            self._map.mark_google_delete_pending(g_id)
            logger.info(
                "Google 삭제 1차 감지 (google_id=%s) — 다음 동기화까지 보류", g_id
            )
            return False
        if g_id not in pending_before:
            return False
        logger.info("Google 삭제 2차 확인 (google_id=%s) → Outlook에서 삭제", g_id)
        return True

    def _process_pending_google_deletions(self, pending_before: set[str]) -> None:
        """1차 보류된 Google 삭제를 API 재확인 후 2차 처리."""
        check_status = getattr(self._google, "check_event_status", None)
        if not check_status:
            return

        for g_id, entry in list(self._map.items()):
            if not self._map.is_google_delete_pending(g_id):
                continue
            if g_id not in pending_before:
                continue
            status = check_status(g_id)
            if status == "active":
                self._map.clear_google_delete_pending(g_id)
                logger.info(
                    "Google 삭제 보류 해제 — 일정 활성 (google_id=%s)", g_id
                )
            elif status == "unknown":
                logger.warning(
                    "Google 삭제 2차 확인 불가 (google_id=%s) → 보류 유지", g_id
                )
            elif status in ("cancelled", "missing"):
                logger.info(
                    "Google 삭제 2차 확인 (google_id=%s) → Outlook에서 삭제", g_id
                )
                self._delete_from_outlook(g_id, entry["outlook_id"])

    # ── 개별 작업 ─────────────────────────────────────────────────────────

    def _create_in_outlook(self, g_event: dict) -> None:
        try:
            body = google_event_to_outlook(g_event)
            created = self._ms.create_event(body)
            # 서버가 반환한 수정 시각을 저장해야 루프 방지가 정상 동작한다
            self._map.set(
                g_event["id"],
                created["id"],
                g_event.get("updated", ""),
                created.get("lastModifiedDateTime", ""),
            )
            self.stats.added += 1
            logger.debug("Outlook 생성: %s", g_event.get("summary", ""))
        except _ABORT_ERRORS:
            raise
        except Exception as e:
            logger.error("Outlook 생성 실패 (google_id=%s): %s", g_event.get("id"), e)
            self.stats.errors += 1
        else:
            # 작업 하나가 끝날 때마다 매핑 저장 (중간 예외로 매핑을 잃으면 다음 회차에 중복 생성)
            self._persist()

    def _create_in_google(self, ms_event: dict) -> None:
        try:
            body = outlook_event_to_google(ms_event)
            created = self._google.create_event(body)
            self._map.set(
                created["id"],
                ms_event["id"],
                created.get("updated", ""),
                ms_event.get("lastModifiedDateTime", ""),
            )
            self.stats.added += 1
            logger.debug("Google 생성: %s", ms_event.get("subject", ""))
        except _ABORT_ERRORS:
            raise
        except Exception as e:
            logger.error("Google 생성 실패 (outlook_id=%s): %s", ms_event.get("id"), e)
            self.stats.errors += 1
        else:
            # 작업 하나가 끝날 때마다 매핑 저장 (중간 예외로 매핑을 잃으면 다음 회차에 중복 생성)
            self._persist()

    def _update_in_outlook(self, g_event: dict, entry: dict) -> None:
        try:
            body = google_event_to_outlook(g_event)
            updated = self._ms.update_event(entry["outlook_id"], body)
            self._map.set(
                g_event["id"],
                entry["outlook_id"],
                g_event.get("updated", ""),
                updated.get("lastModifiedDateTime", ""),
            )
            self.stats.updated += 1
            logger.debug("Outlook 수정: %s", g_event.get("summary", ""))
        except _ABORT_ERRORS:
            raise
        except Exception as e:
            logger.error(
                "Outlook 수정 실패 (google_id=%s): %s", g_event.get("id"), e
            )
            self.stats.errors += 1
        else:
            # 작업 하나가 끝날 때마다 매핑 저장 (중간 예외로 매핑을 잃으면 다음 회차에 중복 생성)
            self._persist()

    def _update_in_google(self, ms_event: dict, g_id: str, entry: dict) -> None:
        try:
            body = outlook_event_to_google(ms_event)
            updated = self._google.update_event(g_id, body)
            self._map.set(
                g_id,
                ms_event["id"],
                updated.get("updated", ""),
                ms_event.get("lastModifiedDateTime", ""),
            )
            self.stats.updated += 1
            logger.debug("Google 수정: %s", ms_event.get("subject", ""))
        except _ABORT_ERRORS:
            raise
        except Exception as e:
            logger.error(
                "Google 수정 실패 (outlook_id=%s): %s", ms_event.get("id"), e
            )
            self.stats.errors += 1
        else:
            # 작업 하나가 끝날 때마다 매핑 저장 (중간 예외로 매핑을 잃으면 다음 회차에 중복 생성)
            self._persist()

    def _delete_from_outlook(self, g_id: str, outlook_id: str) -> None:
        try:
            self._ms.delete_event(outlook_id)
            self._map.remove(g_id)  # 즉시 제거 (다음 sync에서 404 루프 방지)
            self.stats.deleted += 1
            logger.debug("Outlook 삭제: outlook_id=%s", outlook_id)
        except _ABORT_ERRORS:
            raise
        except Exception as e:
            logger.error("Outlook 삭제 실패 (outlook_id=%s): %s", outlook_id, e)
            self.stats.errors += 1
        else:
            # 작업 하나가 끝날 때마다 매핑 저장 (중간 예외로 매핑을 잃으면 다음 회차에 중복 생성)
            self._persist()

    def _delete_from_google(self, g_id: str, outlook_id: str) -> None:
        try:
            self._google.delete_event(g_id)
            self._map.remove(g_id)
            self.stats.deleted += 1
            logger.debug("Google 삭제: google_id=%s", g_id)
        except _ABORT_ERRORS:
            raise
        except Exception as e:
            logger.error("Google 삭제 실패 (google_id=%s): %s", g_id, e)
            self.stats.errors += 1
        else:
            # 작업 하나가 끝날 때마다 매핑 저장 (중간 예외로 매핑을 잃으면 다음 회차에 중복 생성)
            self._persist()

    # ── 상태 저장 ─────────────────────────────────────────────────────────

    def _persist(self) -> None:
        """매핑만 저장. 저장 실패는 삼키지 않는다(상태를 잃은 채 계속 쓰면 중복이 생김)."""
        try:
            self._map.save()
        except Exception as e:
            raise StateSaveError(f"매핑 저장 실패: {e}") from e


    def _save_state(
        self, last_sync_at: str, google_updated_min: str, ms_delta_link: str
    ) -> None:
        self._map.save()
        self._last_sync.last_sync_at = last_sync_at
        self._last_sync.google_updated_min = google_updated_min
        self._last_sync.ms_delta_link = ms_delta_link
        self._last_sync.save()
