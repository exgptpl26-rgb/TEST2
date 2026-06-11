from __future__ import annotations

import csv
import hashlib
import json
import os
import re
import time
import unicodedata
from datetime import datetime
from typing import Any


class BehaviorCollector:
    """
    Lightweight session telemetry for the STC VB Den task.

    The collector keeps a durable JSON summary plus a CSV event log so we can
    understand portal latency, selector stability, and download behavior across
    runs without touching the core scraping logic.
    """

    state_filename = "behavior_telemetry.json"
    event_filename = "behavior_events.csv"

    def __init__(
        self,
        work_dir: str,
        portal_key: str = "",
        portal_name: str = "",
        portal_url: str = "",
    ) -> None:
        self.work_dir = os.path.abspath(work_dir)
        self.state_path = os.path.join(self.work_dir, self.state_filename)
        self.event_path = os.path.join(self.work_dir, self.event_filename)
        self.portal_key = self._normalize_key(portal_key or portal_name or portal_url or "default")
        self.portal_name = portal_name or portal_key or "default"
        self.portal_url = portal_url or ""
        self.session_id = datetime.now().strftime("%y%m%d-%H%M%S")
        self.session_started_at = time.time()
        self.session_ended_at: float | None = None
        self.state = self._load_state()
        self.portal = self._ensure_portal_bucket()
        self._rebuild_download_analytics_from_events()
        self._save_state()
        self.record_stage(
            "session_start",
            outcome="info",
            detail=f"portal={self.portal_name}; url={self.portal_url}",
        )

    @staticmethod
    def _clean_text(value: Any) -> str:
        if value is None:
            return ""
        text = str(value).replace("\xa0", " ").strip()
        if text.lower() in {"nan", "none", "null"}:
            return ""
        return re.sub(r"\s+", " ", text).strip()

    @classmethod
    def _normalize_key(cls, value: Any) -> str:
        text = cls._clean_text(value)
        if not text:
            return "default"
        text = unicodedata.normalize("NFKD", text)
        text = "".join(ch for ch in text if not unicodedata.combining(ch))
        text = text.lower()
        text = re.sub(r"[^a-z0-9]+", "", text)
        return text or "default"

    @staticmethod
    def _outcome_bucket(outcome: str) -> str:
        text = (outcome or "").strip().lower()
        if text in {"success", "ok", "done", "found", "restored", "reused", "pass"}:
            return "success"
        if text in {"fail", "failed", "failure", "error", "timeout", "warning", "blocked", "missing"}:
            return "failure"
        return "neutral"

    def _load_state(self) -> dict[str, Any]:
        if not os.path.exists(self.state_path):
            return {"version": 1, "updated_at": "", "portals": {}}
        try:
            with open(self.state_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                return {"version": 1, "updated_at": "", "portals": {}}
            data.setdefault("version", 1)
            data.setdefault("updated_at", "")
            data.setdefault("portals", {})
            return data
        except Exception:
            return {"version": 1, "updated_at": "", "portals": {}}

    def _save_state(self) -> None:
        try:
            os.makedirs(self.work_dir, exist_ok=True)
            self.state["updated_at"] = datetime.now().isoformat(timespec="seconds")
            with open(self.state_path, "w", encoding="utf-8") as f:
                json.dump(self.state, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _ensure_portal_bucket(self) -> dict[str, Any]:
        portals = self.state.setdefault("portals", {})
        portal = portals.setdefault(
            self.portal_key,
            {
                "portal_name": self.portal_name,
                "portal_url": self.portal_url,
                "sessions": [],
                "stages": {},
                "structures": {},
                "counters": {
                    "consecutive_failures": 0,
                    "consecutive_row_lookup_failures": 0,
                    "consecutive_download_failures": 0,
                    "login_failures": 0,
                    "browser_close_events": 0,
                },
                "download_analytics": {},
                "decision_intelligence": {"latest": {}, "history": []},
                "recent_events": [],
                "latest_summary": "",
                "time_buckets": {"hours": {}, "slots": {}},
            },
        )
        portal["portal_name"] = self.portal_name or portal.get("portal_name", "")
        portal["portal_url"] = self.portal_url or portal.get("portal_url", "")
        portal.setdefault("sessions", [])
        portal.setdefault("stages", {})
        portal.setdefault("structures", {})
        portal.setdefault("counters", {})
        portal.setdefault("download_analytics", {})
        portal.setdefault("decision_intelligence", {"latest": {}, "history": []})
        portal.setdefault("recent_events", [])
        portal.setdefault("latest_summary", "")
        portal.setdefault("time_buckets", {"hours": {}, "slots": {}})
        portal["sessions"].append(
            {
                "session_id": self.session_id,
                "started_at": datetime.now().isoformat(timespec="seconds"),
                "status": "running",
            }
        )
        portal["sessions"] = portal["sessions"][-20:]
        return portal

    @staticmethod
    def _slot_label_for_hour(hour: int) -> str:
        if 0 <= hour < 6:
            return "overnight"
        if 6 <= hour < 10:
            return "morning"
        if 10 <= hour < 14:
            return "midday"
        if 14 <= hour < 18:
            return "afternoon"
        if 18 <= hour < 22:
            return "evening"
        return "night"

    def _time_bucket_keys(self, now_dt: datetime | None = None) -> tuple[str, str]:
        dt = now_dt or datetime.now()
        hour_key = f"{dt.hour:02d}"
        slot_key = self._slot_label_for_hour(dt.hour)
        return hour_key, slot_key

    def _ensure_time_bucket(self, category: str, key: str) -> dict[str, Any]:
        time_buckets = self.portal.setdefault("time_buckets", {"hours": {}, "slots": {}})
        category_bucket = time_buckets.setdefault(category, {})
        bucket = category_bucket.setdefault(
            key,
            {
                "count": 0,
                "success": 0,
                "failure": 0,
                "stages": {},
                "last_updated": "",
            },
        )
        bucket.setdefault("count", 0)
        bucket.setdefault("success", 0)
        bucket.setdefault("failure", 0)
        bucket.setdefault("stages", {})
        bucket.setdefault("last_updated", "")
        return bucket

    def _update_time_buckets(
        self,
        stage_key: str,
        outcome_bucket: str,
        duration: float | None,
        now_dt: datetime,
    ) -> None:
        hour_key, slot_key = self._time_bucket_keys(now_dt)
        now_text = now_dt.isoformat(timespec="seconds")
        for category, key in (("hours", hour_key), ("slots", slot_key)):
            bucket = self._ensure_time_bucket(category, key)
            bucket["count"] += 1
            if outcome_bucket == "success":
                bucket["success"] += 1
            elif outcome_bucket == "failure":
                bucket["failure"] += 1
            stage_bucket = bucket.setdefault("stages", {}).setdefault(
                stage_key,
                {
                    "count": 0,
                    "success": 0,
                    "failure": 0,
                    "durations": [],
                    "last_duration": None,
                    "last_updated": "",
                },
            )
            stage_bucket["count"] += 1
            if outcome_bucket == "success":
                stage_bucket["success"] += 1
            elif outcome_bucket == "failure":
                stage_bucket["failure"] += 1
            if duration is not None:
                try:
                    stage_bucket["durations"].append(round(float(duration), 3))
                    stage_bucket["durations"] = stage_bucket["durations"][-40:]
                    stage_bucket["last_duration"] = round(float(duration), 3)
                except Exception:
                    pass
            stage_bucket["last_updated"] = now_text
            bucket["last_updated"] = now_text

    def _ensure_download_analytics(self) -> dict[str, Any]:
        analytics = self.portal.setdefault("download_analytics", {})
        analytics.setdefault("totals", {"attempts": 0, "success": 0, "failure": 0})
        analytics.setdefault("hours", {})
        analytics.setdefault("slots", {})
        analytics.setdefault("sessions", {})
        analytics.setdefault("top_sessions", [])
        analytics.setdefault("hour_rankings", [])
        analytics.setdefault("slot_rankings", [])
        analytics.setdefault("best_session", {})
        analytics.setdefault("best_hour", {})
        analytics.setdefault("best_slot", {})
        analytics.setdefault("source_event_count", 0)
        analytics.setdefault("last_rebuilt_at", "")
        analytics.setdefault("last_updated", "")
        return analytics

    @staticmethod
    def _ensure_frequency_counter(container: dict[str, Any], key: str) -> dict[str, Any]:
        bucket = container.setdefault(
            key,
            {
                "attempts": 0,
                "success": 0,
                "failure": 0,
            },
        )
        bucket.setdefault("attempts", 0)
        bucket.setdefault("success", 0)
        bucket.setdefault("failure", 0)
        return bucket

    @staticmethod
    def _success_rate(success: int, attempts: int) -> float:
        return (success / attempts) if attempts else 0.0

    def _rank_frequency_map(
        self,
        mapping: dict[str, Any],
        key_name: str,
    ) -> list[dict[str, Any]]:
        ranking: list[dict[str, Any]] = []
        for bucket_key, values in mapping.items():
            attempts = int(values.get("attempts", 0) or 0)
            success = int(values.get("success", 0) or 0)
            failure = int(values.get("failure", 0) or 0)
            ranking.append(
                {
                    key_name: bucket_key,
                    "attempts": attempts,
                    "success": success,
                    "failure": failure,
                    "success_rate": self._success_rate(success, attempts),
                }
            )
        ranking.sort(
            key=lambda item: (
                item.get("success", 0),
                item.get("attempts", 0),
                item.get("success_rate", 0.0),
                str(item.get(key_name, "")),
            ),
            reverse=True,
        )
        return ranking

    def _session_frequency_summary(self, session_id: str, bucket: dict[str, Any]) -> dict[str, Any]:
        attempts = int(bucket.get("attempts", 0) or 0)
        success = int(bucket.get("success", 0) or 0)
        failure = int(bucket.get("failure", 0) or 0)
        hour_rankings = self._rank_frequency_map(bucket.get("hours", {}), "hour_bucket")
        slot_rankings = self._rank_frequency_map(bucket.get("slots", {}), "slot_bucket")
        return {
            "session_id": session_id,
            "attempts": attempts,
            "success": success,
            "failure": failure,
            "success_rate": self._success_rate(success, attempts),
            "first_download_at": bucket.get("first_download_at", ""),
            "last_download_at": bucket.get("last_download_at", ""),
            "best_hour": hour_rankings[0] if hour_rankings else {},
            "best_slot": slot_rankings[0] if slot_rankings else {},
        }

    def _refresh_download_analytics_rankings(self) -> None:
        analytics = self._ensure_download_analytics()
        hour_rankings = self._rank_frequency_map(analytics.get("hours", {}), "hour_bucket")
        slot_rankings = self._rank_frequency_map(analytics.get("slots", {}), "slot_bucket")

        session_rankings: list[dict[str, Any]] = []
        for session_id, bucket in analytics.get("sessions", {}).items():
            session_rankings.append(self._session_frequency_summary(session_id, bucket))
        session_rankings.sort(
            key=lambda item: (
                item.get("success", 0),
                item.get("attempts", 0),
                item.get("success_rate", 0.0),
                item.get("last_download_at", ""),
            ),
            reverse=True,
        )

        analytics["hour_rankings"] = hour_rankings[:12]
        analytics["slot_rankings"] = slot_rankings[:8]
        analytics["top_sessions"] = session_rankings[:10]
        analytics["best_hour"] = hour_rankings[0] if hour_rankings else {}
        analytics["best_slot"] = slot_rankings[0] if slot_rankings else {}
        analytics["best_session"] = session_rankings[0] if session_rankings else {}
        analytics["last_updated"] = datetime.now().isoformat(timespec="seconds")

    @staticmethod
    def _parse_iso_datetime(value: Any) -> datetime | None:
        text = BehaviorCollector._clean_text(value)
        if not text:
            return None
        try:
            return datetime.fromisoformat(text)
        except Exception:
            return None

    @staticmethod
    def _safe_average(values: list[float]) -> float:
        cleaned = [float(value) for value in values if isinstance(value, (int, float))]
        if not cleaned:
            return 0.0
        return sum(cleaned) / len(cleaned)

    def _session_snapshot(self, record: dict[str, Any]) -> dict[str, Any]:
        session_id = self._clean_text(record.get("session_id")) or "unknown"
        downloads = self._ensure_download_analytics().get("sessions", {}).get(session_id, {})
        attempts = int(downloads.get("attempts", 0) or 0)
        success = int(downloads.get("success", 0) or 0)
        failure = int(downloads.get("failure", 0) or 0)
        started_at = self._clean_text(record.get("started_at"))
        ended_at = self._clean_text(record.get("ended_at"))
        started_dt = self._parse_iso_datetime(started_at)
        ended_dt = self._parse_iso_datetime(ended_at)
        if ended_dt and started_dt:
            duration_seconds = max(0.0, (ended_dt - started_dt).total_seconds())
        elif started_dt:
            duration_seconds = max(0.0, time.time() - started_dt.timestamp())
        else:
            duration_seconds = 0.0
        success_rate = (success / attempts) if attempts else 0.0
        return {
            "session_id": session_id,
            "status": self._clean_text(record.get("status")) or "running",
            "started_at": started_at,
            "ended_at": ended_at,
            "duration_seconds": round(duration_seconds, 2),
            "attempts": attempts,
            "success": success,
            "failure": failure,
            "success_rate": round(success_rate, 4),
            "best_hour": dict(downloads.get("best_hour", {})),
            "best_slot": dict(downloads.get("best_slot", {})),
            "detail": self._clean_text(record.get("detail")),
        }

    def _session_history(self) -> list[dict[str, Any]]:
        session_records = self.portal.get("sessions", [])
        if not isinstance(session_records, list):
            return []
        snapshots = [self._session_snapshot(record) for record in session_records if isinstance(record, dict)]
        snapshots.sort(
            key=lambda item: (
                item.get("started_at", ""),
                item.get("ended_at", ""),
                item.get("session_id", ""),
            )
        )
        return snapshots

    @staticmethod
    def _trend_label(delta: float, *, positive_is_better: bool = True, threshold: float = 0.05) -> str:
        if abs(delta) < threshold:
            return "flat"
        if positive_is_better:
            return "up" if delta > 0 else "down"
        return "down" if delta > 0 else "up"

    def decision_snapshot(self, window: int = 5) -> dict[str, Any]:
        analytics = self._ensure_download_analytics()
        history = self._session_history()
        if not history:
            return {
                "history_count": 0,
                "trend": {},
                "recommendation": {
                    "run_style": "probe",
                    "best_hour": {},
                    "best_slot": {},
                    "best_time_label": "",
                    "reason": "no history yet",
                    "confidence": 0.0,
                },
                "recent_sessions": [],
            }

        window = max(1, int(window or 1))
        recent = history[-window:]
        baseline = history[-(window * 2) : -window]

        def _mean_metric(items: list[dict[str, Any]], key: str) -> float:
            values = [float(item.get(key, 0.0) or 0.0) for item in items if float(item.get(key, 0.0) or 0.0) > 0.0]
            return self._safe_average(values)

        recent_success_rate = _mean_metric(recent, "success_rate")
        baseline_success_rate = _mean_metric(baseline, "success_rate")
        recent_duration = _mean_metric(recent, "duration_seconds")
        baseline_duration = _mean_metric(baseline, "duration_seconds")
        recent_attempts = sum(int(item.get("attempts", 0) or 0) for item in recent)
        baseline_attempts = sum(int(item.get("attempts", 0) or 0) for item in baseline)
        recent_success = sum(int(item.get("success", 0) or 0) for item in recent)
        baseline_success = sum(int(item.get("success", 0) or 0) for item in baseline)

        success_delta = recent_success_rate - baseline_success_rate
        duration_delta = baseline_duration - recent_duration
        attempt_delta = recent_attempts - baseline_attempts
        success_direction = self._trend_label(success_delta, positive_is_better=True)
        duration_direction = self._trend_label(duration_delta, positive_is_better=True)

        best_hour = dict(analytics.get("best_hour", {}))
        best_slot = dict(analytics.get("best_slot", {}))
        best_time_label = ""
        if best_hour.get("hour_bucket"):
            best_time_label = f"hour {best_hour.get('hour_bucket')}"
        elif best_slot.get("slot_bucket"):
            best_time_label = f"slot {best_slot.get('slot_bucket')}"

        current_hour, current_slot = self._time_bucket_keys()
        current_hour_stats = self.time_stage_stats("download", category="hours", key=current_hour)
        current_slot_stats = self.time_stage_stats("download", category="slots", key=current_slot)
        current_time_score = max(
            float(current_hour_stats.get("success_rate", 0.0) or 0.0),
            float(current_slot_stats.get("success_rate", 0.0) or 0.0),
        )

        run_style = "resume"
        reason_parts: list[str] = []
        if self.should_restart_browser():
            run_style = "restart-browser"
            reason_parts.append("browser unstable")
        elif self.should_relogin():
            run_style = "relogin-first"
            reason_parts.append("login failures accumulated")
        elif recent_attempts < 12 or (len(history) < 3 and int(analytics.get("source_event_count", 0) or 0) < 20):
            run_style = "probe"
            reason_parts.append("history still thin")
        elif success_delta >= 0.08 and duration_delta >= 0.0 and current_time_score >= 0.75:
            run_style = "steady"
            reason_parts.append("recent trend is healthy")
        elif success_delta <= -0.08 or duration_delta <= -0.10:
            run_style = "cooldown"
            reason_parts.append("recent trend is softening")
        else:
            run_style = "resume"
            reason_parts.append("continuing the current cadence")

        confidence = min(
            0.98,
            max(
                0.1,
                min(0.95, len(history) / 10.0)
                + min(0.35, recent_attempts / 80.0)
                + min(0.2, max(recent_success, baseline_success) / 100.0),
            ),
        )

        return {
            "history_count": len(history),
            "window": window,
            "trend": {
                "download_success_rate": {
                    "recent": round(recent_success_rate, 4),
                    "baseline": round(baseline_success_rate, 4),
                    "delta": round(success_delta, 4),
                    "direction": success_direction,
                },
                "download_duration_seconds": {
                    "recent": round(recent_duration, 2),
                    "baseline": round(baseline_duration, 2),
                    "delta": round(duration_delta, 2),
                    "direction": duration_direction,
                },
                "attempts_delta": attempt_delta,
            },
            "recommendation": {
                "run_style": run_style,
                "best_hour": best_hour,
                "best_slot": best_slot,
                "best_time_label": best_time_label,
                "current_hour_bucket": current_hour,
                "current_slot_bucket": current_slot,
                "current_time_score": round(current_time_score, 4),
                "confidence": round(confidence, 2),
                "reason": "; ".join(reason_parts) if reason_parts else "history-based decision",
            },
            "recent_sessions": recent[-3:],
        }

    def decision_text(self) -> str:
        snapshot = self.decision_snapshot()
        if not snapshot.get("history_count"):
            return ""
        recommendation = snapshot.get("recommendation", {})
        trend = snapshot.get("trend", {})
        success_trend = (trend.get("download_success_rate", {}) or {}).get("direction", "flat")
        duration_trend = (trend.get("download_duration_seconds", {}) or {}).get("direction", "flat")
        best_time_label = recommendation.get("best_time_label", "")
        run_style = recommendation.get("run_style", "")
        confidence = float(recommendation.get("confidence", 0.0) or 0.0)
        return (
            f"plan {run_style}"
            f" | best {best_time_label or 'unknown'}"
            f" | trend {success_trend}/{duration_trend}"
            f" | conf {confidence:.0%}"
        )

    def _record_download_frequency(
        self,
        *,
        outcome_bucket: str,
        hour_bucket: str,
        slot_bucket: str,
        now_text: str,
    ) -> None:
        analytics = self._ensure_download_analytics()
        totals = analytics.setdefault("totals", {"attempts": 0, "success": 0, "failure": 0})
        totals["attempts"] = int(totals.get("attempts", 0) or 0) + 1
        if outcome_bucket == "success":
            totals["success"] = int(totals.get("success", 0) or 0) + 1
        elif outcome_bucket == "failure":
            totals["failure"] = int(totals.get("failure", 0) or 0) + 1

        hour_bucket_stats = self._ensure_frequency_counter(analytics.setdefault("hours", {}), hour_bucket)
        hour_bucket_stats["attempts"] += 1
        if outcome_bucket == "success":
            hour_bucket_stats["success"] += 1
        elif outcome_bucket == "failure":
            hour_bucket_stats["failure"] += 1

        slot_bucket_stats = self._ensure_frequency_counter(analytics.setdefault("slots", {}), slot_bucket)
        slot_bucket_stats["attempts"] += 1
        if outcome_bucket == "success":
            slot_bucket_stats["success"] += 1
        elif outcome_bucket == "failure":
            slot_bucket_stats["failure"] += 1

        session_stats = analytics.setdefault("sessions", {}).setdefault(
            self.session_id,
            {
                "attempts": 0,
                "success": 0,
                "failure": 0,
                "hours": {},
                "slots": {},
                "first_download_at": "",
                "last_download_at": "",
            },
        )
        session_stats["attempts"] = int(session_stats.get("attempts", 0) or 0) + 1
        if outcome_bucket == "success":
            session_stats["success"] = int(session_stats.get("success", 0) or 0) + 1
        elif outcome_bucket == "failure":
            session_stats["failure"] = int(session_stats.get("failure", 0) or 0) + 1
        if not session_stats.get("first_download_at"):
            session_stats["first_download_at"] = now_text
        session_stats["last_download_at"] = now_text

        session_hour_stats = self._ensure_frequency_counter(session_stats.setdefault("hours", {}), hour_bucket)
        session_hour_stats["attempts"] += 1
        if outcome_bucket == "success":
            session_hour_stats["success"] += 1
        elif outcome_bucket == "failure":
            session_hour_stats["failure"] += 1

        session_slot_stats = self._ensure_frequency_counter(session_stats.setdefault("slots", {}), slot_bucket)
        session_slot_stats["attempts"] += 1
        if outcome_bucket == "success":
            session_slot_stats["success"] += 1
        elif outcome_bucket == "failure":
            session_slot_stats["failure"] += 1

        analytics["source_event_count"] = int(analytics.get("source_event_count", 0) or 0) + 1
        self._refresh_download_analytics_rankings()

    def _rebuild_download_analytics_from_events(self) -> None:
        analytics = self._ensure_download_analytics()
        rebuilt = {
            "totals": {"attempts": 0, "success": 0, "failure": 0},
            "hours": {},
            "slots": {},
            "sessions": {},
            "top_sessions": [],
            "hour_rankings": [],
            "slot_rankings": [],
            "best_session": {},
            "best_hour": {},
            "best_slot": {},
            "source_event_count": 0,
            "last_rebuilt_at": datetime.now().isoformat(timespec="seconds"),
            "last_updated": datetime.now().isoformat(timespec="seconds"),
        }
        if os.path.exists(self.event_path):
            try:
                with open(self.event_path, "r", newline="", encoding="utf-8-sig") as f:
                    reader = csv.DictReader(f)
                    for row in reader:
                        if self._clean_text(row.get("portal_key")) != self.portal_key:
                            continue
                        if self._clean_text(row.get("stage")) != "download":
                            continue
                        outcome_bucket = self._outcome_bucket(self._clean_text(row.get("outcome")))
                        meta_raw = row.get("meta") or "{}"
                        try:
                            meta = json.loads(meta_raw)
                        except Exception:
                            meta = {}
                        timestamp_text = self._clean_text(meta.get("timestamp")) or self._clean_text(row.get("timestamp"))
                        hour_bucket = self._clean_text(meta.get("hour_bucket")) or "unknown"
                        slot_bucket = self._clean_text(meta.get("slot_bucket")) or "unknown"
                        session_id = self._clean_text(row.get("session_id")) or "unknown"

                        rebuilt["totals"]["attempts"] += 1
                        if outcome_bucket == "success":
                            rebuilt["totals"]["success"] += 1
                        elif outcome_bucket == "failure":
                            rebuilt["totals"]["failure"] += 1

                        hour_stats = self._ensure_frequency_counter(rebuilt["hours"], hour_bucket)
                        hour_stats["attempts"] += 1
                        if outcome_bucket == "success":
                            hour_stats["success"] += 1
                        elif outcome_bucket == "failure":
                            hour_stats["failure"] += 1

                        slot_stats = self._ensure_frequency_counter(rebuilt["slots"], slot_bucket)
                        slot_stats["attempts"] += 1
                        if outcome_bucket == "success":
                            slot_stats["success"] += 1
                        elif outcome_bucket == "failure":
                            slot_stats["failure"] += 1

                        session_stats = rebuilt["sessions"].setdefault(
                            session_id,
                            {
                                "attempts": 0,
                                "success": 0,
                                "failure": 0,
                                "hours": {},
                                "slots": {},
                                "first_download_at": "",
                                "last_download_at": "",
                            },
                        )
                        session_stats["attempts"] += 1
                        if outcome_bucket == "success":
                            session_stats["success"] += 1
                        elif outcome_bucket == "failure":
                            session_stats["failure"] += 1

                        if timestamp_text and (
                            not session_stats.get("first_download_at")
                            or timestamp_text < session_stats.get("first_download_at", "")
                        ):
                            session_stats["first_download_at"] = timestamp_text
                        if timestamp_text and timestamp_text > session_stats.get("last_download_at", ""):
                            session_stats["last_download_at"] = timestamp_text

                        session_hour_stats = self._ensure_frequency_counter(
                            session_stats.setdefault("hours", {}),
                            hour_bucket,
                        )
                        session_hour_stats["attempts"] += 1
                        if outcome_bucket == "success":
                            session_hour_stats["success"] += 1
                        elif outcome_bucket == "failure":
                            session_hour_stats["failure"] += 1

                        session_slot_stats = self._ensure_frequency_counter(
                            session_stats.setdefault("slots", {}),
                            slot_bucket,
                        )
                        session_slot_stats["attempts"] += 1
                        if outcome_bucket == "success":
                            session_slot_stats["success"] += 1
                        elif outcome_bucket == "failure":
                            session_slot_stats["failure"] += 1

                        rebuilt["source_event_count"] += 1
            except Exception:
                pass
        analytics.clear()
        analytics.update(rebuilt)
        self._refresh_download_analytics_rankings()

    def download_frequency_snapshot(self, top_n: int = 5) -> dict[str, Any]:
        analytics = self._ensure_download_analytics()
        top_sessions = list(analytics.get("top_sessions", []))[: max(1, int(top_n or 1))]
        hour_rankings = list(analytics.get("hour_rankings", []))[: max(1, int(top_n or 1))]
        slot_rankings = list(analytics.get("slot_rankings", []))[: max(1, int(top_n or 1))]
        return {
            "totals": dict(analytics.get("totals", {})),
            "best_session": dict(analytics.get("best_session", {})),
            "best_hour": dict(analytics.get("best_hour", {})),
            "best_slot": dict(analytics.get("best_slot", {})),
            "top_sessions": top_sessions,
            "hour_rankings": hour_rankings,
            "slot_rankings": slot_rankings,
            "source_event_count": int(analytics.get("source_event_count", 0) or 0),
            "last_rebuilt_at": analytics.get("last_rebuilt_at", ""),
            "last_updated": analytics.get("last_updated", ""),
        }

    def download_frequency_text(self) -> str:
        snapshot = self.download_frequency_snapshot(top_n=1)
        parts: list[str] = []
        best_session = snapshot.get("best_session") or {}
        best_hour = snapshot.get("best_hour") or {}
        best_slot = snapshot.get("best_slot") or {}
        if int(best_session.get("success", 0) or 0) > 0:
            parts.append(f"peak run {best_session['success']}")
        if best_hour.get("hour_bucket"):
            parts.append(f"peak {best_hour['hour_bucket']}h {best_hour.get('success', 0)}")
        if best_slot.get("slot_bucket"):
            parts.append(f"peak {best_slot['slot_bucket']} {best_slot.get('success', 0)}")
        return " | ".join(parts)

    def _stage_bucket(self, stage: str) -> dict[str, Any]:
        stage_key = self._normalize_key(stage)
        stages = self.portal.setdefault("stages", {})
        bucket = stages.setdefault(
            stage_key,
            {
                "label": stage,
                "count": 0,
                "success": 0,
                "failure": 0,
                "durations": [],
                "selectors": {},
                "strategies": {},
                "last_outcome": "",
                "last_detail": "",
                "last_duration": None,
                "last_updated": "",
            },
        )
        bucket.setdefault("label", stage)
        bucket.setdefault("count", 0)
        bucket.setdefault("success", 0)
        bucket.setdefault("failure", 0)
        bucket.setdefault("durations", [])
        bucket.setdefault("selectors", {})
        bucket.setdefault("strategies", {})
        bucket.setdefault("last_outcome", "")
        bucket.setdefault("last_detail", "")
        bucket.setdefault("last_duration", None)
        bucket.setdefault("last_updated", "")
        return bucket

    def _write_event(self, stage: str, outcome: str, duration: float | None, detail: str, meta: dict | None) -> None:
        try:
            os.makedirs(self.work_dir, exist_ok=True)
            file_exists = os.path.exists(self.event_path)
            with open(self.event_path, "a", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(
                    f,
                    fieldnames=[
                        "timestamp",
                        "session_id",
                        "portal_key",
                        "portal_name",
                        "stage",
                        "outcome",
                        "duration",
                        "detail",
                        "meta",
                    ],
                )
                if not file_exists:
                    writer.writeheader()
                writer.writerow(
                    {
                        "timestamp": datetime.now().isoformat(timespec="seconds"),
                        "session_id": self.session_id,
                        "portal_key": self.portal_key,
                        "portal_name": self.portal_name,
                        "stage": stage,
                        "outcome": outcome,
                        "duration": "" if duration is None else round(float(duration), 3),
                        "detail": detail[:500],
                        "meta": json.dumps(meta or {}, ensure_ascii=False),
                    }
                )
        except Exception:
            pass

    def _update_recent_events(self, event: dict[str, Any]) -> None:
        recent = self.portal.setdefault("recent_events", [])
        recent.append(event)
        self.portal["recent_events"] = recent[-40:]

    def _update_counters(self, stage_key: str, outcome_bucket: str) -> None:
        counters = self.portal.setdefault("counters", {})
        counters.setdefault("consecutive_failures", 0)
        counters.setdefault("consecutive_row_lookup_failures", 0)
        counters.setdefault("consecutive_download_failures", 0)
        counters.setdefault("login_failures", 0)
        counters.setdefault("browser_close_events", 0)

        if outcome_bucket == "success":
            counters["consecutive_failures"] = 0
            if stage_key == "row_lookup":
                counters["consecutive_row_lookup_failures"] = 0
            if stage_key == "download":
                counters["consecutive_download_failures"] = 0
            return

        if outcome_bucket != "failure":
            return

        counters["consecutive_failures"] += 1
        if stage_key == "row_lookup":
            counters["consecutive_row_lookup_failures"] += 1
        if stage_key == "download":
            counters["consecutive_download_failures"] += 1
        if stage_key == "login":
            counters["login_failures"] += 1
        if stage_key in {"browser_closed", "browserclose"}:
            counters["browser_close_events"] += 1

    def record_stage(
        self,
        stage: str,
        outcome: str = "success",
        duration: float | None = None,
        detail: str = "",
        selector: str = "",
        strategy: str = "",
        page: int | None = None,
        count: int | None = None,
        extra: dict[str, Any] | None = None,
    ) -> None:
        stage_bucket = self._stage_bucket(stage)
        stage_key = self._normalize_key(stage)
        outcome_text = (outcome or "info").strip()
        outcome_bucket = self._outcome_bucket(outcome_text)
        now_dt = datetime.now()
        now_text = now_dt.isoformat(timespec="seconds")
        hour_bucket, slot_bucket = self._time_bucket_keys(now_dt)

        stage_bucket["count"] += 1
        if duration is not None:
            try:
                stage_bucket["durations"].append(round(float(duration), 3))
                stage_bucket["durations"] = stage_bucket["durations"][-40:]
                stage_bucket["last_duration"] = round(float(duration), 3)
            except Exception:
                pass
        if outcome_bucket == "success":
            stage_bucket["success"] += 1
        elif outcome_bucket == "failure":
            stage_bucket["failure"] += 1
        stage_bucket["last_outcome"] = outcome_text
        stage_bucket["last_detail"] = detail[:500]
        stage_bucket["last_updated"] = now_text
        if selector:
            selectors = stage_bucket.setdefault("selectors", {})
            bucket = selectors.setdefault(selector, {"count": 0, "success": 0, "failure": 0})
            bucket["count"] += 1
            if outcome_bucket == "success":
                bucket["success"] += 1
            elif outcome_bucket == "failure":
                bucket["failure"] += 1
        if strategy:
            strategies = stage_bucket.setdefault("strategies", {})
            bucket = strategies.setdefault(strategy, {"count": 0, "success": 0, "failure": 0})
            bucket["count"] += 1
            if outcome_bucket == "success":
                bucket["success"] += 1
            elif outcome_bucket == "failure":
                bucket["failure"] += 1
        if page is not None:
            stage_bucket["last_page"] = page
        if count is not None:
            stage_bucket["last_count"] = count
        if extra:
            stage_bucket["last_extra"] = extra

        self._update_time_buckets(stage_key, outcome_bucket, duration, now_dt)
        self._update_counters(stage_key, outcome_bucket)
        event = {
            "timestamp": now_text,
            "stage": stage,
            "outcome": outcome_text,
            "duration": None if duration is None else round(float(duration), 3),
            "detail": detail[:500],
            "selector": selector,
            "strategy": strategy,
            "page": page,
            "count": count,
            "extra": extra or {},
            "hour_bucket": hour_bucket,
            "slot_bucket": slot_bucket,
        }
        if stage_key == "download":
            self._record_download_frequency(
                outcome_bucket=outcome_bucket,
                hour_bucket=hour_bucket,
                slot_bucket=slot_bucket,
                now_text=now_text,
            )
        self._update_recent_events(event)
        self._write_event(stage, outcome_text, duration, detail, event)
        self.portal["latest_summary"] = self.summary_text()
        self._save_state()

    def record_search_path(
        self,
        path: str,
        outcome: str = "success",
        detail: str = "",
        duration: float | None = None,
        extra: dict[str, Any] | None = None,
    ) -> None:
        self.record_stage(
            "search_path",
            outcome=outcome,
            duration=duration,
            detail=detail,
            selector=path,
            extra=extra,
        )

    def record_row_lookup(
        self,
        method: str,
        outcome: str = "success",
        detail: str = "",
        duration: float | None = None,
        extra: dict[str, Any] | None = None,
    ) -> None:
        self.record_stage(
            "row_lookup",
            outcome=outcome,
            duration=duration,
            detail=detail,
            selector=method,
            extra=extra,
        )

    def record_download(
        self,
        strategy: str,
        outcome: str = "success",
        detail: str = "",
        duration: float | None = None,
        extra: dict[str, Any] | None = None,
    ) -> None:
        self.record_stage(
            "download",
            outcome=outcome,
            duration=duration,
            detail=detail,
            strategy=strategy,
            extra=extra,
        )

    def record_structure(
        self,
        selector: str,
        headers: list[str] | None = None,
        row_count: int | None = None,
        frame_url: str = "",
        strategy: str = "",
        search_box_path: str = "",
        page: int | None = None,
        total: int | None = None,
        notes: str = "",
    ) -> None:
        headers = [self._clean_text(item) for item in (headers or []) if self._clean_text(item)]
        fingerprint = hashlib.sha1("|".join(headers).encode("utf-8")).hexdigest()[:12] if headers else ""
        structure_bucket = self.portal.setdefault("structures", {})
        selector_key = self._normalize_key(selector or "unknown")
        bucket = structure_bucket.setdefault(
            selector_key,
            {
                "selector": selector,
                "observations": 0,
                "header_fingerprint": "",
                "last_headers": [],
                "last_row_count": None,
                "last_frame_url": "",
                "last_strategy": "",
                "last_search_box_path": "",
                "last_page": None,
                "last_total": None,
                "last_notes": "",
            },
        )
        bucket["selector"] = selector
        bucket["observations"] += 1
        bucket["header_fingerprint"] = fingerprint
        bucket["last_headers"] = headers[:20]
        bucket["last_row_count"] = row_count
        bucket["last_frame_url"] = frame_url
        bucket["last_strategy"] = strategy
        bucket["last_search_box_path"] = search_box_path
        bucket["last_page"] = page
        bucket["last_total"] = total
        bucket["last_notes"] = notes[:250]
        self.record_stage(
            "table_structure",
            outcome="info",
            detail=f"selector={selector}; rows={row_count}; headers={len(headers)}; {notes}".strip(),
            selector=selector,
            strategy=strategy,
            page=page,
            count=row_count,
            extra={
                "header_fingerprint": fingerprint,
                "search_box_path": search_box_path,
                "frame_url": frame_url,
                "total": total,
            },
        )

    @staticmethod
    def _build_stats_dict(
        *,
        count: int,
        success: int,
        failure: int,
        durations: list[float],
        backfill_failure_from_count: bool = False,
        last_outcome: str = "",
        last_detail: str = "",
        last_duration: float | None = None,
    ) -> dict[str, Any]:
        # Older versions wrote outcome="failure" events but did not bucket that
        # exact word as a failure. For download, neutral records are not expected,
        # so recover the historical miss from count-success.
        if backfill_failure_from_count and failure == 0 and success < count:
            failure = count - success
        success_rate = (success / count) if count else 0.0
        median = 0.0
        p75 = 0.0
        if durations:
            ordered = sorted(durations)
            median = ordered[len(ordered) // 2]
            p75_index = min(len(ordered) - 1, int(round((len(ordered) - 1) * 0.75)))
            p75 = ordered[p75_index]
        return {
            "count": count,
            "success": success,
            "failure": failure,
            "success_rate": success_rate,
            "median": median,
            "p75": p75,
            "durations": durations,
            "last_outcome": last_outcome,
            "last_detail": last_detail,
            "last_duration": last_duration,
        }

    def stage_stats(self, stage: str) -> dict[str, Any]:
        bucket = self._stage_bucket(stage)
        durations = [float(x) for x in bucket.get("durations", []) if isinstance(x, (int, float))]
        count = int(bucket.get("count", 0) or 0)
        success = int(bucket.get("success", 0) or 0)
        failure = int(bucket.get("failure", 0) or 0)
        if self._normalize_key(stage) != "download":
            # For non-download stages, trust explicit failure counters.
            failure = int(bucket.get("failure", 0) or 0)
        return self._build_stats_dict(
            count=count,
            success=success,
            failure=failure,
            durations=durations,
            backfill_failure_from_count=(self._normalize_key(stage) == "download"),
            last_outcome=bucket.get("last_outcome", ""),
            last_detail=bucket.get("last_detail", ""),
            last_duration=bucket.get("last_duration"),
        )

    def time_stage_stats(self, stage: str, *, category: str, key: str) -> dict[str, Any]:
        time_buckets = self.portal.get("time_buckets", {})
        category_bucket = time_buckets.get(category, {}) if isinstance(time_buckets, dict) else {}
        if not isinstance(category_bucket, dict):
            category_bucket = {}
        bucket = category_bucket.get(key, {})
        if not isinstance(bucket, dict):
            bucket = {}
        stage_key = self._normalize_key(stage)
        stage_bucket = bucket.get("stages", {}).get(stage_key, {}) if isinstance(bucket.get("stages", {}), dict) else {}
        if not isinstance(stage_bucket, dict):
            stage_bucket = {}
        durations = [
            float(x) for x in stage_bucket.get("durations", []) if isinstance(x, (int, float))
        ]
        count = int(stage_bucket.get("count", 0) or 0)
        success = int(stage_bucket.get("success", 0) or 0)
        failure = int(stage_bucket.get("failure", 0) or 0)
        return self._build_stats_dict(
            count=count,
            success=success,
            failure=failure,
            durations=durations,
            backfill_failure_from_count=(stage_key == "download"),
            last_outcome="",
            last_detail="",
            last_duration=stage_bucket.get("last_duration"),
        )

    def recommended_wait(self, stage: str, default: float) -> float:
        stats = self.stage_stats(stage)
        durations = stats.get("durations", [])
        if not durations:
            wait = float(default)
        else:
            ordered = sorted(durations[-12:])
            median = ordered[len(ordered) // 2]
            p75 = ordered[min(len(ordered) - 1, int(round((len(ordered) - 1) * 0.75)))]
            wait = max(float(default), median * 1.25 + 0.8, p75 * 1.12 + 0.4)
            if self.portal.get("counters", {}).get("consecutive_failures", 0) >= 3:
                wait *= 1.1
        wait = max(2.0, min(wait, max(float(default) * 3.0, 45.0)))
        return round(wait, 1)

    def recommended_download_policy(
        self,
        default_event_timeout: float = 25.0,
        default_attempts: int = 2,
    ) -> dict[str, Any]:
        """
        Turn collected portal behavior into runtime download knobs.

        Old ASPX pages often register the click but silently skip the browser
        download event. Historical telemetry tells us whether to retry faster,
        retry more, or add a short cooldown instead of blindly waiting.
        """
        stats = self.stage_stats("download")
        counters = self.portal.get("counters", {})
        durations = [float(x) for x in stats.get("durations", []) if isinstance(x, (int, float))]
        successes = int(stats.get("success", 0) or 0)
        failures = int(stats.get("failure", 0) or 0)
        count = int(stats.get("count", 0) or 0)
        failure_rate = (failures / count) if count else 0.0

        hour_key, slot_key = self._time_bucket_keys()
        hour_stats = self.time_stage_stats("download", category="hours", key=hour_key)
        slot_stats = self.time_stage_stats("download", category="slots", key=slot_key)
        effective = stats
        profile_tag = "global"
        if int(hour_stats.get("count", 0) or 0) >= 6:
            effective = hour_stats
            profile_tag = f"hour:{hour_key}"
        elif int(slot_stats.get("count", 0) or 0) >= 10:
            effective = slot_stats
            profile_tag = f"slot:{slot_key}"

        eff_durations = [
            float(x) for x in effective.get("durations", []) if isinstance(x, (int, float))
        ]
        eff_successes = int(effective.get("success", 0) or 0)
        eff_failures = int(effective.get("failure", 0) or 0)
        eff_count = int(effective.get("count", 0) or 0)
        eff_failure_rate = (eff_failures / eff_count) if eff_count else failure_rate

        # Successful downloads are normally fast. Timeout samples are useful for
        # failure-rate, but should not inflate the wait window too much.
        fast_success_durations = [
            d for d in eff_durations if 0 < d < max(8.0, float(default_event_timeout) * 0.8)
        ]
        if fast_success_durations:
            ordered = sorted(fast_success_durations[-20:])
            p75 = ordered[min(len(ordered) - 1, int(round((len(ordered) - 1) * 0.75)))]
            event_timeout = max(12.0, min(30.0, p75 * 4.0 + 6.0))
        else:
            event_timeout = float(default_event_timeout)

        if eff_failure_rate >= 0.08 or counters.get("consecutive_download_failures", 0) > 0:
            event_timeout = max(event_timeout, 20.0)
        if eff_failure_rate >= 0.28 or counters.get("consecutive_download_failures", 0) >= 4:
            attempts = max(int(default_attempts), 5)
            cooldown = 2.4
            event_timeout = max(event_timeout, 24.0)
        elif eff_failure_rate >= 0.18 or counters.get("consecutive_download_failures", 0) >= 2:
            attempts = max(int(default_attempts), 4)
            cooldown = 2.0
            event_timeout = max(event_timeout, 22.0)
        elif eff_failure_rate >= 0.08:
            attempts = max(int(default_attempts), 3)
            cooldown = 1.5
        else:
            attempts = int(default_attempts)
            cooldown = 1.0

        attempts = max(1, min(attempts, 6))
        event_timeout = round(max(10.0, min(event_timeout, 45.0)), 1)
        return {
            "event_timeout": event_timeout,
            "max_attempts": attempts,
            "retry_cooldown": cooldown,
            "failure_rate": round(failure_rate, 3),
            "effective_failure_rate": round(eff_failure_rate, 3),
            "time_profile": profile_tag,
            "hour_bucket": hour_key,
            "slot_bucket": slot_key,
            "success": successes,
            "failure": failures,
            "reason": (
                f"download_policy profile={profile_tag} "
                f"effective_success={eff_successes} effective_failure={eff_failures} "
                f"effective_failure_rate={eff_failure_rate:.1%} "
                f"(global_failure_rate={failure_rate:.1%})"
            ),
        }

    def should_restart_browser(self) -> bool:
        counters = self.portal.get("counters", {})
        if counters.get("browser_close_events", 0) > 0:
            return True
        if counters.get("consecutive_download_failures", 0) >= 3:
            return True
        if counters.get("consecutive_row_lookup_failures", 0) >= 6:
            return True
        if counters.get("consecutive_failures", 0) >= 8:
            return True
        return False

    def should_relogin(self) -> bool:
        counters = self.portal.get("counters", {})
        if counters.get("login_failures", 0) >= 2:
            return True
        if counters.get("consecutive_download_failures", 0) >= 2 and self.session_age_seconds() > 1800:
            return True
        if counters.get("consecutive_row_lookup_failures", 0) >= 4 and self.session_age_seconds() > 2400:
            return True
        return False

    def session_age_seconds(self) -> float:
        return max(0.0, time.time() - self.session_started_at)

    def advice_text(self) -> str:
        hints: list[str] = []
        if self.should_restart_browser():
            hints.append("restart browser")
        elif self.should_relogin():
            hints.append("relogin")
        counters = self.portal.get("counters", {})
        if counters.get("consecutive_row_lookup_failures", 0) >= 3:
            hints.append("row lookup unstable")
        if counters.get("consecutive_download_failures", 0) >= 2:
            hints.append("download unstable")
        return ", ".join(hints[:2])

    def summary_text(self, page: int | None = None, total: int | None = None) -> str:
        parts: list[str] = []
        login = self.stage_stats("login")
        menu = self.stage_stats("menu_load")
        scrape = self.stage_stats("scrape_page")
        lookup = self.stage_stats("row_lookup")
        download = self.stage_stats("download")
        structure = self.portal.get("structures", {})

        if login["count"]:
            parts.append(f"login {login['median']:.1f}s")
        if menu["count"]:
            parts.append(f"menu {menu['median']:.1f}s")
        if scrape["count"]:
            parts.append(f"scrape {scrape['median']:.1f}s/page")
        if lookup["count"]:
            parts.append(f"lookup {lookup['success_rate']:.0%}")
        if download["count"]:
            parts.append(f"download {download['success_rate']:.0%}")
            hour_key, slot_key = self._time_bucket_keys()
            hour_dl = self.time_stage_stats("download", category="hours", key=hour_key)
            slot_dl = self.time_stage_stats("download", category="slots", key=slot_key)
            if int(hour_dl.get("count", 0) or 0) > 0:
                parts.append(f"hour[{hour_key}] {hour_dl['success_rate']:.0%}")
            elif int(slot_dl.get("count", 0) or 0) > 0:
                parts.append(f"slot[{slot_key}] {slot_dl['success_rate']:.0%}")
            peak_text = self.download_frequency_text()
            if peak_text:
                parts.append(peak_text)
        if structure:
            last_selector = ""
            last_rows = None
            for bucket in structure.values():
                last_selector = bucket.get("selector", last_selector)
                last_rows = bucket.get("last_row_count", last_rows)
            if last_selector:
                parts.append(f"dom {last_selector}")
            if last_rows is not None:
                parts.append(f"rows {last_rows}")
        decision = self.decision_text()
        if decision:
            parts.append(decision)
        if page is not None and total is not None:
            parts.append(f"page {page}/{total}")
        advice = self.advice_text()
        if advice:
            parts.append(advice)

        if not parts:
            return "Behavior | collecting..."
        return "Behavior | " + " | ".join(parts)

    def finish(self, status: str = "done", detail: str = "") -> None:
        self.session_ended_at = time.time()
        session_bucket = self.portal.setdefault("sessions", [])
        current_download = self._ensure_download_analytics().get("sessions", {}).get(self.session_id, {})
        current_download_summary = self._session_frequency_summary(self.session_id, current_download) if current_download else {}
        decision_snapshot = self.decision_snapshot()
        if session_bucket:
            session_bucket[-1].update(
                {
                    "status": status,
                    "ended_at": datetime.now().isoformat(timespec="seconds"),
                    "detail": detail[:250],
                    "download_attempts": current_download_summary.get("attempts", 0),
                    "download_success": current_download_summary.get("success", 0),
                    "download_failure": current_download_summary.get("failure", 0),
                    "download_best_hour": (current_download_summary.get("best_hour") or {}).get("hour_bucket", ""),
                    "download_best_slot": (current_download_summary.get("best_slot") or {}).get("slot_bucket", ""),
                    "decision_snapshot": decision_snapshot,
                }
            )
        decision_bucket = self.portal.setdefault("decision_intelligence", {"latest": {}, "history": []})
        decision_bucket["latest"] = decision_snapshot
        history_bucket = decision_bucket.setdefault("history", [])
        compact_decision = {
            "session_id": self.session_id,
            "status": status,
            "ended_at": datetime.now().isoformat(timespec="seconds"),
            "history_count": decision_snapshot.get("history_count", 0),
            "trend": decision_snapshot.get("trend", {}),
            "recommendation": decision_snapshot.get("recommendation", {}),
        }
        history_bucket.append(compact_decision)
        decision_bucket["history"] = history_bucket[-25:]
        self.record_stage(
            "session_end",
            outcome=status,
            detail=detail,
            extra={
                "session_age_seconds": round(self.session_age_seconds(), 2),
                "status": status,
            },
        )


CollectionBehaviorBot = BehaviorCollector

__all__ = ["BehaviorCollector", "CollectionBehaviorBot"]
