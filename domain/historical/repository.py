"""
Historical Repository implementation using SQLite.
Stores canonical observations, handles deduplication/upsert, and provides comparison retrieval.
"""

import sqlite3
import json
import os
from typing import List, Optional, Dict, Any, Tuple
from datetime import datetime, timezone

from schemas.contracts import CanonicalObservation, ProvenanceItem
from domain.normalization.period_parser import get_previous_month, get_previous_year


class HistoricalRepository:
    def __init__(self, db_path: str = "data/historical_repository.db"):
        self.db_path = db_path
        os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
        self._init_db()

    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS observations (
                    observation_id TEXT PRIMARY KEY,
                    dataset_id TEXT,
                    survey_id TEXT,
                    period_code TEXT,
                    period_label TEXT,
                    indicator_code TEXT,
                    indicator_name TEXT,
                    category_code TEXT,
                    subcategory_code TEXT,
                    value REAL,
                    unit TEXT,
                    source_file TEXT,
                    sheet_name TEXT,
                    source_cell TEXT,
                    source_range TEXT,
                    source_hash TEXT,
                    created_at TEXT,
                    UNIQUE(survey_id, period_code, indicator_code, category_code, subcategory_code)
                )
            """)
            cursor.execute("CREATE INDEX IF NOT EXISTS idx_obs_period ON observations(period_code)")
            cursor.execute("CREATE INDEX IF NOT EXISTS idx_obs_indicator ON observations(indicator_code, category_code)")

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS upload_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    upload_timestamp TEXT NOT NULL,
                    original_filename TEXT NOT NULL,
                    saved_filename TEXT NOT NULL,
                    saved_path TEXT NOT NULL,
                    file_size INTEGER,
                    detected_periods TEXT,
                    upserted_count INTEGER,
                    status TEXT,
                    created_at TEXT
                )
            """)
            cursor.execute("CREATE INDEX IF NOT EXISTS idx_upload_timestamp ON upload_history(upload_timestamp)")
            conn.commit()

    def record_upload(
        self,
        original_filename: str,
        saved_filename: str,
        saved_path: str,
        file_size: int,
        detected_periods: List[str],
        upserted_count: int,
        status: str = "SUCCESS"
    ) -> int:
        now_iso = datetime.now(timezone.utc).isoformat()
        now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO upload_history (
                    upload_timestamp, original_filename, saved_filename, saved_path,
                    file_size, detected_periods, upserted_count, status, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                now_ts,
                original_filename,
                saved_filename,
                saved_path,
                file_size,
                json.dumps(detected_periods),
                upserted_count,
                status,
                now_iso
            ))
            conn.commit()
            return cursor.lastrowid

    def list_upload_history(self, limit: int = 50) -> List[Dict[str, Any]]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT * FROM upload_history
                ORDER BY id DESC LIMIT ?
            """, (limit,))
            rows = cursor.fetchall()
            results = []
            for r in rows:
                try:
                    periods = json.loads(r["detected_periods"]) if r["detected_periods"] else []
                except Exception:
                    periods = []
                results.append({
                    "id": r["id"],
                    "upload_timestamp": r["upload_timestamp"],
                    "original_filename": r["original_filename"],
                    "saved_filename": r["saved_filename"],
                    "saved_path": r["saved_path"],
                    "file_size": r["file_size"],
                    "detected_periods": periods,
                    "upserted_count": r["upserted_count"],
                    "status": r["status"],
                    "created_at": r["created_at"]
                })
            return results

    def get_upload_history_record(self, upload_id: int) -> Optional[Dict[str, Any]]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                "SELECT id, saved_filename, saved_path FROM upload_history WHERE id = ?",
                (upload_id,),
            )
            row = cursor.fetchone()
            return dict(row) if row else None

    def delete_upload_history(self, upload_id: int) -> bool:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM upload_history WHERE id = ?", (upload_id,))
            conn.commit()
            return cursor.rowcount > 0

    def upsert_observations(self, observations: List[CanonicalObservation]) -> int:
        """
        Upserts observations. Returns number of rows inserted/updated.
        """
        if not observations:
            return 0

        upserted = 0
        with self._get_connection() as conn:
            cursor = conn.cursor()
            for obs in observations:
                prov = obs.provenance
                cursor.execute("""
                    INSERT INTO observations (
                        observation_id, dataset_id, survey_id, period_code, period_label,
                        indicator_code, indicator_name, category_code, subcategory_code,
                        value, unit, source_file, sheet_name, source_cell, source_range,
                        source_hash, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(survey_id, period_code, indicator_code, category_code, subcategory_code)
                    DO UPDATE SET
                        value=excluded.value,
                        dataset_id=excluded.dataset_id,
                        period_label=excluded.period_label,
                        unit=excluded.unit,
                        source_file=excluded.source_file,
                        sheet_name=excluded.sheet_name,
                        source_cell=excluded.source_cell,
                        source_hash=excluded.source_hash,
                        created_at=excluded.created_at
                """, (
                    obs.observation_id,
                    obs.dataset_id,
                    obs.survey_id,
                    obs.period_code,
                    obs.period_label,
                    obs.indicator_code,
                    obs.indicator_name,
                    obs.category_code,
                    obs.subcategory_code or "GABUNGAN",
                    obs.value,
                    obs.unit,
                    prov.source_file,
                    prov.sheet_name,
                    prov.source_cell,
                    prov.source_range,
                    prov.source_hash,
                    obs.created_at.isoformat() if hasattr(obs.created_at, 'isoformat') else str(obs.created_at)
                ))
                upserted += 1
            conn.commit()
        return upserted

    def _row_to_obs(self, row: sqlite3.Row) -> CanonicalObservation:
        prov = ProvenanceItem(
            dataset_id=row["dataset_id"],
            source_file=row["source_file"],
            sheet_name=row["sheet_name"],
            source_cell=row["source_cell"],
            source_range=row["source_range"],
            source_hash=row["source_hash"],
        )
        return CanonicalObservation(
            observation_id=row["observation_id"],
            dataset_id=row["dataset_id"],
            survey_id=row["survey_id"],
            period_code=row["period_code"],
            period_label=row["period_label"],
            indicator_code=row["indicator_code"],
            indicator_name=row["indicator_name"],
            category_code=row["category_code"],
            subcategory_code=row["subcategory_code"],
            value=row["value"],
            unit=row["unit"],
            provenance=prov,
            created_at=datetime.fromisoformat(row["created_at"]) if row["created_at"] else datetime.now(timezone.utc)
        )

    def get_period_observations(self, period_code: str) -> List[CanonicalObservation]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT * FROM observations WHERE period_code = ?", (period_code,))
            rows = cursor.fetchall()
            return [self._row_to_obs(r) for r in rows]

    def get_comparison_datasets(self, target_period: str) -> Dict[str, List[CanonicalObservation]]:
        """
        Retrieves current (T), T-1 (MoM), and T-12 (YoY) observation sets.
        """
        t_minus_1 = get_previous_month(target_period)
        t_minus_12 = get_previous_year(target_period)

        return {
            "current": self.get_period_observations(target_period),
            "mom": self.get_period_observations(t_minus_1),
            "yoy": self.get_period_observations(t_minus_12),
        }

    def list_periods(self) -> List[str]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT DISTINCT period_code FROM observations ORDER BY period_code ASC")
            return [row["period_code"] for row in cursor.fetchall()]

    def get_time_series(self, indicator_code: str, category_code: str, subcategory_code: str = "GABUNGAN", limit: int = 13, end_period: Optional[str] = None) -> List[CanonicalObservation]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if end_period:
                cursor.execute("""
                    SELECT * FROM observations
                    WHERE indicator_code = ? AND category_code = ? AND subcategory_code = ?
                      AND period_code <= ?
                    ORDER BY period_code DESC LIMIT ?
                """, (indicator_code, category_code, subcategory_code, end_period, limit))
            else:
                cursor.execute("""
                    SELECT * FROM observations
                    WHERE indicator_code = ? AND category_code = ? AND subcategory_code = ?
                    ORDER BY period_code DESC LIMIT ?
                """, (indicator_code, category_code, subcategory_code, limit))
            rows = cursor.fetchall()
            return [self._row_to_obs(r) for r in reversed(rows)]
