"""
Excel Ingestion and Normalization Module for BPS TPK and RLMT data.
Extracts observations and full provenance tracking from multi-sheet or single-sheet workbooks.
"""

import os
import openpyxl
from openpyxl.utils import get_column_letter
from typing import List, Dict, Any, Optional, Tuple
import hashlib
from datetime import datetime

from schemas.contracts import CanonicalObservation, ProvenanceItem
from domain.normalization.period_parser import parse_period_string


class BPSExcelParser:
    """
    Parses BPS TPK (Tingkat Penghunian Kamar) and RLMT (Rata-rata Lama Menginap Tamu) spreadsheets.
    """

    def __init__(self, dataset_id: str = "dataset_default"):
        self.dataset_id = dataset_id

    @staticmethod
    def calculate_file_hash(filepath: str) -> str:
        sha256 = hashlib.sha256()
        with open(filepath, "rb") as f:
            while chunk := f.read(65536):
                sha256.update(chunk)
        return sha256.hexdigest()

    def parse_workbook(self, filepath: str, specific_sheet: Optional[str] = None) -> List[CanonicalObservation]:
        """
        Parses all relevant sheets in the workbook or a specific sheet.
        Returns a list of CanonicalObservation objects.
        """
        if not os.path.exists(filepath):
            raise FileNotFoundError(f"File {filepath} not found.")

        file_hash = self.calculate_file_hash(filepath)
        filename = os.path.basename(filepath)
        wb = openpyxl.load_workbook(filepath, data_only=True)

        sheets_to_process = [specific_sheet] if specific_sheet else wb.sheetnames
        all_observations: List[CanonicalObservation] = []

        for sheet_name in sheets_to_process:
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            obs = self._parse_sheet(ws, filename, sheet_name, file_hash)
            all_observations.extend(obs)

        return all_observations

    def _parse_sheet(self, ws, filename: str, sheet_name: str, file_hash: str) -> List[CanonicalObservation]:
        observations: List[CanonicalObservation] = []

        # 1. Parse TPK section (Search for TPK header row)
        tpk_header_row = None
        tpk_cols: Dict[int, Tuple[str, str]] = {}  # col_idx -> (period_code, period_label)

        for r in range(1, min(10, ws.max_row + 1)):
            for c in range(2, min(30, ws.max_column + 1)):
                val = ws.cell(r, c).value
                if val:
                    # Ignore datetime objects if they represent dates beyond typical column span or check text
                    if isinstance(val, datetime):
                        val = f"{val.year}-{val.month:02d}"
                    parsed = parse_period_string(str(val))
                    if parsed:
                        tpk_header_row = r
                        tpk_cols[c] = parsed

            if tpk_header_row is not None and len(tpk_cols) > 0:
                break

        if tpk_header_row is not None:
            # Map row categories
            cat_map = {}
            for r in range(tpk_header_row + 1, min(tpk_header_row + 6, ws.max_row + 1)):
                c1_val = str(ws.cell(r, 1).value or "").strip().lower()
                if "bintang+nonbintang" in c1_val or "total" in c1_val or "gabungan" in c1_val:
                    cat_map[r] = "TOTAL"
                elif "nonbintang" in c1_val or "non bintang" in c1_val:
                    cat_map[r] = "NONBINTANG"
                elif "bintang" in c1_val:
                    cat_map[r] = "BINTANG"

            # Check for difference columns: if any TPK value in the column is negative, it's a difference column!
            valid_tpk_cols = {}
            for col_idx, (p_code, p_label) in tpk_cols.items():
                is_diff_col = False
                for row_idx in cat_map.keys():
                    val = ws.cell(row_idx, col_idx).value
                    if val is not None:
                        try:
                            if float(val) < 0:
                                is_diff_col = True
                                break
                        except (ValueError, TypeError):
                            pass
                if not is_diff_col:
                    valid_tpk_cols[col_idx] = (p_code, p_label)

            for col_idx, (p_code, p_label) in valid_tpk_cols.items():
                col_letter = get_column_letter(col_idx)
                for row_idx, cat_code in cat_map.items():
                    val = ws.cell(row_idx, col_idx).value
                    if val is not None:
                        try:
                            num_val = float(val)
                            if 0 < num_val <= 1.0:
                                num_val = round(num_val * 100, 2)
                            else:
                                num_val = round(num_val, 2)

                            # TPK must be in [0, 100]
                            if 0 <= num_val <= 100:
                                cell_coord = f"{col_letter}{row_idx}"
                                obs_id = f"obs_tpk_{cat_code}_{p_code}_{sheet_name}_{cell_coord}".replace(" ", "_")
                                prov = ProvenanceItem(
                                    dataset_id=self.dataset_id,
                                    source_file=filename,
                                    sheet_name=sheet_name,
                                    source_cell=cell_coord,
                                    source_hash=file_hash
                                )
                                observations.append(CanonicalObservation(
                                    observation_id=obs_id,
                                    dataset_id=self.dataset_id,
                                    survey_id="TPK",
                                    period_code=p_code,
                                    period_label=p_label,
                                    indicator_code="TPK",
                                    indicator_name="Tingkat Penghunian Kamar",
                                    category_code=cat_code,
                                    subcategory_code="GABUNGAN",
                                    value=num_val,
                                    unit="%",
                                    provenance=prov
                                ))
                        except (ValueError, TypeError):
                            pass

        # 2. Parse RLMT section
        rlmt_header_row = None
        for r in range(6, min(20, ws.max_row + 1)):
            v = str(ws.cell(r, 1).value or "").strip().upper()
            if "RLMT" in v:
                rlmt_header_row = r
                break

        if rlmt_header_row is not None:
            subhead_row = rlmt_header_row + 1
            current_period = None
            rlmt_cols: Dict[int, Tuple[str, str, str]] = {}

            for c in range(2, min(50, ws.max_column + 1)):
                p_val = ws.cell(rlmt_header_row, c).value
                if p_val:
                    if isinstance(p_val, datetime):
                        p_val = f"{p_val.year}-{p_val.month:02d}"
                    parsed_p = parse_period_string(str(p_val))
                    if parsed_p:
                        current_period = parsed_p

                sub_val = str(ws.cell(subhead_row, c).value or "").strip().upper()
                subcat = None
                if "ASING" in sub_val:
                    subcat = "ASING"
                elif "NUSANTARA" in sub_val or "INDONESIA" in sub_val:
                    subcat = "NUSANTARA"
                elif "GABUNGAN" in sub_val or "TOTAL" in sub_val:
                    subcat = "GABUNGAN"

                if current_period and subcat:
                    rlmt_cols[c] = (current_period[0], current_period[1], subcat)

            rlmt_cats = {}
            for r in range(subhead_row + 1, min(subhead_row + 5, ws.max_row + 1)):
                c1_val = str(ws.cell(r, 1).value or "").strip().lower()
                if "bintang+nonbintang" in c1_val or "gabungan" in c1_val or "total" in c1_val:
                    rlmt_cats[r] = "TOTAL"
                elif "nonbintang" in c1_val or "non bintang" in c1_val:
                    rlmt_cats[r] = "NONBINTANG"
                elif "bintang" in c1_val:
                    rlmt_cats[r] = "BINTANG"

            for col_idx, (p_code, p_label, subcat) in rlmt_cols.items():
                col_letter = get_column_letter(col_idx)
                for row_idx, cat_code in rlmt_cats.items():
                    val = ws.cell(row_idx, col_idx).value
                    if val is not None:
                        try:
                            num_val = round(float(val), 2)
                            if 0 <= num_val <= 60:
                                cell_coord = f"{col_letter}{row_idx}"
                                obs_id = f"obs_rlmt_{cat_code}_{subcat}_{p_code}_{sheet_name}_{cell_coord}".replace(" ", "_")
                                prov = ProvenanceItem(
                                    dataset_id=self.dataset_id,
                                    source_file=filename,
                                    sheet_name=sheet_name,
                                    source_cell=cell_coord,
                                    source_hash=file_hash
                                )
                                observations.append(CanonicalObservation(
                                    observation_id=obs_id,
                                    dataset_id=self.dataset_id,
                                    survey_id="TPK",
                                    period_code=p_code,
                                    period_label=p_label,
                                    indicator_code="RLMT",
                                    indicator_name="Rata-rata Lama Menginap Tamu",
                                    category_code=cat_code,
                                    subcategory_code=subcat,
                                    value=num_val,
                                    unit="malam",
                                    provenance=prov
                                ))
                        except (ValueError, TypeError):
                            pass

        return observations
