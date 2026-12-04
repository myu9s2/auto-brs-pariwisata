"""
Claim Extractor Module.
Extracts numeric, directional, and comparative claims from narrative text.
Ignores year labels (e.g. 2024, 2025, 2026) to prevent false claim extraction.
"""

import re
from typing import List, Dict, Any
from schemas.contracts import Claim, FactJSON


class ClaimExtractor:
    """
    Extracts factual and numeric claims from generated Indonesian BPS narrative text.
    """

    def extract_claims(self, narrative_id: str, text: str, allowed_facts: List[FactJSON]) -> List[Claim]:
        claims: List[Claim] = []
        claim_counter = 1

        # Matches:
        # 1) Decimal numbers with comma e.g. 39,94, 4,91, 1,23 (optional unit)
        # 2) Whole numbers explicitly followed by statistical units (persen, poin, malam)
        # Explicitly avoids 4-digit years like 2025, 2026
        num_pattern = re.compile(
            r"(?<!\d)(\d{1,3},\d{1,2})\s*(persen|poin|malam)?|(?<!\d)(\d{1,3})\s+(persen|poin|malam)\b",
            re.IGNORECASE
        )

        # Directional keywords
        direction_pattern = re.compile(
            r"\b(turun|penurunan|naik|kenaikan|lebih singkat|lebih lama|lebih tinggi|lebih rendah)\b",
            re.IGNORECASE
        )

        sentences = [s.strip() for s in re.split(r"[.\n]", text) if s.strip()]

        for sent in sentences:
            # 1. Numeric claims
            for match in num_pattern.finditer(sent):
                if match.group(1):  # Decimal e.g. 39,94
                    raw_num = match.group(1)
                    unit = match.group(2) or ""
                else:  # Integer with unit e.g. 1 malam
                    raw_num = match.group(3)
                    unit = match.group(4) or ""

                clean_val = float(raw_num.replace(",", "."))

                # Identify matching candidate facts
                matching_fact_ids = []
                for f in allowed_facts:
                    # check level value
                    if abs(f.value.value - clean_val) < 0.05:
                        matching_fact_ids.append(f.fact_id)
                    # check comparison change_value
                    if f.comparison and f.comparison.change_value is not None:
                        if abs(abs(f.comparison.change_value) - clean_val) < 0.05:
                            matching_fact_ids.append(f.fact_id)
                        if f.comparison.previous_value is not None:
                            if abs(f.comparison.previous_value - clean_val) < 0.05:
                                matching_fact_ids.append(f.fact_id)

                claim_obj = Claim(
                    claim_id=f"claim_{narrative_id}_{claim_counter}",
                    narrative_id=narrative_id,
                    claim_text=match.group(0).strip(),
                    claim_type="numeric",
                    fact_refs=list(set(matching_fact_ids)),
                    extraction={
                        "raw_number": raw_num,
                        "numeric_value": clean_val,
                        "unit": unit,
                        "sentence": sent
                    }
                )
                claims.append(claim_obj)
                claim_counter += 1

            # 2. Directional claims
            for dir_match in direction_pattern.finditer(sent):
                dir_word = dir_match.group(0).lower()
                expected_dir = "decrease" if dir_word in ["turun", "penurunan", "lebih singkat", "lebih rendah"] else "increase"

                matching_dir_facts = []
                for f in allowed_facts:
                    if f.comparison and f.comparison.direction == expected_dir:
                        matching_dir_facts.append(f.fact_id)

                claims.append(Claim(
                    claim_id=f"claim_{narrative_id}_{claim_counter}",
                    narrative_id=narrative_id,
                    claim_text=dir_word,
                    claim_type="directional",
                    fact_refs=matching_dir_facts,
                    extraction={
                        "direction_word": dir_word,
                        "expected_direction": expected_dir,
                        "sentence": sent
                    }
                ))
                claim_counter += 1

        return claims
