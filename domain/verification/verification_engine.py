"""
Verification Engine and Quality Gate.
Compares claims against FactJSON and enforces strict factuality.
"""

from typing import List, Dict, Tuple
from datetime import datetime, timezone

from schemas.contracts import (
    Claim,
    FactJSON,
    SingleCheck,
    VerificationResult,
    NarrativeSection
)


class VerificationEngine:
    """
    Validates claims against FactJSON and controls repair for failed claims.
    """

    def verify_claims(self, claims: List[Claim], facts: List[FactJSON]) -> List[VerificationResult]:
        fact_dict: Dict[str, FactJSON] = {f.fact_id: f for f in facts}
        results: List[VerificationResult] = []

        for c_idx, claim in enumerate(claims):
            checks: List[SingleCheck] = []
            claim_type = claim.claim_type

            # Check 1: Evidence Support check
            if not claim.fact_refs:
                checks.append(SingleCheck(
                    check_type="support",
                    status="FAIL",
                    expected="At least 1 supporting fact",
                    observed=f"No matching fact for claim '{claim.claim_text}'",
                    evidence_fact_ids=[],
                    message=f"Klaim '{claim.claim_text}' tidak ditemukan dalam basis fakta terverifikasi (potensi halusinasi angka)."
                ))
            else:
                checks.append(SingleCheck(
                    check_type="support",
                    status="PASS",
                    expected="Supported fact",
                    observed=f"{len(claim.fact_refs)} supporting facts found",
                    evidence_fact_ids=claim.fact_refs,
                    message="Klaim terhubung dengan fakta terverifikasi."
                ))

                # Check 2: Value or Direction check
                if claim_type == "numeric":
                    claimed_val = claim.extraction.get("numeric_value")
                    matched_fact = fact_dict.get(claim.fact_refs[0])
                    if matched_fact and claimed_val is not None:
                        # Determine which field in the fact it matches
                        expected_val = matched_fact.value.value
                        if matched_fact.comparison:
                            if matched_fact.comparison.change_value is not None and abs(abs(matched_fact.comparison.change_value) - claimed_val) < 0.05:
                                expected_val = abs(matched_fact.comparison.change_value)
                            elif matched_fact.comparison.previous_value is not None and abs(matched_fact.comparison.previous_value - claimed_val) < 0.05:
                                expected_val = matched_fact.comparison.previous_value

                        diff = abs(expected_val - claimed_val)
                        if diff <= 0.05:
                            checks.append(SingleCheck(
                                check_type="value",
                                status="PASS",
                                expected=expected_val,
                                observed=claimed_val,
                                evidence_fact_ids=claim.fact_refs,
                                message=f"Nilai {claimed_val} cocok dengan fakta {matched_fact.fact_code} ({expected_val})."
                            ))
                        else:
                            checks.append(SingleCheck(
                                check_type="value",
                                status="FAIL",
                                expected=expected_val,
                                observed=claimed_val,
                                evidence_fact_ids=claim.fact_refs,
                                message=f"Nilai numerik {claimed_val} berbeda dari fakta {expected_val}."
                            ))

                elif claim_type == "directional":
                    expected_dir = claim.extraction.get("expected_direction")
                    matched_fact = fact_dict.get(claim.fact_refs[0])
                    if matched_fact and matched_fact.comparison:
                        actual_dir = matched_fact.comparison.direction
                        if actual_dir == expected_dir:
                            checks.append(SingleCheck(
                                check_type="direction",
                                status="PASS",
                                expected=actual_dir,
                                observed=expected_dir,
                                evidence_fact_ids=claim.fact_refs,
                                message=f"Arah perubahan '{claim.claim_text}' konsisten dengan fakta ({actual_dir})."
                            ))
                        else:
                            checks.append(SingleCheck(
                                check_type="direction",
                                status="FAIL",
                                expected=actual_dir,
                                observed=expected_dir,
                                evidence_fact_ids=claim.fact_refs,
                                message=f"Arah perubahan '{claim.claim_text}' bertentangan dengan fakta ({actual_dir})."
                            ))

            # Overall result for this claim
            overall_status = "PASS"
            if any(ch.status == "FAIL" for ch in checks):
                overall_status = "FAIL"
            elif any(ch.status == "REVIEW" for ch in checks):
                overall_status = "REVIEW"

            results.append(VerificationResult(
                verification_id=f"ver_{claim.claim_id}_{c_idx+1}",
                claim_id=claim.claim_id,
                result=overall_status,
                checks=checks,
                verified_at=datetime.now(timezone.utc).isoformat()
            ))

        return results

    def verify_section(
        self,
        section: NarrativeSection,
        claims: List[Claim],
        facts: List[FactJSON]
    ) -> Tuple[NarrativeSection, List[VerificationResult]]:
        section_results = self.verify_claims(claims, facts)
        section.claims = claims
        section.verification_results = section_results

        # Pass condition: no FAIL check
        has_failure = any(r.result == "FAIL" for r in section_results)
        section.verified = not has_failure

        return section, section_results
