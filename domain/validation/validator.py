"""
Schema and Value Validator for BPS Observations.
Ensures observation integrity, detects duplicates, and validates values against statistical domain rules.
"""

from typing import List, Dict, Any
from pydantic import BaseModel, Field
from schemas.contracts import CanonicalObservation


class ValidationError(BaseModel):
    observation_id: str
    field: str
    error_type: str
    message: str
    severity: str = "ERROR"  # "ERROR" or "WARNING"


class ValidationReport(BaseModel):
    is_valid: bool = True
    total_records: int = 0
    valid_records: int = 0
    invalid_records: int = 0
    warnings_count: int = 0
    errors: List[ValidationError] = Field(default_factory=list)
    summary: Dict[str, Any] = Field(default_factory=dict)


class ObservationValidator:
    """
    Validates canonical observations before repository storage.
    """

    def validate(self, observations: List[CanonicalObservation]) -> ValidationReport:
        report = ValidationReport()
        report.total_records = len(observations)

        seen_keys = set()
        valid_count = 0
        invalid_count = 0
        warning_count = 0

        for obs in observations:
            obs_errors: List[ValidationError] = []

            # 1. Primary key uniqueness check
            key = (obs.survey_id, obs.period_code, obs.indicator_code, obs.category_code, obs.subcategory_code or "")
            if key in seen_keys:
                obs_errors.append(ValidationError(
                    observation_id=obs.observation_id,
                    field="composite_key",
                    error_type="DUPLICATE_OBSERVATION",
                    message=f"Duplicate observation found for {key}",
                    severity="WARNING"
                ))
                warning_count += 1
            else:
                seen_keys.add(key)

            # 2. Value validation based on indicator
            if obs.indicator_code == "TPK":
                if obs.value < 0 or obs.value > 100:
                    obs_errors.append(ValidationError(
                        observation_id=obs.observation_id,
                        field="value",
                        error_type="OUT_OF_RANGE",
                        message=f"TPK value {obs.value}% is outside valid range [0, 100]",
                        severity="ERROR"
                    ))
                if obs.unit != "%":
                    obs_errors.append(ValidationError(
                        observation_id=obs.observation_id,
                        field="unit",
                        error_type="INVALID_UNIT",
                        message=f"TPK unit must be '%', got '{obs.unit}'",
                        severity="WARNING"
                    ))
            elif obs.indicator_code == "RLMT":
                if obs.value < 0 or obs.value > 60:
                    obs_errors.append(ValidationError(
                        observation_id=obs.observation_id,
                        field="value",
                        error_type="OUT_OF_RANGE",
                        message=f"RLMT value {obs.value} malam is outside realistic range [0, 60]",
                        severity="ERROR"
                    ))
                if obs.unit != "malam":
                    obs_errors.append(ValidationError(
                        observation_id=obs.observation_id,
                        field="unit",
                        error_type="INVALID_UNIT",
                        message=f"RLMT unit must be 'malam', got '{obs.unit}'",
                        severity="WARNING"
                    ))

            # 3. Provenance check
            if not obs.provenance or not obs.provenance.source_file or not obs.provenance.sheet_name:
                obs_errors.append(ValidationError(
                    observation_id=obs.observation_id,
                    field="provenance",
                    error_type="MISSING_PROVENANCE",
                    message="Observation must have source_file and sheet_name in provenance",
                    severity="ERROR"
                ))

            # Tally
            if any(e.severity == "ERROR" for e in obs_errors):
                invalid_count += 1
            else:
                valid_count += 1

            report.errors.extend(obs_errors)

        report.valid_records = valid_count
        report.invalid_records = invalid_count
        report.warnings_count = warning_count
        report.is_valid = (invalid_count == 0)

        report.summary = {
            "periods_detected": sorted(list(set(o.period_code for o in observations))),
            "indicators": sorted(list(set(o.indicator_code for o in observations))),
            "categories": sorted(list(set(o.category_code for o in observations))),
        }
        return report
