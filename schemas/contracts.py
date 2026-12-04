"""
Data schemas for the Automated Statistical Report Generation System (BPS).
Adheres strictly to Data Contract Specification v1.0.
"""

from typing import List, Optional, Literal, Dict, Any, Union
from pydantic import BaseModel, Field
from datetime import datetime, timezone


class ProvenanceItem(BaseModel):
    dataset_id: str
    source_file: str
    sheet_name: str
    source_cell: Optional[str] = None
    source_range: Optional[str] = None
    source_hash: Optional[str] = None


class CanonicalObservation(BaseModel):
    observation_id: str
    dataset_id: str
    survey_id: str = "TPK"
    period_code: str  # e.g., "2026-07"
    period_label: str  # e.g., "Juli 2026"
    indicator_code: str  # e.g., "TPK" or "RLMT"
    indicator_name: str  # e.g., "Tingkat Penghunian Kamar" or "Rata-rata Lama Menginap Tamu"
    category_code: str  # e.g., "BINTANG", "NONBINTANG", "TOTAL"
    subcategory_code: Optional[str] = None  # e.g., "ASING", "NUSANTARA", "GABUNGAN"
    value: float
    unit: str  # "%" or "malam"
    provenance: ProvenanceItem
    created_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))


class IndicatorRef(BaseModel):
    indicator_id: str
    code: str
    name: str
    category: Optional[str] = None
    subcategory: Optional[str] = None


class PeriodRef(BaseModel):
    code: str  # "YYYY-MM"
    label: str  # e.g. "Juli 2026"


class ValueRef(BaseModel):
    value: float
    unit: str


class ComparisonRef(BaseModel):
    period_code: Optional[str] = None
    period_label: Optional[str] = None
    previous_value: Optional[float] = None
    change_value: Optional[float] = None
    change_type: Optional[Literal["absolute", "relative_percent", "percentage_point"]] = None
    direction: Optional[Literal["increase", "decrease", "unchanged"]] = None


class CalculationRef(BaseModel):
    method: str
    formula_id: Optional[str] = None


class QualityRef(BaseModel):
    status: Literal["valid", "warning", "invalid"] = "valid"
    notes: List[str] = Field(default_factory=list)


class FactJSON(BaseModel):
    schema_version: str = "1.0"
    fact_id: str
    report_id: str
    fact_code: str  # e.g., "TPK_TOTAL_MOM", "TPK_BINTANG_LEVEL", etc.
    fact_type: Literal["level", "change", "comparison", "trend", "aggregate"]
    indicator: IndicatorRef
    period: PeriodRef
    value: ValueRef
    comparison: Optional[ComparisonRef] = None
    calculation: CalculationRef
    provenance: List[ProvenanceItem] = Field(default_factory=list)
    quality: QualityRef = Field(default_factory=QualityRef)
    created_at: str = Field(default_factory=lambda: datetime.utcnow().isoformat())


class RequiredClaim(BaseModel):
    fact_id: str
    claim_role: Literal["headline", "comparison", "explanation", "supporting"]


class GenerationConstraints(BaseModel):
    language: str = "id-ID"
    style: str = "official_statistical"
    max_sentences: Optional[int] = None
    must_include_values: List[str] = Field(default_factory=list)
    must_not_invent_values: bool = True


class ContentPlanSection(BaseModel):
    section_code: str
    section_title: str
    objective: str
    priority: Literal["high", "medium", "low"] = "medium"
    fact_refs: List[str] = Field(default_factory=list)
    insight_refs: List[str] = Field(default_factory=list)
    required_claims: List[RequiredClaim] = Field(default_factory=list)
    generation_constraints: GenerationConstraints = Field(default_factory=GenerationConstraints)


class ContentPlan(BaseModel):
    schema_version: str = "1.0"
    content_plan_id: str
    report_id: str
    sections: List[ContentPlanSection] = Field(default_factory=list)


class Claim(BaseModel):
    claim_id: str
    narrative_id: str
    claim_text: str
    claim_type: Literal["numeric", "directional", "comparative", "descriptive"]
    fact_refs: List[str] = Field(default_factory=list)
    extraction: Dict[str, Any] = Field(default_factory=dict)


class SingleCheck(BaseModel):
    check_type: Literal["value", "direction", "comparison_period", "unit", "support"]
    status: Literal["PASS", "FAIL", "REVIEW"]
    expected: Optional[Union[str, float]] = None
    observed: Optional[Union[str, float]] = None
    evidence_fact_ids: List[str] = Field(default_factory=list)
    message: str


class VerificationResult(BaseModel):
    verification_id: str
    claim_id: str
    result: Literal["PASS", "FAIL", "REVIEW"]
    checks: List[SingleCheck] = Field(default_factory=list)
    verified_at: str = Field(default_factory=lambda: datetime.utcnow().isoformat())


class NarrativeSection(BaseModel):
    narrative_id: str
    section_code: str
    title: str
    text: str
    bullets: Optional[List[str]] = None
    verified: bool = False
    claims: List[Claim] = Field(default_factory=list)
    verification_results: List[VerificationResult] = Field(default_factory=list)


class InsightObject(BaseModel):
    insight_id: str
    report_id: str
    insight_type: str
    title: str
    description: str
    priority: Literal["high", "medium", "low"] = "medium"
    fact_refs: List[str] = Field(default_factory=list)
    rationale: str
    selected: bool = True


class VerifiedReportObject(BaseModel):
    schema_version: str = "1.0"
    report_id: str
    report_version: str = "v1.0"
    status: Literal["draft", "verified", "review_required", "approved"] = "draft"
    metadata: Dict[str, Any] = Field(default_factory=dict)
    facts: List[FactJSON] = Field(default_factory=list)
    insights: List[InsightObject] = Field(default_factory=list)
    content_plan: Optional[ContentPlan] = None
    sections: List[NarrativeSection] = Field(default_factory=list)
    verification_summary: Dict[str, int] = Field(default_factory=dict)
    template_context: Dict[str, Any] = Field(default_factory=dict)
    created_at: str = Field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    updated_at: str = Field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
