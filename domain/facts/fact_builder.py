"""
Fact Builder Module.
Constructs compliant FactJSON objects from Statistical Analysis Results with strict provenance.
"""

from typing import List
from datetime import datetime, timezone

from schemas.contracts import (
    FactJSON,
    IndicatorRef,
    PeriodRef,
    ValueRef,
    ComparisonRef,
    CalculationRef,
    QualityRef,
    ProvenanceItem
)
from domain.statistics.statistical_engine import StatisticalAnalysisResult, StatItem
from domain.normalization.period_parser import get_period_label


class FactBuilder:
    """
    Builds standardized FactJSON objects conforming to the Data Contract Specification.
    """

    def build_facts(self, stat_result: StatisticalAnalysisResult) -> List[FactJSON]:
        facts: List[FactJSON] = []
        report_id = stat_result.report_id
        period_code = stat_result.target_period
        period_label = get_period_label(period_code)

        for item in stat_result.items:
            base_code = f"{item.indicator_code}_{item.category_code}"
            if item.subcategory_code and item.subcategory_code != "GABUNGAN":
                base_code += f"_{item.subcategory_code}"

            # 1. Level Fact
            level_fact_id = f"fact_{report_id}_{base_code}_level".lower()
            facts.append(FactJSON(
                schema_version="1.0",
                fact_id=level_fact_id,
                report_id=report_id,
                fact_code=f"{base_code}_LEVEL",
                fact_type="level",
                indicator=IndicatorRef(
                    indicator_id=item.indicator_code,
                    code=f"{item.indicator_code}_{item.category_code}",
                    name=item.current_obs.indicator_name,
                    category=item.category_code,
                    subcategory=item.subcategory_code
                ),
                period=PeriodRef(code=period_code, label=period_label),
                value=ValueRef(value=item.current_value, unit=item.unit),
                calculation=CalculationRef(method="observed value", formula_id="RAW_OBSERVATION"),
                provenance=[item.current_obs.provenance],
                quality=QualityRef(status="valid"),
                created_at=datetime.now(timezone.utc).isoformat()
            ))

            # 2. MoM Fact (if comparison available)
            if item.mom_change_value is not None and item.mom_period:
                mom_fact_id = f"fact_{report_id}_{base_code}_mom".lower()
                mom_label = get_period_label(item.mom_period)
                formula_id = "ABS_CHANGE_PP" if item.unit == "%" else "ABS_CHANGE_DIFF"

                prov_list = [item.current_obs.provenance]
                if item.mom_obs:
                    prov_list.append(item.mom_obs.provenance)

                facts.append(FactJSON(
                    schema_version="1.0",
                    fact_id=mom_fact_id,
                    report_id=report_id,
                    fact_code=f"{base_code}_MOM",
                    fact_type="change",
                    indicator=IndicatorRef(
                        indicator_id=item.indicator_code,
                        code=f"{item.indicator_code}_{item.category_code}",
                        name=item.current_obs.indicator_name,
                        category=item.category_code,
                        subcategory=item.subcategory_code
                    ),
                    period=PeriodRef(code=period_code, label=period_label),
                    value=ValueRef(value=item.current_value, unit=item.unit),
                    comparison=ComparisonRef(
                        period_code=item.mom_period,
                        period_label=mom_label,
                        previous_value=item.mom_previous_value,
                        change_value=item.mom_change_value,
                        change_type=item.mom_change_type,  # percentage_point or absolute
                        direction=item.mom_direction
                    ),
                    calculation=CalculationRef(
                        method="current_value - previous_value",
                        formula_id=formula_id
                    ),
                    provenance=prov_list,
                    quality=QualityRef(status="valid"),
                    created_at=datetime.now(timezone.utc).isoformat()
                ))

            # 3. YoY Fact (if comparison available)
            if item.yoy_change_value is not None and item.yoy_period:
                yoy_fact_id = f"fact_{report_id}_{base_code}_yoy".lower()
                yoy_label = get_period_label(item.yoy_period)
                formula_id = "ABS_CHANGE_PP" if item.unit == "%" else "ABS_CHANGE_DIFF"

                prov_list = [item.current_obs.provenance]
                if item.yoy_obs:
                    prov_list.append(item.yoy_obs.provenance)

                facts.append(FactJSON(
                    schema_version="1.0",
                    fact_id=yoy_fact_id,
                    report_id=report_id,
                    fact_code=f"{base_code}_YOY",
                    fact_type="change",
                    indicator=IndicatorRef(
                        indicator_id=item.indicator_code,
                        code=f"{item.indicator_code}_{item.category_code}",
                        name=item.current_obs.indicator_name,
                        category=item.category_code,
                        subcategory=item.subcategory_code
                    ),
                    period=PeriodRef(code=period_code, label=period_label),
                    value=ValueRef(value=item.current_value, unit=item.unit),
                    comparison=ComparisonRef(
                        period_code=item.yoy_period,
                        period_label=yoy_label,
                        previous_value=item.yoy_previous_value,
                        change_value=item.yoy_change_value,
                        change_type=item.yoy_change_type,
                        direction=item.yoy_direction
                    ),
                    calculation=CalculationRef(
                        method="current_value - previous_year_value",
                        formula_id=formula_id
                    ),
                    provenance=prov_list,
                    quality=QualityRef(status="valid"),
                    created_at=datetime.now(timezone.utc).isoformat()
                ))

        return facts
