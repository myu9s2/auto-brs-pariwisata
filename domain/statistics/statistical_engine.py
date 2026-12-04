"""
Deterministic Statistical Engine for BPS Reports.
Calculates level values, MoM changes, YoY changes, and directional dynamics according to BPS standards.
"""

from typing import List, Dict, Any, Optional
from pydantic import BaseModel, Field

from schemas.contracts import CanonicalObservation


class StatItem(BaseModel):
    indicator_code: str
    category_code: str
    subcategory_code: str = "GABUNGAN"
    unit: str
    current_period: str
    current_value: float
    current_obs: CanonicalObservation
    # MoM
    mom_period: Optional[str] = None
    mom_previous_value: Optional[float] = None
    mom_change_value: Optional[float] = None
    mom_direction: Optional[str] = None  # "increase", "decrease", "unchanged"
    mom_change_type: Optional[str] = None  # "percentage_point" or "absolute"
    mom_obs: Optional[CanonicalObservation] = None
    # YoY
    yoy_period: Optional[str] = None
    yoy_previous_value: Optional[float] = None
    yoy_change_value: Optional[float] = None
    yoy_direction: Optional[str] = None
    yoy_change_type: Optional[str] = None
    yoy_obs: Optional[CanonicalObservation] = None


class StatisticalAnalysisResult(BaseModel):
    report_id: str
    target_period: str
    items: List[StatItem] = Field(default_factory=list)
    metadata: Dict[str, Any] = Field(default_factory=dict)


class StatisticalEngine:
    """
    Executes deterministic statistical calculations without any LLM involvement.
    """

    @staticmethod
    def _determine_direction(change: float, tolerance: float = 0.001) -> str:
        if change > tolerance:
            return "increase"
        elif change < -tolerance:
            return "decrease"
        return "unchanged"

    def analyze(
        self,
        report_id: str,
        target_period: str,
        comparison_datasets: Dict[str, List[CanonicalObservation]]
    ) -> StatisticalAnalysisResult:
        current_list = comparison_datasets.get("current", [])
        mom_list = comparison_datasets.get("mom", [])
        yoy_list = comparison_datasets.get("yoy", [])

        # Index by (indicator, category, subcategory)
        mom_map = {
            (o.indicator_code, o.category_code, o.subcategory_code or "GABUNGAN"): o
            for o in mom_list
        }
        yoy_map = {
            (o.indicator_code, o.category_code, o.subcategory_code or "GABUNGAN"): o
            for o in yoy_list
        }

        stat_items: List[StatItem] = []

        for curr in current_list:
            key = (curr.indicator_code, curr.category_code, curr.subcategory_code or "GABUNGAN")
            mom_obs = mom_map.get(key)
            yoy_obs = yoy_map.get(key)

            # Determine change type (percentage points for % indicators like TPK, absolute for nights like RLMT)
            change_type = "percentage_point" if curr.unit == "%" else "absolute"

            item = StatItem(
                indicator_code=curr.indicator_code,
                category_code=curr.category_code,
                subcategory_code=curr.subcategory_code or "GABUNGAN",
                unit=curr.unit,
                current_period=target_period,
                current_value=curr.value,
                current_obs=curr
            )

            # MoM calculations
            if mom_obs:
                item.mom_period = mom_obs.period_code
                item.mom_previous_value = mom_obs.value
                diff = round(curr.value - mom_obs.value, 2)
                item.mom_change_value = diff
                item.mom_direction = self._determine_direction(diff)
                item.mom_change_type = change_type
                item.mom_obs = mom_obs

            # YoY calculations
            if yoy_obs:
                item.yoy_period = yoy_obs.period_code
                item.yoy_previous_value = yoy_obs.value
                diff_yoy = round(curr.value - yoy_obs.value, 2)
                item.yoy_change_value = diff_yoy
                item.yoy_direction = self._determine_direction(diff_yoy)
                item.yoy_change_type = change_type
                item.yoy_obs = yoy_obs

            stat_items.append(item)

        return StatisticalAnalysisResult(
            report_id=report_id,
            target_period=target_period,
            items=stat_items,
            metadata={
                "current_count": len(current_list),
                "mom_matched": sum(1 for it in stat_items if it.mom_obs is not None),
                "yoy_matched": sum(1 for it in stat_items if it.yoy_obs is not None)
            }
        )
