"""
Report Orchestrator.
Coordinates the end-to-end pipeline from Excel ingestion to verified presentation generation.
"""

import os
from typing import Dict, Any, Optional, List
from datetime import datetime

from schemas.contracts import (
    CanonicalObservation,
    FactJSON,
    InsightObject,
    ContentPlan,
    NarrativeSection,
    VerifiedReportObject
)
from domain.ingestion.excel_parser import BPSExcelParser
from domain.validation.validator import ObservationValidator, ValidationReport
from domain.historical.repository import HistoricalRepository
from domain.statistics.statistical_engine import StatisticalEngine
from domain.facts.fact_builder import FactBuilder
from domain.insights.insight_engine import InsightEngine
from domain.planning.content_planner import ContentPlanner
from domain.nlg.nlg_adapter import NLGAdapter
from domain.verification.claim_extractor import ClaimExtractor
from domain.verification.verification_engine import VerificationEngine
from reporting.workspace.workspace_manager import ReportWorkspaceManager
from reporting.template_mapping.template_mapper import TemplateMapper
from reporting.export.presentation_adapter import PresentationAdapter
from reporting.export.google_sheets_adapter import GoogleSheetsAdapter
from domain.normalization.period_parser import get_period_label


class ReportOrchestrator:
    """
    Main orchestrator implementing the 8 processes defined in the SRS and DFD.
    """

    def __init__(
        self,
        db_path: str = "data/historical_repository.db",
        workspace_dir: str = "data/workspace",
        output_dir: str = "outputs",
        template_pptx: str = "BRS_Pariwisata_2026_07.pptx"
    ):
        self.excel_parser = BPSExcelParser()
        self.validator = ObservationValidator()
        self.repository = HistoricalRepository(db_path)
        self.statistical_engine = StatisticalEngine()
        self.fact_builder = FactBuilder()
        self.insight_engine = InsightEngine()
        self.content_planner = ContentPlanner()
        self.nlg_adapter = NLGAdapter()
        self.claim_extractor = ClaimExtractor()
        self.verification_engine = VerificationEngine()
        self.workspace_manager = ReportWorkspaceManager(workspace_dir)
        self.template_mapper = TemplateMapper()
        self.presentation_adapter = PresentationAdapter(template_pptx, output_dir)
        self.google_sheets_adapter = GoogleSheetsAdapter(output_dir)

    def ingest_and_sync(
        self,
        excel_path: str,
        specific_sheet: Optional[str] = None,
        original_filename: Optional[str] = None
    ) -> Dict[str, Any]:
        """
        Processes P1 (Ingestion & Validation) and P2 (Historical Data Management),
        and records the upload history.
        """
        observations = self.excel_parser.parse_workbook(excel_path, specific_sheet=specific_sheet)
        val_report = self.validator.validate(observations)

        if not val_report.is_valid:
            return {
                "success": False,
                "status": "VALIDATION_FAILED",
                "validation_report": val_report.model_dump()
            }

        detected_periods = sorted(list(set(o.period_code for o in observations)))
        latest_detected = detected_periods[-1] if detected_periods else None

        upserted_count = self.repository.upsert_observations(observations)
        available_periods = self.repository.list_periods()
        latest_period = available_periods[-1] if available_periods else latest_detected

        # Record into upload history
        try:
            file_size = os.path.getsize(excel_path) if os.path.exists(excel_path) else 0
            saved_fname = os.path.basename(excel_path)
            orig_fname = original_filename or saved_fname
            self.repository.record_upload(
                original_filename=orig_fname,
                saved_filename=saved_fname,
                saved_path=excel_path,
                file_size=file_size,
                detected_periods=detected_periods,
                upserted_count=upserted_count,
                status="SUCCESS"
            )
        except Exception as log_err:
            print(f"Warning: Failed to record upload history: {log_err}")

        return {
            "success": True,
            "status": "SYNCHRONIZED",
            "upserted_count": upserted_count,
            "validation_report": val_report.model_dump(),
            "detected_periods": detected_periods,
            "latest_period": latest_period,
            "available_periods": available_periods
        }

    def generate_report(
        self,
        target_period: str,
        report_id: Optional[str] = None,
        metadata: Optional[Dict[str, Any]] = None,
        narrative_mode: str = "default"
    ) -> VerifiedReportObject:
        """
        Executes P3 through P8 for the selected period.
        narrative_mode: 'default' (standar template BPS) atau 'best' (rekomendasi analitis terbaik)
        """
        if not report_id:
            now_str = datetime.now().strftime("%Y%m%d_%H%M%S")
            report_id = f"report_tpk_{target_period.replace('-', '_')}_{now_str}"

        period_label = get_period_label(target_period)
        meta = {
            "survey": "Tingkat Penghunian Kamar (TPK) Hotel",
            "period": target_period,
            "period_label": period_label,
            "title": f"Perkembangan Tingkat Penghunian Kamar Hotel di Kota Tasikmalaya, {period_label}",
            "release_no": "No. 19/09/3278/Th.XXIX",
            "release_date": f"1 {period_label.split()[0]} {period_label.split()[1]}",
            "region": "Kota Tasikmalaya",
            "head_name": "Agung Hartadi, S.ST.,M.E",
            "head_title": "Kepala BPS Kota Tasikmalaya",
            "phone": "(0265) 346022",
            "email": "bps3278@bps.go.id",
            "narrative_mode": narrative_mode
        }
        if metadata:
            meta.update(metadata)

        # 1. P2/P3: Retrieve comparison datasets and run Statistical Engine
        comp_data = self.repository.get_comparison_datasets(target_period)
        stat_result = self.statistical_engine.analyze(report_id, target_period, comp_data)

        # 2. P4: Fact Builder
        facts = self.fact_builder.build_facts(stat_result)

        # 3. P5: Insight Selection & Macro Content Planning
        insights = self.insight_engine.select_insights(report_id, facts)
        content_plan = self.content_planner.plan_content(report_id, facts, insights)

        # 4. P6: NLG Narrative Generation (default vs best)
        raw_sections = self.nlg_adapter.generate_narratives(
            content_plan,
            facts,
            region_name=meta["region"],
            narrative_mode=narrative_mode
        )

        # 5. P7: Claim Extraction, Factuality Verification & Quality Gate
        verified_sections: List[NarrativeSection] = []
        total_claims = 0
        passed_claims = 0
        failed_claims = 0

        for sec in raw_sections:
            claims = self.claim_extractor.extract_claims(sec.narrative_id, sec.text, facts)
            sec, ver_results = self.verification_engine.verify_section(sec, claims, facts)

            total_claims += len(claims)
            passed_claims += sum(1 for r in ver_results if r.result == "PASS")
            failed_claims += sum(1 for r in ver_results if r.result == "FAIL")

            verified_sections.append(sec)

        summary = {
            "total_claims": total_claims,
            "passed": passed_claims,
            "failed": failed_claims,
            "review_required": total_claims - passed_claims - failed_claims
        }

        report_status = "verified" if failed_claims == 0 else "review_required"

        verified_report = VerifiedReportObject(
            schema_version="1.0",
            report_id=report_id,
            report_version="v1.0",
            status=report_status,
            metadata=meta,
            facts=facts,
            insights=insights,
            content_plan=content_plan,
            sections=verified_sections,
            verification_summary=summary,
            template_context={
                "template_id": "BRS_TPK_TASIKMALAYA_V1",
                "template_version": "1.0"
            }
        )

        # 6. Save in Workspace
        self.workspace_manager.save_report(verified_report)

        # 7. Generate Presentation Output
        self.generate_presentation(report_id)

        return verified_report

    def generate_presentation(self, report_id: str) -> Dict[str, Any]:
        """
        Maps verified report object to PowerPoint template and exports PPTX and trend chart.
        """
        report = self.workspace_manager.get_report(report_id)
        if not report:
            raise ValueError(f"Report {report_id} not found.")

        # 1. Map to payload
        payload = self.template_mapper.map_to_presentation_payload(report)

        # 2. Generate chart
        period = report.metadata.get("period", "2026-07")
        chart_data = self.get_chart_data(end_period=period)
        chart_path = os.path.join(self.presentation_adapter.output_dir, f"chart_tpk_{period.replace('-', '_')}.png")
        if chart_data["labels"]:
            self.presentation_adapter.generate_chart(chart_data, chart_path)

        # 3. Populate presentation with native table and chart objects
        pptx_path = self.presentation_adapter.populate_presentation(payload, chart_img_path=chart_path)

        # 4. Generate Google Sheets Workbook (ready for Google Slides linking)
        sheets_path = self.google_sheets_adapter.export_workbook(report, chart_data)

        return {
            "report_id": report_id,
            "pptx_path": pptx_path,
            "sheets_path": sheets_path,
            "chart_path": chart_path if os.path.exists(chart_path) else None,
            "status": "PRESENTATION_GENERATED"
        }

    def get_chart_data(self, end_period: Optional[str] = None, limit: int = 13) -> Dict[str, Any]:
        """Build aligned TPK and RLMT series for workbook charts and infographics."""
        series_specs = {
            "tpk_total": ("TPK", "TOTAL", "GABUNGAN"),
            "tpk_bintang": ("TPK", "BINTANG", "GABUNGAN"),
            "tpk_nonbintang": ("TPK", "NONBINTANG", "GABUNGAN"),
            "rlmt_total": ("RLMT", "TOTAL", "GABUNGAN"),
            "rlmt_asing": ("RLMT", "TOTAL", "ASING"),
            "rlmt_indonesia": ("RLMT", "TOTAL", "NUSANTARA"),
            "rlmt_bintang": ("RLMT", "BINTANG", "GABUNGAN"),
            "rlmt_nonbintang": ("RLMT", "NONBINTANG", "GABUNGAN"),
        }
        series = {
            name: self.repository.get_time_series(
                indicator, category, subcategory, limit=limit, end_period=end_period
            )
            for name, (indicator, category, subcategory) in series_specs.items()
        }

        def aligned_values(series_name: str, periods: List[str]) -> List[Optional[float]]:
            by_period = {obs.period_code: obs.value for obs in series[series_name]}
            return [by_period.get(period) for period in periods]

        tpk_periods = [obs.period_code for obs in series["tpk_total"]]
        rlmt_periods = [obs.period_code for obs in series["rlmt_total"]]
        return {
            "labels": [obs.period_label for obs in series["tpk_total"]],
            "total": aligned_values("tpk_total", tpk_periods),
            "bintang": aligned_values("tpk_bintang", tpk_periods),
            "nonbintang": aligned_values("tpk_nonbintang", tpk_periods),
            "rlmt": {
                "labels": [obs.period_label for obs in series["rlmt_total"]],
                "asing": aligned_values("rlmt_asing", rlmt_periods),
                "indonesia": aligned_values("rlmt_indonesia", rlmt_periods),
                "bintang": aligned_values("rlmt_bintang", rlmt_periods),
                "nonbintang": aligned_values("rlmt_nonbintang", rlmt_periods),
            },
        }
