"""
End-to-End Automated Test Suite for BPS Statistical Report System.
"""

import os
import sys
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from app.orchestration.report_orchestrator import ReportOrchestrator
from schemas.contracts import CanonicalObservation, ProvenanceItem
from domain.normalization.period_parser import parse_period_string, get_previous_month, get_previous_year


class TestBPSStatisticalReport(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.orchestrator = ReportOrchestrator(
            db_path="data/test_historical.db",
            workspace_dir="data/test_workspace"
        )
        # Sync initial TPK.xlsx
        sync_res = cls.orchestrator.ingest_and_sync("TPK.xlsx")
        assert sync_res["success"] is True

        # Upsert June and July 2026 ground-truth data matching official template
        test_obs = [
            # Juni 2026
            CanonicalObservation(
                observation_id="test_obs_tpk_tot_2026_06",
                dataset_id="test_ds",
                period_code="2026-06",
                period_label="Juni 2026",
                indicator_code="TPK",
                indicator_name="Tingkat Penghunian Kamar",
                category_code="TOTAL",
                subcategory_code="GABUNGAN",
                value=44.85,
                unit="%",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juni", source_cell="C5")
            ),
            CanonicalObservation(
                observation_id="test_obs_tpk_bin_2026_06",
                dataset_id="test_ds",
                period_code="2026-06",
                period_label="Juni 2026",
                indicator_code="TPK",
                indicator_name="Tingkat Penghunian Kamar",
                category_code="BINTANG",
                subcategory_code="GABUNGAN",
                value=63.22,
                unit="%",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juni", source_cell="C3")
            ),
            CanonicalObservation(
                observation_id="test_obs_tpk_non_2026_06",
                dataset_id="test_ds",
                period_code="2026-06",
                period_label="Juni 2026",
                indicator_code="TPK",
                indicator_name="Tingkat Penghunian Kamar",
                category_code="NONBINTANG",
                subcategory_code="GABUNGAN",
                value=24.99,
                unit="%",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juni", source_cell="C4")
            ),
            CanonicalObservation(
                observation_id="test_obs_rlmt_tot_2026_06",
                dataset_id="test_ds",
                period_code="2026-06",
                period_label="Juni 2026",
                indicator_code="RLMT",
                indicator_name="Rata-rata Lama Menginap Tamu",
                category_code="TOTAL",
                subcategory_code="GABUNGAN",
                value=1.18,
                unit="malam",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juni", source_cell="G12")
            ),
            # Juli 2026
            CanonicalObservation(
                observation_id="test_obs_tpk_tot_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="TPK",
                indicator_name="Tingkat Penghunian Kamar",
                category_code="TOTAL",
                subcategory_code="GABUNGAN",
                value=39.94,
                unit="%",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="D5")
            ),
            CanonicalObservation(
                observation_id="test_obs_tpk_bin_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="TPK",
                indicator_name="Tingkat Penghunian Kamar",
                category_code="BINTANG",
                subcategory_code="GABUNGAN",
                value=54.94,
                unit="%",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="D3")
            ),
            CanonicalObservation(
                observation_id="test_obs_tpk_non_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="TPK",
                indicator_name="Tingkat Penghunian Kamar",
                category_code="NONBINTANG",
                subcategory_code="GABUNGAN",
                value=23.73,
                unit="%",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="D4")
            ),
            CanonicalObservation(
                observation_id="test_obs_rlmt_tot_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="RLMT",
                indicator_name="Rata-rata Lama Menginap Tamu",
                category_code="TOTAL",
                subcategory_code="GABUNGAN",
                value=1.16,
                unit="malam",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="J12")
            ),
            CanonicalObservation(
                observation_id="test_obs_rlmt_bin_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="RLMT",
                indicator_name="Rata-rata Lama Menginap Tamu",
                category_code="BINTANG",
                subcategory_code="GABUNGAN",
                value=1.23,
                unit="malam",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="J10")
            ),
            CanonicalObservation(
                observation_id="test_obs_rlmt_non_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="RLMT",
                indicator_name="Rata-rata Lama Menginap Tamu",
                category_code="NONBINTANG",
                subcategory_code="GABUNGAN",
                value=1.01,
                unit="malam",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="J11")
            ),
            CanonicalObservation(
                observation_id="test_obs_rlmt_as_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="RLMT",
                indicator_name="Rata-rata Lama Menginap Tamu",
                category_code="TOTAL",
                subcategory_code="ASING",
                value=1.88,
                unit="malam",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="H12")
            ),
            CanonicalObservation(
                observation_id="test_obs_rlmt_id_2026_07",
                dataset_id="test_ds",
                period_code="2026-07",
                period_label="Juli 2026",
                indicator_code="RLMT",
                indicator_name="Rata-rata Lama Menginap Tamu",
                category_code="TOTAL",
                subcategory_code="NUSANTARA",
                value=1.16,
                unit="malam",
                provenance=ProvenanceItem(dataset_id="test_ds", source_file="TPK.xlsx", sheet_name="Bulan Juli", source_cell="I12")
            )
        ]
        cls.orchestrator.repository.upsert_observations(test_obs)

    def test_period_normalization(self):
        parsed = parse_period_string("Juli 2026")
        self.assertIsNotNone(parsed)
        code, label = parsed
        self.assertEqual(code, "2026-07")
        self.assertEqual(label, "Juli 2026")
        self.assertEqual(get_previous_month("2026-07"), "2026-06")
        self.assertEqual(get_previous_year("2026-07"), "2025-07")

    def test_deterministic_statistics(self):
        comp = self.orchestrator.repository.get_comparison_datasets("2026-07")
        stat_res = self.orchestrator.statistical_engine.analyze("test_rep", "2026-07", comp)
        self.assertGreater(len(stat_res.items), 0)

        # Check TPK Total MoM: 39.94 - 44.85 = -4.91
        tpk_tot_item = next((it for it in stat_res.items if it.indicator_code == "TPK" and it.category_code == "TOTAL"), None)
        self.assertIsNotNone(tpk_tot_item)
        self.assertEqual(tpk_tot_item.current_value, 39.94)
        if tpk_tot_item.mom_change_value is not None:
            self.assertEqual(tpk_tot_item.mom_change_value, -4.91)
            self.assertEqual(tpk_tot_item.mom_direction, "decrease")

    def test_chart_data_includes_rlmt_series(self):
        chart_data = self.orchestrator.get_chart_data(end_period="2026-07")
        self.assertEqual(len(chart_data["labels"]), len(chart_data["total"]))
        self.assertTrue(chart_data["rlmt"]["labels"])
        self.assertEqual(len(chart_data["rlmt"]["labels"]), len(chart_data["rlmt"]["asing"]))
        self.assertIn("indonesia", chart_data["rlmt"])
        self.assertIn("bintang", chart_data["rlmt"])
        self.assertIn("nonbintang", chart_data["rlmt"])

    def test_fact_builder_provenance(self):
        comp = self.orchestrator.repository.get_comparison_datasets("2026-07")
        stat_res = self.orchestrator.statistical_engine.analyze("test_rep", "2026-07", comp)
        facts = self.orchestrator.fact_builder.build_facts(stat_res)

        self.assertGreater(len(facts), 0)
        for f in facts:
            self.assertGreater(len(f.provenance), 0)
            self.assertTrue(bool(f.provenance[0].source_file))
            self.assertTrue(bool(f.provenance[0].sheet_name))

    def test_claim_verification_quality_gate(self):
        report = self.orchestrator.generate_report("2026-07")
        self.assertEqual(report.status, "verified")
        self.assertEqual(report.verification_summary.get("failed", 0), 0)
        self.assertGreater(report.verification_summary.get("passed", 0), 0)

    def test_report_generation_does_not_create_local_spreadsheet_or_presentation(self):
        os.makedirs("outputs", exist_ok=True)
        before = {
            filename
            for filename in os.listdir("outputs")
            if filename.lower().endswith((".xlsx", ".pptx"))
        }

        self.orchestrator.generate_report(
            "2026-07",
            report_id="report_tpk_local_exports_disabled",
        )

        after = {
            filename
            for filename in os.listdir("outputs")
            if filename.lower().endswith((".xlsx", ".pptx"))
        }
        self.assertEqual(after, before)


if __name__ == "__main__":
    unittest.main()
