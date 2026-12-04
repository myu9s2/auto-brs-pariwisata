"""
Unit test for Google Sheets Adapter and Multi-Period Monthly Generation.
"""

import unittest
import os
import sys
import openpyxl
from copy import deepcopy
from types import ModuleType
from types import SimpleNamespace
from unittest.mock import patch

from domain.historical.repository import HistoricalRepository
from domain.statistics.statistical_engine import StatisticalEngine
from domain.facts.fact_builder import FactBuilder
from domain.insights.insight_engine import InsightEngine
from domain.planning.content_planner import ContentPlanner
from domain.nlg.nlg_adapter import NLGAdapter
from domain.verification.claim_extractor import ClaimExtractor
from domain.verification.verification_engine import VerificationEngine
from schemas.contracts import VerifiedReportObject
from reporting.export.google_sheets_adapter import GoogleSheetsAdapter


class TestGoogleSheetsAndMultiPeriod(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.db_path = "data/historical_repository.db"
        cls.repo = HistoricalRepository(cls.db_path)
        cls.output_dir = "outputs"
        cls.sheets_adapter = GoogleSheetsAdapter(cls.output_dir)

    def test_summary_bullets_are_not_numbered(self):
        self.assertEqual(
            self.sheets_adapter._clean_executive_bullets([
                "1. First point",
                "• 2) Second point",
                "- Third point",
                "Fourth point",
            ]),
            ["First point", "Second point", "Third point", "Fourth point"],
        )

    def test_infographic_trend_markers_follow_change_direction(self):
        self.assertEqual(self.sheets_adapter._trend_marker(0.25), ("▲", "008000"))
        self.assertEqual(self.sheets_adapter._trend_marker(-0.25), ("▼", "FF0000"))
        self.assertEqual(self.sheets_adapter._trend_marker(0), ("—", "808080"))
        self.assertEqual(self.sheets_adapter._trend_marker(None), ("-", "808080"))

    def test_export_google_sheets_structure(self):
        target_period = "2026-07"
        report_id = "test_sheets_2026_07"

        # Build verified report
        comp = self.repo.get_comparison_datasets(target_period)
        stat = StatisticalEngine().analyze(report_id, target_period, comp)
        facts = FactBuilder().build_facts(stat)
        insights = InsightEngine().select_insights(report_id, facts)
        plan = ContentPlanner().plan_content(report_id, facts, insights)
        sections = NLGAdapter().generate_narratives(plan, facts)

        verified_sections = []
        for sec in sections:
            claims = ClaimExtractor().extract_claims(sec.narrative_id, sec.text, facts)
            sec, _ = VerificationEngine().verify_section(sec, claims, facts)
            verified_sections.append(sec)

        report = VerifiedReportObject(
            schema_version="1.0",
            report_id=report_id,
            report_version="v1.0",
            status="verified",
            metadata={
                "period": target_period,
                "period_label": "Juli 2026",
                "title": "Perkembangan Tingkat Penghunian Kamar Hotel di Kota Tasikmalaya, Juli 2026",
                "release_no": "No. 19/09/3278/Th.XXIX",
                "release_date": "1 September 2026",
                "region": "Kota Tasikmalaya"
            },
            facts=facts,
            insights=insights,
            content_plan=plan,
            sections=verified_sections,
            verification_summary={"total_claims": 64, "passed": 64, "failed": 0, "review_required": 0}
        )

        ts_total = self.repo.get_time_series("TPK", "TOTAL", "GABUNGAN", limit=13)
        ts_bin = self.repo.get_time_series("TPK", "BINTANG", "GABUNGAN", limit=13)
        ts_non = self.repo.get_time_series("TPK", "NONBINTANG", "GABUNGAN", limit=13)
        ts_data = {
            "labels": [o.period_label for o in ts_total],
            "total": [o.value for o in ts_total],
            "bintang": [o.value for o in ts_bin],
            "nonbintang": [o.value for o in ts_non],
            "rlmt": {
                "labels": ["Mei 2026", "Juni 2026", "Juli 2026"],
                "asing": [1.71, 2.18, 1.88],
                "indonesia": [1.08, 1.18, 1.16],
                "bintang": [1.32, 1.44, 1.23],
                "nonbintang": [0.98, 1.02, 1.01],
            },
        }

        out_path = self.sheets_adapter.export_workbook(report, ts_data, filename="test_google_sheets.xlsx")
        self.assertTrue(os.path.exists(out_path))

        wb = openpyxl.load_workbook(out_path)
        expected_sheets = [
            "Slide_1_Cover", "Slide_2_Ringkasan", "Slide_3_TPK",
            "Slide_4_Tabel", "Slide_5_Infografis", "Slide_6_Tambahan",
            "Slide_7_Penutup",
        ]
        self.assertEqual(wb.sheetnames, expected_sheets)

        # Check Cover
        ws_cov = wb["Slide_1_Cover"]
        self.assertIn("Kota Tasikmalaya", str(ws_cov["B3"].value))
        self.assertTrue(len(str(ws_cov["B9"].value)) > 20)

        # All executive summary points are kept together in a single cell.
        ws_summary = wb["Slide_2_Ringkasan"]
        summary_text = ws_summary["B4"].value
        self.assertTrue(summary_text)
        self.assertEqual(ws_summary.max_row, 4)
        self.assertEqual(ws_summary["A4"].value, "Poin Ringkasan")
        executive_section = next(section for section in verified_sections if section.section_code == "EXECUTIVE_BULLETS")
        self.assertEqual(len(summary_text.splitlines()), len(executive_section.bullets))
        for line in summary_text.splitlines():
            self.assertTrue(line.strip())
            self.assertNotRegex(line, r"^\d+[.)]\s")

        # TPK narrative and two monthly charts share slide 3.
        ws_tpk = wb["Slide_3_TPK"]
        self.assertTrue(len(str(ws_tpk["A4"].value)) > 50)
        self.assertIn(f"{ts_data['labels'][0]} - {ts_data['labels'][-1]} (Persen)", ws_tpk["A10"].value)
        self.assertIn(f"{ts_data['labels'][0]} - {ts_data['labels'][-1]} (Persen)", ws_tpk["D10"].value)
        self.assertEqual(ws_tpk["B11"].value, "TPK Hotel Gabungan (%)")
        self.assertEqual(ws_tpk["E11"].value, "TPK Hotel Bintang (%)")
        self.assertEqual(ws_tpk["A12"].value, ts_data["labels"][0])
        self.assertEqual(ws_tpk["B12"].value, ts_data["total"][0])
        self.assertEqual(ws_tpk["A24"].value, ts_data["labels"][-1])
        self.assertEqual(ws_tpk["B24"].value, ts_data["total"][-1])
        self.assertEqual(ws_tpk["C24"].value, f"{ts_data['total'][-1]:.2f}".replace(".", ",") + "%")
        self.assertEqual(ws_tpk["E24"].value, ts_data["bintang"][-1])
        self.assertEqual(ws_tpk["G11"].value, "TPK Hotel Nonbintang (%)")
        self.assertEqual(ws_tpk["G12"].value, ts_data["nonbintang"][0])
        self.assertEqual(ws_tpk["G24"].value, ts_data["nonbintang"][-1])
        self.assertEqual(ws_tpk.max_row, 24)
        self.assertEqual(len(ws_tpk._charts), 2)
        chart_titles = [chart.title.tx.rich.p[0].r[0].t for chart in ws_tpk._charts]
        self.assertEqual(chart_titles, [ws_tpk["A10"].value, ws_tpk["D10"].value])
        self.assertEqual([chart.anchor._from.col for chart in ws_tpk._charts], [7, 7])
        self.assertEqual([chart.anchor._from.row for chart in ws_tpk._charts], [2, 23])
        self.assertEqual(len(ws_tpk._charts[0].series), 3)
        self.assertEqual(len(ws_tpk._charts[1].series), 1)
        self.assertEqual(ws_tpk._charts[0].legend.position, "b")
        self.assertIsNone(ws_tpk._charts[1].legend)
        for chart in ws_tpk._charts:
            for series in chart.series:
                self.assertEqual(series.marker.symbol, "circle")
                self.assertEqual(series.marker.size, 7)
                self.assertTrue(series.dLbls.showVal)
                self.assertEqual(series.dLbls.dLblPos, "t")
        self.assertIn("$B$12:$B$24", ws_tpk._charts[0].series[0].val.numRef.f)
        self.assertIn("$E$12:$E$24", ws_tpk._charts[0].series[1].val.numRef.f)
        self.assertIn("$G$12:$G$24", ws_tpk._charts[0].series[2].val.numRef.f)
        self.assertIn("$E$12:$E$24", ws_tpk._charts[1].series[0].val.numRef.f)
        self.assertGreater(
            ws_tpk._charts[0].y_axis.scaling.max,
            max(ts_data["total"] + ts_data["bintang"] + ts_data["nonbintang"]) * 1.15,
        )
        self.assertGreater(
            ws_tpk._charts[1].y_axis.scaling.max,
            max(ts_data["bintang"]),
        )
        bintang_series = [ws_tpk._charts[0].series[1], ws_tpk._charts[1].series[0]]
        for series in bintang_series:
            self.assertEqual(
                series.graphicalProperties.line.solidFill.srgbClr,
                "FF0000",
            )
            self.assertEqual(
                series.marker.graphicalProperties.solidFill.srgbClr,
                "FF0000",
            )


        # All slide 4 tables and the two RLMT paragraphs are on a single sheet.
        ws_slide4 = wb["Slide_4_Tabel"]
        self.assertEqual(ws_slide4["G3"].value, "Juli 2025 - Juli 2026")
        self.assertEqual(ws_slide4["E4"].value, "Perubahan Juli 2026 terhadap Juli 2025 (poin)")
        self.assertEqual(ws_slide4["F4"].value, "Perubahan Juli 2026 terhadap Juni 2026 (poin)")
        self.assertEqual(ws_slide4["E10"].value, "Perubahan YoY")
        self.assertEqual(ws_slide4["F10"].value, "Perubahan MoM")
        self.assertEqual(ws_slide4["A23"].value, "Hotel Bintang - Tamu Asing")
        self.assertEqual(ws_slide4["A24"].value, "Hotel Bintang - Tamu Indonesia")
        self.assertEqual(ws_slide4["A25"].value, "Hotel Nonbintang - Tamu Asing")
        self.assertEqual(ws_slide4["A26"].value, "Hotel Nonbintang - Tamu Indonesia")
        self.assertGreater(len(str(ws_slide4["A29"].value)), 50)
        self.assertGreater(len(str(ws_slide4["A30"].value)), 50)
        self.assertNotEqual(ws_slide4["A29"].value, ws_slide4["A30"].value)

        report_with_missing_values = deepcopy(report)
        report_with_missing_values.facts = [
            fact for fact in report_with_missing_values.facts
            if fact.fact_code not in {"TPK_BINTANG_YOY", "TPK_TOTAL_MOM"}
        ]
        time_series_with_missing_values = deepcopy(ts_data)
        time_series_with_missing_values["nonbintang"][0] = None
        time_series_with_missing_values["rlmt"]["asing"][0] = None
        missing_value_workbook = self.sheets_adapter._create_workbook(
            report_with_missing_values,
            time_series_with_missing_values,
        )
        self.assertEqual(missing_value_workbook["Slide_3_TPK"]["G12"].value, "-")
        self.assertEqual(missing_value_workbook["Slide_4_Tabel"]["B5"].value, "-")
        self.assertEqual(missing_value_workbook["Slide_5_Infografis"]["C4"].value, "-")
        self.assertEqual(missing_value_workbook["Slide_5_Infografis"]["G4"].value, "-")
        self.assertEqual(missing_value_workbook["Slide_5_Infografis"]["B15"].value, "-")

        # Infographic indicators, RLMT trend data, and charts share slide 5.
        ws_infographic = wb["Slide_5_Infografis"]
        self.assertEqual(
            [ws_infographic.cell(row=row, column=1).value for row in range(4, 8)],
            ["TPK Hotel Gabungan/Total", "TPK Hotel Bintang", "RLMT Total", "RLMT Hotel Bintang"],
        )
        self.assertEqual(ws_infographic["E4"].value, 39.94)
        self.assertEqual(ws_infographic["F4"].value, -4.91)
        self.assertEqual(ws_infographic["G4"].value, "▼")
        self.assertEqual(ws_infographic["G4"].font.color.rgb, "00FF0000")
        self.assertEqual(ws_infographic["G5"].value, "▼")
        self.assertEqual(ws_infographic["G6"].value, "▼")
        self.assertEqual(ws_infographic["G7"].value, "▼")
        self.assertEqual(ws_infographic["B15"].value, 1.71)
        self.assertEqual(ws_infographic["C17"].value, 1.16)
        self.assertEqual(len(ws_infographic._charts), 2)
        for chart in ws_infographic._charts:
            for series in chart.series:
                self.assertEqual(series.marker.symbol, "circle")
                self.assertEqual(series.marker.size, 7)
                self.assertTrue(series.dLbls.showVal)
                self.assertEqual(series.dLbls.dLblPos, "t")
            self.assertGreater(
                chart.y_axis.scaling.max,
                max(
                    value
                    for key in (("asing", "indonesia") if chart is ws_infographic._charts[0] else ("bintang", "nonbintang"))
                    for value in ts_data["rlmt"][key]
                ),
            )

    def test_google_sync_creates_seven_slide_sheets_and_charts(self):
        class FakeWorksheet:
            def __init__(self, title, worksheet_id):
                self.title = title
                self.id = worksheet_id
                self.values = []

            def update_title(self, title):
                self.title = title

            def resize(self, rows, cols):
                pass

            def clear(self):
                self.values = []

            def update(self, values, range_name):
                self.values = values

        class FakeSpreadsheet:
            def __init__(self):
                self.id = "spreadsheet-id"
                self.url = "https://example.test/spreadsheet"
                self.title = "BRS"
                self._worksheets = [
                    FakeWorksheet("Sheet1", 1),
                    FakeWorksheet("Cover_Ringkasan", 2),
                    FakeWorksheet("TPK_Hotel", 3),
                    FakeWorksheet("RLMT_Hotel", 4),
                    FakeWorksheet("Data_Grafik_Tren", 5),
                    FakeWorksheet("Data_Grafik_RLMT", 6),
                    FakeWorksheet("Kamus_Link_Slide", 7),
                ]
                self.next_id = 8
                self.requests = []

            def worksheets(self):
                return self._worksheets

            def add_worksheet(self, title, rows, cols):
                worksheet = FakeWorksheet(title, self.next_id)
                self.next_id += 1
                self._worksheets.append(worksheet)
                return worksheet

            def del_worksheet(self, worksheet):
                self._worksheets.remove(worksheet)

            def fetch_sheet_metadata(self):
                return {
                    "sheets": [
                        {"properties": {"sheetId": worksheet.id}, "merges": [], "charts": []}
                        for worksheet in self._worksheets
                    ]
                }

            def batch_update(self, payload):
                self.requests.extend(payload["requests"])

        spreadsheet = FakeSpreadsheet()
        client = SimpleNamespace(open_by_key=lambda _: spreadsheet)
        fake_gspread = ModuleType("gspread")
        fake_gspread.authorize = lambda _: client
        fake_service_account = ModuleType("google.oauth2.service_account")
        fake_service_account.Credentials = SimpleNamespace(
            from_service_account_file=lambda *args, **kwargs: object()
        )
        report = SimpleNamespace(
            metadata={"period": "2026-07", "period_label": "Juli 2026"},
            facts=[],
            sections=[],
        )
        ts_data = {
            "labels": ["Mei 2026", "Juni 2026", "Juli 2026"],
            "total": [41.2, 45.1, 49.0],
            "bintang": [50.0, 52.0, 54.0],
            "nonbintang": [30.0, 32.0, 34.0],
            "rlmt": {
                "labels": ["Mei 2026", "Juni 2026", "Juli 2026"],
                "asing": [1.71, 2.18, 1.88],
                "indonesia": [1.08, 1.18, 1.16],
                "bintang": [1.32, 1.44, 1.23],
                "nonbintang": [0.98, 1.02, 1.01],
            },
        }

        with patch.dict(sys.modules, {
            "gspread": fake_gspread,
            "google.oauth2.service_account": fake_service_account,
        }):
            result = self.sheets_adapter.sync_to_google_drive(
                report, ts_data, "credentials.json", spreadsheet_id="spreadsheet-id"
            )

        self.assertTrue(result["success"], result.get("error"))
        self.assertEqual(result["sheets_updated"], [
            "Slide_1_Cover", "Slide_2_Ringkasan", "Slide_3_TPK",
            "Slide_4_Tabel", "Slide_5_Infografis", "Slide_6_Tambahan",
            "Slide_7_Penutup",
        ])
        self.assertEqual(
            [worksheet.title for worksheet in spreadsheet.worksheets()],
            result["sheets_updated"],
        )
        charts = [request["addChart"]["chart"] for request in spreadsheet.requests if "addChart" in request]
        self.assertEqual(len(charts), 4)
        self.assertIn("Tingkat Penghunian Kamar Hotel Gabungan Mei 2026 - Juli 2026", charts[0]["spec"]["title"])
        self.assertIn("Tingkat Penghunian Kamar Hotel Bintang Mei 2026 - Juli 2026", charts[1]["spec"]["title"])
        self.assertEqual(len(charts[0]["spec"]["basicChart"]["series"]), 3)
        self.assertEqual(len(charts[1]["spec"]["basicChart"]["series"]), 1)
        self.assertEqual(charts[0]["spec"]["basicChart"]["legendPosition"], "BOTTOM_LEGEND")
        for chart in charts:
            for series in chart["spec"]["basicChart"]["series"]:
                self.assertEqual(series["pointStyle"], {"size": 8, "shape": "CIRCLE"})
                self.assertEqual(series["dataLabel"], {"type": "DATA", "placement": "ABOVE"})
            self.assertIn(
                "viewWindowOptions",
                chart["spec"]["basicChart"]["axis"][0],
            )
            self.assertGreater(
                chart["spec"]["basicChart"]["axis"][0]["viewWindowOptions"]["viewWindowMax"],
                chart["spec"]["basicChart"]["axis"][0]["viewWindowOptions"]["viewWindowMin"],
            )
        self.assertEqual(
            charts[0]["spec"]["basicChart"]["series"][1]["color"],
            {"red": 1.0, "green": 0.0, "blue": 0.0},
        )
        self.assertEqual(
            charts[1]["spec"]["basicChart"]["series"][0]["color"],
            {"red": 1.0, "green": 0.0, "blue": 0.0},
        )
        chart_y_maxima = [
            chart["spec"]["basicChart"]["axis"][0]["viewWindowOptions"]["viewWindowMax"]
            for chart in charts
        ]
        self.assertGreater(chart_y_maxima[0], max(ts_data["total"] + ts_data["bintang"] + ts_data["nonbintang"]))
        self.assertGreater(chart_y_maxima[1], max(ts_data["bintang"]))
        self.assertGreater(chart_y_maxima[2], max(ts_data["rlmt"]["asing"] + ts_data["rlmt"]["indonesia"]))
        self.assertGreater(chart_y_maxima[3], max(ts_data["rlmt"]["bintang"] + ts_data["rlmt"]["nonbintang"]))
        self.assertEqual(
            [
                series["series"]["sourceRange"]["sources"][0]["startColumnIndex"]
                for series in charts[0]["spec"]["basicChart"]["series"]
            ],
            [1, 4, 6],
        )
        self.assertEqual(
            charts[0]["spec"]["basicChart"]["series"][0]["series"]["sourceRange"]["sources"][0]["endRowIndex"],
            14,
        )
        self.assertIn("RLMT Menurut Asal Tamu", charts[2]["spec"]["title"])
        self.assertIn("RLMT Menurut Klasifikasi Hotel", charts[3]["spec"]["title"])
        slide3_id = next(ws.id for ws in spreadsheet.worksheets() if ws.title == "Slide_3_TPK")
        self.assertTrue(any(
            request.get("mergeCells", {}).get("range") == {
                "sheetId": slide3_id,
                "startRowIndex": 9,
                "endRowIndex": 10,
                "startColumnIndex": 0,
                "endColumnIndex": 3,
            }
            for request in spreadsheet.requests
        ))
        self.assertTrue(any(
            request.get("repeatCell", {}).get("range", {}).get("startColumnIndex") == 6
            and request["repeatCell"]["range"].get("sheetId")
            == next(ws.id for ws in spreadsheet.worksheets() if ws.title == "Slide_5_Infografis")
            for request in spreadsheet.requests
        ))


if __name__ == "__main__":
    unittest.main()
