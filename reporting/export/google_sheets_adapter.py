"""
Google Sheets and Slides Export Adapter for BPS Automated Statistical Reports.
Generates structured workbooks designed for live-linking into Google Slides,
and optionally pushes directly to Google Sheets via gspread/Google Sheets API.
"""

import re
import math
from typing import Dict, Any, List, Optional, Tuple
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.label import DataLabelList

from schemas.contracts import VerifiedReportObject
from domain.normalization.period_parser import get_period_label
from domain.nlg.nlg_adapter import format_id_num


class GoogleSheetsAdapter:
    """
    Exports report tables, narratives, and time-series data into a specialized
    Google Sheets workbook formatted with precise cell coordinates for Google Slides linking.
    """

    def __init__(self):
        # BPS Color Palette
        self.header_fill = PatternFill(start_color="002B49", end_color="002B49", fill_type="solid")  # Deep Navy
        self.sub_header_fill = PatternFill(start_color="0077B6", end_color="0077B6", fill_type="solid")  # BPS Blue
        self.highlight_fill = PatternFill(start_color="E8F4F8", end_color="E8F4F8", fill_type="solid")  # Soft Cyan
        self.zebra_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")  # Light Gray
        self.gold_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")  # Soft Warning/Gold

        self.font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        self.font_title = Font(name="Calibri", size=14, bold=True, color="002B49")
        self.font_subtitle = Font(name="Calibri", size=10, italic=True, color="555555")
        self.font_bold = Font(name="Calibri", size=10, bold=True, color="000000")
        self.font_regular = Font(name="Calibri", size=10, color="000000")
        self.font_narrative = Font(name="Calibri", size=10, color="1A202C")

        thin_border = Side(border_style="thin", color="CCCCCC")
        self.border_cell = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
        double_bottom = Side(border_style="double", color="002B49")
        self.border_header = Border(left=thin_border, right=thin_border, top=thin_border, bottom=double_bottom)

    def _create_workbook(
        self,
        report: VerifiedReportObject,
        time_series_data: Optional[Dict[str, Any]] = None,
    ) -> openpyxl.Workbook:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)  # Remove default sheet

        # Keep one worksheet per slide; chart source tables live beside their charts.
        self._build_cover_sheet(wb, report)
        self._build_executive_summary_sheet(wb, report)
        self._build_slide3_tpk_sheet(wb, report, time_series_data)
        self._build_slide4_tables(wb, report)
        self._build_infographic_sheet(wb, report, time_series_data)
        self._build_infographic_charts(wb, time_series_data)
        self._build_additional_slide_sheet(wb, report)
        self._build_closing_slide_sheet(wb, report)
        return wb

    @staticmethod
    def _split_paragraphs(text: str) -> List[str]:
        return [part.strip() for part in text.splitlines() if part.strip()]

    @staticmethod
    def _clean_executive_bullets(bullets: List[str]) -> List[str]:
        cleaned_bullets = []
        for bullet in bullets:
            cleaned = re.sub(r"^(?:(?:\d+[.)]|[•-])\s*)+", "", bullet.strip()).strip()
            if cleaned:
                cleaned_bullets.append(cleaned)
        return cleaned_bullets

    @staticmethod
    def _dash_for_empty(value: Any) -> Any:
        return "-" if value is None or value == "" else value

    @staticmethod
    def _chart_axis_bounds(values: List[Any]) -> Tuple[float, float]:
        numeric_values = [
            float(value)
            for value in values
            if isinstance(value, (int, float)) and math.isfinite(value)
        ]
        if not numeric_values:
            return 0.0, 1.0

        minimum = min(numeric_values)
        maximum = max(numeric_values)
        padding = max((maximum - minimum) * 0.12, abs(maximum) * 0.2, 0.1)
        return max(0.0, minimum - padding), maximum + padding

    @staticmethod
    def _managed_google_chart_identity(sheet_name: str, title: str) -> Optional[str]:
        if sheet_name == "Slide_3_TPK":
            if title.startswith("Tingkat Penghunian Kamar Hotel Gabungan "):
                return "tpk_combined"
            if title.startswith("Tingkat Penghunian Kamar Hotel Bintang "):
                return "tpk_bintang"
        elif sheet_name == "Slide_5_Infografis":
            if title == "RLMT Menurut Asal Tamu":
                return "rlmt_asal_tamu"
            if title == "RLMT Menurut Klasifikasi Hotel":
                return "rlmt_klasifikasi_hotel"
        return None

    def _build_slide3_tpk_sheet(
        self,
        wb: openpyxl.Workbook,
        report: VerifiedReportObject,
        time_series_data: Optional[Dict[str, Any]],
    ):
        ws = wb.create_sheet(title="Slide_3_TPK")
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:K1")
        ws["A1"] = f"SLIDE 3 - ANALISIS TPK | {report.metadata.get('period_label', '')}"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

        section = next((s for s in report.sections if s.section_code == "ANALISIS_TPK"), None)
        ws["A3"] = "Narasi Analisis TPK"
        ws["A3"].font = self.font_bold
        ws["A3"].fill = self.highlight_fill
        paragraphs = self._split_paragraphs(section.text if section else "")
        for row, text in enumerate(paragraphs, start=4):
            cell = ws.cell(row=row, column=1, value=text)
            cell.font = self.font_narrative
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = self.border_cell
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
            ws.row_dimensions[row].height = 58

        facts = {fact.fact_code: fact for fact in report.facts}
        table_row = max(10, 4 + len(paragraphs) + 2)
        for start_col, label, prefix in (
            (1, "Gabungan", "TPK_TOTAL"),
            (4, "Bintang", "TPK_BINTANG"),
        ):
            level = facts.get(f"{prefix}_LEVEL")
            yoy = facts.get(f"{prefix}_YOY")
            current_label = level.period.label if level else report.metadata.get("period_label", "")
            fallback_previous_label = yoy.comparison.period_label if yoy and yoy.comparison else "Tahun sebelumnya"
            fallback_values = [
                yoy.comparison.previous_value if yoy and yoy.comparison else None,
                level.value.value if level else None,
            ]
            time_series = time_series_data or {}
            period_labels = time_series.get("labels") or [fallback_previous_label, current_label]
            value_key = "total" if prefix == "TPK_TOTAL" else "bintang"
            values = time_series.get(value_key) or fallback_values
            previous_label = period_labels[0]
            current_chart_label = period_labels[-1]
            table_title = (
                f"Tingkat Penghunian Kamar Hotel {label} "
                f"{previous_label} - {current_chart_label} (Persen)"
            )
            ws.merge_cells(
                start_row=table_row, start_column=start_col,
                end_row=table_row, end_column=start_col + 2,
            )
            title_cell = ws.cell(row=table_row, column=start_col, value=table_title)
            title_cell.font = self.font_bold
            title_cell.fill = self.highlight_fill
            title_cell.alignment = Alignment(wrap_text=True, vertical="center")

            headers = ["Periode", f"TPK Hotel {label} (%)", "Label Nilai"]
            for offset, header in enumerate(headers):
                cell = ws.cell(row=table_row + 1, column=start_col + offset, value=header)
                cell.font = self.font_header
                cell.fill = self.sub_header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = self.border_header

            for row_offset, period_label in enumerate(period_labels, start=2):
                value = values[row_offset - 2] if row_offset - 2 < len(values) else None
                period_cell = ws.cell(row=table_row + row_offset, column=start_col, value=period_label)
                value_cell = ws.cell(
                    row=table_row + row_offset,
                    column=start_col + 1,
                    value=self._dash_for_empty(value),
                )
                label_cell = ws.cell(
                    row=table_row + row_offset,
                    column=start_col + 2,
                    value=f"{format_id_num(value)}%" if value is not None else "-",
                )
                for cell in (period_cell, value_cell, label_cell):
                    cell.border = self.border_cell
                value_cell.number_format = "0.00"

        nonbintang_yoy = facts.get("TPK_NONBINTANG_YOY")
        nonbintang_level = facts.get("TPK_NONBINTANG_LEVEL")
        nonbintang_values = (time_series_data or {}).get("nonbintang") or [
            nonbintang_yoy.comparison.previous_value
            if nonbintang_yoy and nonbintang_yoy.comparison else None,
            nonbintang_level.value.value if nonbintang_level else None,
        ]
        ws.cell(row=table_row, column=7, value="Sumber Grafik Gabungan").font = self.font_bold
        ws.cell(row=table_row, column=7).fill = self.highlight_fill
        nonbintang_header = ws.cell(
            row=table_row + 1,
            column=7,
            value="TPK Hotel Nonbintang (%)",
        )
        nonbintang_header.font = self.font_header
        nonbintang_header.fill = self.sub_header_fill
        nonbintang_header.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )
        nonbintang_header.border = self.border_header
        for row_offset, period_label in enumerate(period_labels, start=2):
            source_row = ws.cell(
                row=table_row + row_offset,
                column=7,
                value=self._dash_for_empty(
                    nonbintang_values[row_offset - 2]
                    if row_offset - 2 < len(nonbintang_values) else None
                ),
            )
            source_row.border = self.border_cell
            source_row.number_format = "0.00"

        for category_col, series_cols, anchor, title_col, bintang_series_index in (
            (1, [2, 5, 7], "H3", 1, 1),
            (4, [5], "H24", 4, 0),
        ):
            title = ws.cell(row=table_row, column=title_col).value
            chart = LineChart()
            chart.title = title
            chart.style = 13
            chart.y_axis.title = "Persen (%)"
            chart.x_axis.title = "Periode"
            chart.width = 18
            chart.height = 11
            point_count = max(2, len(period_labels))
            for series_col in series_cols:
                chart.add_data(
                    Reference(
                        ws,
                        min_col=series_col,
                        max_col=series_col,
                        min_row=table_row + 1,
                        max_row=table_row + 1 + point_count,
                    ),
                    titles_from_data=True,
                )
            chart.set_categories(
                Reference(
                    ws,
                    min_col=category_col,
                    min_row=table_row + 2,
                    max_row=table_row + 1 + point_count,
                )
            )
            if len(series_cols) > 1:
                chart.legend.position = "b"
            else:
                chart.legend = None
            chart.dataLabels = DataLabelList(showVal=True, dLblPos="t", numFmt="0.00")
            chart_values = [
                ws.cell(
                    row=table_row + row_offset,
                    column=series_col,
                ).value
                for series_col in series_cols
                for row_offset in range(2, point_count + 2)
            ]
            chart.y_axis.scaling.min, chart.y_axis.scaling.max = self._chart_axis_bounds(chart_values)
            for chart_series in chart.series:
                chart_series.marker.symbol = "circle"
                chart_series.marker.size = 7
                chart_series.dLbls = DataLabelList(showVal=True, dLblPos="t", numFmt="0.00")
            bintang_series = chart.series[bintang_series_index]
            bintang_series.graphicalProperties.line.solidFill = "FF0000"
            bintang_series.marker.graphicalProperties.solidFill = "FF0000"
            bintang_series.marker.graphicalProperties.line.solidFill = "FF0000"
            ws.add_chart(chart, anchor)
        ws.column_dimensions["A"].width = 28
        for col in range(2, 7):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 18
        ws.column_dimensions["G"].width = 22

    def _build_slide4_tables(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        ws = wb.create_sheet(title="Slide_4_Tabel")
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:F1")
        ws["A1"] = f"SLIDE 4 - TABEL TPK DAN RLMT | {report.metadata.get('period_label', '')}"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        facts = {fact.fact_code: fact for fact in report.facts}

        tpk_yoy = facts.get("TPK_TOTAL_YOY")
        tpk_mom = facts.get("TPK_TOTAL_MOM")
        yoy_label = tpk_yoy.comparison.period_label if tpk_yoy and tpk_yoy.comparison else "T-12"
        mom_label = tpk_mom.comparison.period_label if tpk_mom and tpk_mom.comparison else "T-1"
        current_label = report.metadata.get("period_label", "T")
        ws["G3"] = f"{yoy_label} - {current_label}"
        ws["G3"].font = self.font_bold
        ws["G3"].fill = self.highlight_fill
        ws["G3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws["G3"].border = self.border_cell

        def write_table(
            row: int,
            title: str,
            first_header: str,
            entries: List[tuple],
            change_headers: Optional[Tuple[str, str]] = None,
        ):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
            title_cell = ws.cell(row=row, column=1, value=title)
            title_cell.font = self.font_bold
            title_cell.fill = self.highlight_fill
            headers = [
                first_header, yoy_label, mom_label, current_label,
                "Perubahan YoY", "Perubahan MoM",
            ]
            if change_headers:
                headers[-2:] = change_headers
            for col, header in enumerate(headers, start=1):
                cell = ws.cell(row=row + 1, column=col, value=header)
                cell.font = self.font_header
                cell.fill = self.sub_header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = self.border_header
            for row_offset, (label, prefix) in enumerate(entries, start=2):
                level = facts.get(f"{prefix}_LEVEL")
                yoy = facts.get(f"{prefix}_YOY")
                mom = facts.get(f"{prefix}_MOM")
                values = [
                    label,
                    yoy.comparison.previous_value if yoy and yoy.comparison else None,
                    mom.comparison.previous_value if mom and mom.comparison else None,
                    level.value.value if level else None,
                    yoy.comparison.change_value if yoy and yoy.comparison else None,
                    mom.comparison.change_value if mom and mom.comparison else None,
                ]
                for col, value in enumerate(values, start=1):
                    cell = ws.cell(
                        row=row + row_offset,
                        column=col,
                        value=self._dash_for_empty(value),
                    )
                    cell.border = self.border_cell
                    if col > 1:
                        cell.number_format = "0.00"
                    if "Total" in label:
                        cell.font = self.font_bold
                        cell.fill = self.highlight_fill
                    elif row_offset % 2:
                        cell.fill = self.zebra_fill
            return row + len(entries) + 1

        write_table(3, "Tabel 1: Tingkat Penghunian Kamar Hotel (%)", "Klasifikasi Hotel", [
            ("Hotel Bintang", "TPK_BINTANG"),
            ("Hotel Nonbintang", "TPK_NONBINTANG"),
            ("Total", "TPK_TOTAL"),
        ], (
            f"Perubahan {current_label} terhadap {yoy_label} (poin)",
            f"Perubahan {current_label} terhadap {mom_label} (poin)",
        ))
        write_table(9, "Tabel 2: RLMT Menurut Asal Tamu (Malam)", "Asal Tamu", [
            ("Tamu Asing", "RLMT_TOTAL_ASING"),
            ("Tamu Indonesia", "RLMT_TOTAL_NUSANTARA"),
            ("Total Tamu", "RLMT_TOTAL"),
        ])
        write_table(15, "Tabel 3: RLMT Menurut Klasifikasi Hotel (Malam)", "Klasifikasi Hotel", [
            ("Hotel Bintang", "RLMT_BINTANG"),
            ("Hotel Nonbintang", "RLMT_NONBINTANG"),
            ("Total Hotel", "RLMT_TOTAL"),
        ])
        write_table(21, "Tabel 4: RLMT Menurut Asal Tamu dan Klasifikasi Hotel (Malam)", "Klasifikasi dan Asal Tamu", [
            ("Hotel Bintang - Tamu Asing", "RLMT_BINTANG_ASING"),
            ("Hotel Bintang - Tamu Indonesia", "RLMT_BINTANG_NUSANTARA"),
            ("Hotel Nonbintang - Tamu Asing", "RLMT_NONBINTANG_ASING"),
            ("Hotel Nonbintang - Tamu Indonesia", "RLMT_NONBINTANG_NUSANTARA"),
        ])

        sections = {section.section_code: section for section in report.sections}
        paragraphs = []
        for code in ("ANALISIS_RLMT_TOTAL", "ANALISIS_RLMT_TAMU"):
            section = sections.get(code)
            paragraphs.extend(self._split_paragraphs(section.text if section else ""))
        ws.merge_cells("A28:F28")
        ws["A28"] = "Narasi RLMT (satu paragraf per sel)"
        ws["A28"].font = self.font_header
        ws["A28"].fill = self.sub_header_fill
        for row, paragraph in enumerate(paragraphs, start=29):
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
            cell = ws.cell(row=row, column=1, value=paragraph)
            cell.font = self.font_narrative
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = self.border_cell
            ws.row_dimensions[row].height = 55
        for col, width in {"A": 35, "B": 16, "C": 16, "D": 16, "E": 18, "F": 18, "G": 25}.items():
            ws.column_dimensions[col].width = width

    def _build_infographic_sheet(
        self,
        wb: openpyxl.Workbook,
        report: VerifiedReportObject,
        time_series_data: Optional[Dict[str, Any]],
    ):
        ws = wb.create_sheet(title="Slide_5_Infografis")
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:H1")
        ws["A1"] = f"SLIDE 5 - INFOGRAFIS | {report.metadata.get('period_label', '')}"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

        headers = [
            "Indikator",
            "Periode Sebelumnya",
            "Nilai Sebelumnya",
            "Periode Sekarang",
            "Nilai Sekarang",
            "Selisih MoM",
            "Arah Naik",
            "Arah Turun",
        ]
        for col, value in enumerate(headers, start=1):
            cell = ws.cell(row=3, column=col, value=value)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.border = self.border_header
        facts = {fact.fact_code: fact for fact in report.facts}
        summary_specs = [
            ("TPK Hotel Gabungan/Total", "TPK_TOTAL_LEVEL", "TPK_TOTAL_MOM", "poin"),
            ("TPK Hotel Bintang", "TPK_BINTANG_LEVEL", "TPK_BINTANG_MOM", "poin"),
            ("RLMT Total", "RLMT_TOTAL_LEVEL", "RLMT_TOTAL_MOM", "malam"),
            ("RLMT Hotel Bintang", "RLMT_BINTANG_LEVEL", "RLMT_BINTANG_MOM", "malam"),
        ]
        period_label = report.metadata.get("period_label", "")
        for row, (label, level_code, mom_code, unit) in enumerate(summary_specs, start=4):
            level = facts.get(level_code)
            mom = facts.get(mom_code)
            comparison = mom.comparison if mom else None
            current_value = level.value.value if level else None
            previous_value = comparison.previous_value if comparison else None
            difference = comparison.change_value if comparison else None
            previous_period = comparison.period_label if comparison else "-"
            current_period = level.period.label if level else period_label

            values = [
                label,
                previous_period,
                previous_value,
                current_period,
                current_value,
                difference,
            ]
            for col, value in enumerate(values, start=1):
                cell = ws.cell(
                    row=row,
                    column=col,
                    value=self._dash_for_empty(value),
                )
                cell.border = self.border_cell
                if col in (3, 5, 6):
                    cell.number_format = "0.00"
            up_cell = ws.cell(
                row=row,
                column=7,
                value="▲" if difference is not None and difference > 0 else None,
            )
            down_cell = ws.cell(
                row=row,
                column=8,
                value="▼" if difference is not None and difference < 0 else None,
            )
            for arrow_cell in (up_cell, down_cell):
                arrow_cell.alignment = Alignment(horizontal="center", vertical="center")
            if up_cell.value:
                up_cell.font = Font(name="Calibri", size=14, bold=True, color="008000")
            if down_cell.value:
                down_cell.font = Font(name="Calibri", size=14, bold=True, color="FF0000")
            ws.cell(row=row, column=6).number_format = f'0.00 "{unit}"'

        rlmt = (time_series_data or {}).get("rlmt", {})
        for start_col, heading, headers, series_key in (
            (1, "RLMT Menurut Asal Tamu (Malam)", ["Bulan", "Tamu Asing", "Tamu Indonesia"], ("asing", "indonesia")),
            (5, "RLMT Menurut Klasifikasi Hotel (Malam)", ["Bulan", "Hotel Bintang", "Hotel Nonbintang"], ("bintang", "nonbintang")),
        ):
            ws.cell(row=13, column=start_col, value=heading).font = self.font_bold
            for offset, value in enumerate(headers):
                cell = ws.cell(row=14, column=start_col + offset, value=value)
                cell.font = self.font_header
                cell.fill = self.sub_header_fill
                cell.border = self.border_header
            labels = rlmt.get("labels", [])
            for index, label in enumerate(labels):
                ws.cell(row=15 + index, column=start_col, value=label)
                for offset, key in enumerate(series_key, start=1):
                    values = rlmt.get(key, [])
                    ws.cell(
                        row=15 + index,
                        column=start_col + offset,
                        value=self._dash_for_empty(
                            values[index] if index < len(values) else None
                        ),
                    ).number_format = "0.00"

        for column, width in {
            "A": 34, "B": 18, "C": 18, "D": 18,
            "E": 18, "F": 20, "G": 10, "H": 10,
        }.items():
            ws.column_dimensions[column].width = width

    def _build_infographic_charts(
        self,
        wb: openpyxl.Workbook,
        time_series_data: Optional[Dict[str, Any]],
    ):
        ws = wb["Slide_5_Infografis"]
        rlmt = (time_series_data or {}).get("rlmt", {})
        labels = rlmt.get("labels", [])
        if len(labels) < 2:
            return
        for start_col, title, anchor, series_keys in (
            (2, "RLMT Menurut Asal Tamu", "I3", ("asing", "indonesia")),
            (6, "RLMT Menurut Klasifikasi Hotel", "I22", ("bintang", "nonbintang")),
        ):
            chart = LineChart()
            chart.title = title
            chart.style = 13
            chart.y_axis.title = "Malam"
            chart.x_axis.title = "Bulan"
            chart.width = 18
            chart.height = 10
            chart_values = [
                value for key in series_keys for value in rlmt.get(key, [])
            ]
            chart.y_axis.scaling.min, chart.y_axis.scaling.max = self._chart_axis_bounds(chart_values)
            chart.add_data(
                Reference(ws, min_col=start_col, max_col=start_col + 1, min_row=14, max_row=14 + len(labels)),
                titles_from_data=True,
            )
            chart.set_categories(Reference(ws, min_col=start_col - 1, min_row=15, max_row=14 + len(labels)))
            chart.dataLabels = DataLabelList(showVal=True, dLblPos="t", numFmt="0.00")
            for chart_series in chart.series:
                chart_series.marker.symbol = "circle"
                chart_series.marker.size = 7
                chart_series.dLbls = DataLabelList(showVal=True, dLblPos="t", numFmt="0.00")
            ws.add_chart(chart, anchor)

    def _build_additional_slide_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        ws = wb.create_sheet(title="Slide_6_Tambahan")
        ws.merge_cells("A1:D1")
        ws["A1"] = "SLIDE 6 - HALAMAN TAMBAHAN"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center")
        for row, (label, value) in enumerate([
            ("Judul BRS", report.metadata.get("title", "")),
            ("Nomor Rilis", report.metadata.get("release_no", "")),
            ("Tanggal Rilis", report.metadata.get("release_date", "")),
            ("Wilayah", report.metadata.get("region", "")),
            ("Periode", report.metadata.get("period_label", "")),
        ], start=3):
            ws.cell(row=row, column=1, value=label).font = self.font_bold
            ws.cell(
                row=row,
                column=2,
                value=self._dash_for_empty(value),
            ).alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 100

    def _build_closing_slide_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        ws = wb.create_sheet(title="Slide_7_Penutup")
        ws.merge_cells("A1:D1")
        ws["A1"] = "SLIDE 7 - PENUTUP DAN KONTAK"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center")
        ws["A3"] = "Wilayah"
        ws["B3"] = self._dash_for_empty(report.metadata.get("region", ""))
        ws["A4"] = "Sumber"
        ws["B4"] = "Badan Pusat Statistik"
        ws["A5"] = "Judul Rilis"
        ws["B5"] = self._dash_for_empty(report.metadata.get("title", ""))
        ws["B5"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 100

    def _build_cover_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        """
        Slide 1: Cover content only.
        """
        ws = wb.create_sheet(title="Slide_1_Cover")
        ws.views.sheetView[0].showGridLines = True

        meta = report.metadata
        period_label = meta.get("period_label", "Juli 2026")
        release_no = meta.get("release_no", "No. 19/09/3278/Th.XXIX")
        release_date = meta.get("release_date", "1 September 2026")
        region = meta.get("region", "Kota Tasikmalaya")
        title = meta.get("title", f"Perkembangan Tingkat Penghunian Kamar Hotel di {region}, {period_label}")

        sec_dict = {s.section_code: s for s in report.sections}
        cover_headline = sec_dict.get("COVER_HEADLINE")

        # Title Block
        ws.merge_cells("A1:G1")
        ws["A1"] = "SLIDE 1 - SAMPUL BERITA RESMI STATISTIK"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        # Metadata Block
        meta_rows = [
            ("Judul Publikasi (Slide 1 Title)", title, "B3"),
            ("Nomor Rilis (No. BRS)", release_no, "B4"),
            ("Tanggal Rilis", release_date, "B5"),
            ("Wilayah Administrasi", region, "B6"),
            ("Periode Pengamatan", period_label, "B7"),
        ]

        ws["A2"] = "PARAMETER / ELEMEN SLIDE"
        ws["B2"] = "NILAI / KONTEN (LINK KE GOOGLE SLIDES)"
        ws["A2"].font = self.font_header
        ws["B2"].font = self.font_header
        ws["A2"].fill = self.sub_header_fill
        ws["B2"].fill = self.sub_header_fill

        for idx, (label, val, target_cell) in enumerate(meta_rows, start=3):
            ws[f"A{idx}"] = label
            ws[f"A{idx}"].font = self.font_bold
            ws[f"A{idx}"].fill = self.zebra_fill
            ws[f"B{idx}"] = self._dash_for_empty(val)
            ws[f"B{idx}"].font = self.font_regular
            ws[f"A{idx}"].border = self.border_cell
            ws[f"B{idx}"].border = self.border_cell

        # Cover Headline (Slide 1 Subtitle / Box)
        ws["A9"] = "Narasi Cover Headline (Slide 1 Subtitle)"
        ws["A9"].font = self.font_bold
        ws["A9"].fill = self.highlight_fill
        ws["B9"] = self._dash_for_empty(cover_headline.text if cover_headline else "")
        ws["B9"].font = self.font_narrative
        ws["B9"].alignment = Alignment(wrap_text=True, vertical="top")
        ws["A9"].border = self.border_cell
        ws["B9"].border = self.border_cell
        ws.row_dimensions[9].height = 55

        ws.column_dimensions["A"].width = 45
        ws.column_dimensions["B"].width = 85

    def _build_executive_summary_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        ws = wb.create_sheet(title="Slide_2_Ringkasan")
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:B1")
        ws["A1"] = "SLIDE 2 - RINGKASAN EKSEKUTIF"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

        section = next((s for s in report.sections if s.section_code == "EXECUTIVE_BULLETS"), None)
        bullets = section.bullets if section and section.bullets else (
            section.text.splitlines() if section else []
        )
        for col, value in enumerate(["Elemen", "Konten"], start=1):
            cell = ws.cell(row=3, column=col, value=value)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.border = self.border_header
        ws["A4"] = "Poin Ringkasan"
        ws["A4"].font = self.font_bold
        ws["A4"].border = self.border_cell
        formatted_bullets = self._clean_executive_bullets(bullets)
        cell = ws["B4"]
        cell.value = self._dash_for_empty("\n".join(formatted_bullets))
        cell.font = self.font_narrative
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = self.border_cell
        ws.row_dimensions[4].height = max(80, 24 * len(formatted_bullets))
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 110

    def _build_tpk_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        """
        Sheet 2: TPK_Hotel (Slide 2 - Tabel TPK & Narasi Analisis)
        """
        ws = wb.create_sheet(title="TPK_Hotel")
        ws.views.sheetView[0].showGridLines = True

        fact_dict = {f.fact_code: f for f in report.facts}
        sec_dict = {s.section_code: s for s in report.sections}
        analisis_tpk = sec_dict.get("ANALISIS_TPK")

        # Title Block
        ws.merge_cells("A1:F1")
        ws["A1"] = "TABEL DAN NARASI TINGKAT PENGHUNIAN KAMAR (TPK) HOTEL - KOTA TASIKMALAYA"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        # Table Header
        tpk_total_yoy = fact_dict.get("TPK_TOTAL_YOY")
        tpk_total_mom = fact_dict.get("TPK_TOTAL_MOM")
        yoy_label = tpk_total_yoy.comparison.period_label if (tpk_total_yoy and tpk_total_yoy.comparison) else "T-12"
        mom_label = tpk_total_mom.comparison.period_label if (tpk_total_mom and tpk_total_mom.comparison) else "T-1"
        curr_label = report.metadata.get("period_label", "T")

        headers = [
            "Klasifikasi Hotel",
            f"{yoy_label} (%)",
            f"{mom_label} (%)",
            f"{curr_label} (%)",
            f"Perubahan YoY (poin)",
            f"Perubahan MoM (poin)"
        ]

        ws.row_dimensions[3].height = 25
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=3, column=col_idx, value=h_text)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = self.border_header

        # Table Rows
        rows_config = [
            ("Bintang", "TPK_BINTANG_LEVEL", "TPK_BINTANG_YOY", "TPK_BINTANG_MOM"),
            ("Non bintang", "TPK_NONBINTANG_LEVEL", "TPK_NONBINTANG_YOY", "TPK_NONBINTANG_MOM"),
            ("Total", "TPK_TOTAL_LEVEL", "TPK_TOTAL_YOY", "TPK_TOTAL_MOM")
        ]

        for r_idx, (cat_label, lvl_code, yoy_code, mom_code) in enumerate(rows_config, start=4):
            f_lvl = fact_dict.get(lvl_code)
            f_yoy = fact_dict.get(yoy_code)
            f_mom = fact_dict.get(mom_code)

            c_yoy = f_yoy.comparison.previous_value if (f_yoy and f_yoy.comparison) else 0.0
            c_mom = f_mom.comparison.previous_value if (f_mom and f_mom.comparison) else 0.0
            c_curr = f_lvl.value.value if f_lvl else 0.0
            diff_yoy = f_yoy.comparison.change_value if (f_yoy and f_yoy.comparison) else 0.0
            diff_mom = f_mom.comparison.change_value if (f_mom and f_mom.comparison) else 0.0

            ws.row_dimensions[r_idx].height = 20
            row_data = [cat_label, c_yoy, c_mom, c_curr, diff_yoy, diff_mom]

            is_total = (cat_label == "Total")
            for c_idx, val in enumerate(row_data, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.border = self.border_cell
                if is_total:
                    cell.font = self.font_bold
                    cell.fill = self.highlight_fill
                else:
                    cell.font = self.font_regular
                    if r_idx % 2 == 1:
                        cell.fill = self.zebra_fill

                if c_idx == 1:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.00"

        # Table Note
        ws["A7"] = "Catatan: Range A3:F6 dapat langsung di-copy dan dipaste ke Google Slides sebagai 'Link to spreadsheet' (Linked Table)."
        ws["A7"].font = self.font_subtitle

        # Narrative Box Block
        ws.merge_cells("A9:F9")
        ws["A9"] = "TEKS NARASI ANALISIS TPK LENGKAP (LINK KE TEXTBOX SLIDE 2 / SLIDE 3)"
        ws["A9"].font = self.font_header
        ws["A9"].fill = self.sub_header_fill
        ws["A9"].alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("A10:F14")
        ws["A10"] = analisis_tpk.text if analisis_tpk else ""
        ws["A10"].font = self.font_narrative
        ws["A10"].alignment = Alignment(wrap_text=True, vertical="top")
        ws["A10"].border = self.border_cell

        # Column widths
        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 24
        ws.column_dimensions["F"].width = 24

    def _build_rlmt_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        """
        Sheet 3: RLMT_Hotel (Slide 3 - Tabel RLMT & Narasi Tamu)
        """
        ws = wb.create_sheet(title="RLMT_Hotel")
        ws.views.sheetView[0].showGridLines = True

        fact_dict = {f.fact_code: f for f in report.facts}
        sec_dict = {s.section_code: s for s in report.sections}
        rlmt_sec_total = sec_dict.get("ANALISIS_RLMT_TOTAL")
        rlmt_sec_tamu = sec_dict.get("ANALISIS_RLMT_TAMU")

        # Title Block
        ws.merge_cells("A1:F1")
        ws["A1"] = "TABEL DAN NARASI RATA-RATA LAMA MENGINAP TAMU (RLMT) - KOTA TASIKMALAYA"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        curr_label = report.metadata.get("period_label", "T")
        rlmt_total_yoy = fact_dict.get("RLMT_TOTAL_YOY")
        rlmt_total_mom = fact_dict.get("RLMT_TOTAL_MOM")
        yoy_label = rlmt_total_yoy.comparison.period_label if rlmt_total_yoy and rlmt_total_yoy.comparison else "T-12"
        mom_label = rlmt_total_mom.comparison.period_label if rlmt_total_mom and rlmt_total_mom.comparison else "T-1"
        # 1. Table RLMT Menurut Asal Tamu (Asing vs Indonesia)
        ws.merge_cells("A3:F3")
        ws["A3"] = "Tabel 1: RLMT Menurut Asal Tamu (Malam) - Linked Table Slide 3 Kanan"
        ws["A3"].font = self.font_bold
        ws["A3"].fill = self.highlight_fill

        headers = ["Asal Tamu", yoy_label, mom_label, curr_label, "Perubahan YoY", "Perubahan MoM"]
        ws.row_dimensions[4].height = 24
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=4, column=col_idx, value=h_text)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.border_header

        guest_rows = [
            ("Tamu Asing (Malam)", "RLMT_TOTAL_ASING_LEVEL", "RLMT_TOTAL_ASING_YOY", "RLMT_TOTAL_ASING_MOM"),
            ("Tamu Indonesia (Malam)", "RLMT_TOTAL_NUSANTARA_LEVEL", "RLMT_TOTAL_NUSANTARA_YOY", "RLMT_TOTAL_NUSANTARA_MOM"),
            ("Total Tamu (Malam)", "RLMT_TOTAL_LEVEL", "RLMT_TOTAL_YOY", "RLMT_TOTAL_MOM")
        ]

        for r_idx, (cat_label, lvl_code, yoy_code, mom_code) in enumerate(guest_rows, start=5):
            f_lvl = fact_dict.get(lvl_code) or fact_dict.get(lvl_code.replace("NUSANTARA", "INDONESIA")) or fact_dict.get(lvl_code.replace("_LEVEL", "_GABUNGAN_LEVEL"))
            f_yoy = fact_dict.get(yoy_code) or fact_dict.get(yoy_code.replace("NUSANTARA", "INDONESIA")) or fact_dict.get(yoy_code.replace("_YOY", "_GABUNGAN_YOY"))
            f_mom = fact_dict.get(mom_code) or fact_dict.get(mom_code.replace("NUSANTARA", "INDONESIA")) or fact_dict.get(mom_code.replace("_MOM", "_GABUNGAN_MOM"))

            c_yoy = f_yoy.comparison.previous_value if (f_yoy and f_yoy.comparison) else 0.0
            c_mom = f_mom.comparison.previous_value if (f_mom and f_mom.comparison) else 0.0
            c_curr = f_lvl.value.value if f_lvl else 0.0
            diff_yoy = f_yoy.comparison.change_value if (f_yoy and f_yoy.comparison) else 0.0
            diff_mom = f_mom.comparison.change_value if (f_mom and f_mom.comparison) else 0.0

            ws.row_dimensions[r_idx].height = 20
            row_data = [cat_label, c_yoy, c_mom, c_curr, diff_yoy, diff_mom]

            is_total = "Total" in cat_label
            for c_idx, val in enumerate(row_data, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.border = self.border_cell
                if is_total:
                    cell.font = self.font_bold
                    cell.fill = self.highlight_fill
                else:
                    cell.font = self.font_regular
                    if r_idx % 2 == 1:
                        cell.fill = self.zebra_fill

                if c_idx == 1:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.00"

        # 2. Table RLMT Menurut Klasifikasi Hotel
        ws.merge_cells("A9:F9")
        ws["A9"] = "Tabel 2: RLMT Menurut Klasifikasi Hotel (Malam) - Linked Table Slide 3 Kiri"
        ws["A9"].font = self.font_bold
        ws["A9"].fill = self.highlight_fill

        ws.row_dimensions[10].height = 24
        for col_idx, h_text in enumerate(headers, start=1):
            h_clean = h_text if col_idx > 1 else "Klasifikasi Hotel"
            cell = ws.cell(row=10, column=col_idx, value=h_clean)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.border_header

        class_rows = [
            ("Hotel Bintang (Malam)", "RLMT_BINTANG_LEVEL", "RLMT_BINTANG_YOY", "RLMT_BINTANG_MOM"),
            ("Hotel Nonbintang (Malam)", "RLMT_NONBINTANG_LEVEL", "RLMT_NONBINTANG_YOY", "RLMT_NONBINTANG_MOM"),
            ("Total Hotel (Malam)", "RLMT_TOTAL_LEVEL", "RLMT_TOTAL_YOY", "RLMT_TOTAL_MOM")
        ]

        for r_idx, (cat_label, lvl_code, yoy_code, mom_code) in enumerate(class_rows, start=11):
            f_lvl = fact_dict.get(lvl_code) or fact_dict.get(lvl_code.replace("_LEVEL", "_GABUNGAN_LEVEL"))
            f_yoy = fact_dict.get(yoy_code) or fact_dict.get(yoy_code.replace("_YOY", "_GABUNGAN_YOY"))
            f_mom = fact_dict.get(mom_code) or fact_dict.get(mom_code.replace("_MOM", "_GABUNGAN_MOM"))

            c_yoy = f_yoy.comparison.previous_value if (f_yoy and f_yoy.comparison) else 0.0
            c_mom = f_mom.comparison.previous_value if (f_mom and f_mom.comparison) else 0.0
            c_curr = f_lvl.value.value if f_lvl else 0.0
            diff_yoy = f_yoy.comparison.change_value if (f_yoy and f_yoy.comparison) else 0.0
            diff_mom = f_mom.comparison.change_value if (f_mom and f_mom.comparison) else 0.0

            ws.row_dimensions[r_idx].height = 20
            row_data = [cat_label, c_yoy, c_mom, c_curr, diff_yoy, diff_mom]

            is_total = "Total" in cat_label
            for c_idx, val in enumerate(row_data, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.border = self.border_cell
                if is_total:
                    cell.font = self.font_bold
                    cell.fill = self.highlight_fill
                else:
                    cell.font = self.font_regular
                    if r_idx % 2 == 1:
                        cell.fill = self.zebra_fill

                if c_idx == 1:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.00"

        # 3. Table RLMT menurut asal tamu dan klasifikasi hotel
        ws.merge_cells("A15:F15")
        ws["A15"] = "Tabel 3: RLMT Menurut Asal Tamu dan Klasifikasi Hotel (Malam)"
        ws["A15"].font = self.font_bold
        ws["A15"].fill = self.highlight_fill

        cross_headers = [
            "Klasifikasi Hotel dan Asal Tamu",
            f"{yoy_label}",
            f"{mom_label}",
            f"{curr_label}",
            "Perubahan YoY",
            "Perubahan MoM",
        ]
        ws.row_dimensions[16].height = 30
        for col_idx, h_text in enumerate(cross_headers, start=1):
            cell = ws.cell(row=16, column=col_idx, value=h_text)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = self.border_header

        cross_rows = [
            ("Hotel Bintang - Tamu Asing", "RLMT_BINTANG_ASING"),
            ("Hotel Bintang - Tamu Indonesia", "RLMT_BINTANG_NUSANTARA"),
            ("Hotel Nonbintang - Tamu Asing", "RLMT_NONBINTANG_ASING"),
            ("Hotel Nonbintang - Tamu Indonesia", "RLMT_NONBINTANG_NUSANTARA"),
        ]
        for r_idx, (label, fact_prefix) in enumerate(cross_rows, start=17):
            f_lvl = fact_dict.get(f"{fact_prefix}_LEVEL")
            f_yoy = fact_dict.get(f"{fact_prefix}_YOY")
            f_mom = fact_dict.get(f"{fact_prefix}_MOM")
            values = [
                label,
                f_yoy.comparison.previous_value if f_yoy and f_yoy.comparison else None,
                f_mom.comparison.previous_value if f_mom and f_mom.comparison else None,
                f_lvl.value.value if f_lvl else None,
                f_yoy.comparison.change_value if f_yoy and f_yoy.comparison else None,
                f_mom.comparison.change_value if f_mom and f_mom.comparison else None,
            ]
            for c_idx, value in enumerate(values, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.border = self.border_cell
                cell.font = self.font_regular
                if r_idx % 2 == 0:
                    cell.fill = self.zebra_fill
                cell.alignment = Alignment(
                    horizontal="left" if c_idx == 1 else "right",
                    vertical="center",
                )
                if c_idx > 1:
                    cell.number_format = "0.00"

        ws["A21"] = "Catatan: Sel kosong menandakan observasi pembanding belum tersedia."
        ws["A21"].font = self.font_subtitle

        # Narrative Box Block
        ws.merge_cells("A22:F22")
        ws["A22"] = "TEKS NARASI ANALISIS RLMT LENGKAP (LINK KE TEXTBOX SLIDE 3)"
        ws["A22"].font = self.font_header
        ws["A22"].fill = self.sub_header_fill
        ws["A22"].alignment = Alignment(horizontal="center", vertical="center")

        combined_rlmt_text = ""
        if rlmt_sec_total:
            combined_rlmt_text += f"{rlmt_sec_total.text}\n\n"
        if rlmt_sec_tamu:
            combined_rlmt_text += f"{rlmt_sec_tamu.text}"

        ws.merge_cells("A23:F27")
        ws["A23"] = combined_rlmt_text.strip()
        ws["A23"].font = self.font_narrative
        ws["A23"].alignment = Alignment(wrap_text=True, vertical="top")
        ws["A23"].border = self.border_cell

        ws.column_dimensions["A"].width = 25
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 16
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 20
        ws.column_dimensions["F"].width = 20

    def _build_chart_sheet(
        self,
        wb: openpyxl.Workbook,
        report: VerifiedReportObject,
        time_series_data: Optional[Dict[str, Any]]
    ):
        """
        Sheet 4: Data_Grafik_Tren (Slide 2 - Chart Data and Native Chart)
        In Google Slides: Insert > Chart > From Sheets -> Select this chart and link it!
        """
        ws = wb.create_sheet(title="Data_Grafik_Tren")
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells("A1:D1")
        ws["A1"] = "DATA DERET WAKTU 13 BULAN (SUMBER GRAFIK SLIDE 2 GOOGLE SLIDES)"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        headers = ["Bulan", "TPK Total (%)", "Hotel Bintang (%)", "Hotel Nonbintang (%)"]
        ws.row_dimensions[3].height = 24
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=3, column=col_idx, value=h_text)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.border_header

        labels = (time_series_data or {}).get("labels", [])
        totals = (time_series_data or {}).get("total", [])
        bintangs = (time_series_data or {}).get("bintang", [])
        nonbintangs = (time_series_data or {}).get("nonbintang", [])

        num_rows = len(labels)
        for i in range(num_rows):
            r_idx = 4 + i
            ws.row_dimensions[r_idx].height = 19
            ws.cell(row=r_idx, column=1, value=labels[i]).alignment = Alignment(horizontal="center")
            ws.cell(row=r_idx, column=2, value=totals[i]).number_format = "0.00"
            ws.cell(row=r_idx, column=3, value=bintangs[i]).number_format = "0.00"
            ws.cell(row=r_idx, column=4, value=nonbintangs[i]).number_format = "0.00"

            for c_idx in range(1, 5):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.font = self.font_regular
                cell.border = self.border_cell
                if i % 2 == 1:
                    cell.fill = self.zebra_fill

        # Create Native OpenPyXL Line Chart
        if num_rows > 1:
            chart = LineChart()
            chart.title = f"Perkembangan Tingkat Penghunian Kamar Hotel (13 Bulan Terakhir)"
            chart.style = 13
            chart.y_axis.title = "Persen (%)"
            chart.x_axis.title = "Bulan"
            chart.width = 18
            chart.height = 11

            data_ref = Reference(ws, min_col=2, min_row=3, max_col=4, max_row=3 + num_rows)
            cats_ref = Reference(ws, min_col=1, min_row=4, max_row=3 + num_rows)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)

            ws.add_chart(chart, "F3")

        ws.column_dimensions["A"].width = 18
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 20
        ws.column_dimensions["D"].width = 22

    def _build_rlmt_chart_sheet(
        self,
        wb: openpyxl.Workbook,
        time_series_data: Optional[Dict[str, Any]],
    ):
        """Create linkable RLMT time-series tables and native charts."""
        ws = wb.create_sheet(title="Data_Grafik_RLMT")
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:G1")
        ws["A1"] = "DATA DERET WAKTU RLMT UNTUK BRS DAN INFOGRAFIS"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        rlmt_data = (time_series_data or {}).get("rlmt", {})
        labels = rlmt_data.get("labels", [])
        tables = [
            (1, ["Bulan", "Tamu Asing (malam)", "Tamu Indonesia (malam)"], ["asing", "indonesia"]),
            (5, ["Bulan", "Hotel Bintang (malam)", "Hotel Nonbintang (malam)"], ["bintang", "nonbintang"]),
        ]
        for start_col, headers, series_names in tables:
            for offset, header in enumerate(headers):
                cell = ws.cell(row=3, column=start_col + offset, value=header)
                cell.font = self.font_header
                cell.fill = self.sub_header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = self.border_header

            for index, label in enumerate(labels):
                row = 4 + index
                ws.cell(row=row, column=start_col, value=label)
                for offset, series_name in enumerate(series_names, start=1):
                    values = rlmt_data.get(series_name, [])
                    value = values[index] if index < len(values) else None
                    ws.cell(row=row, column=start_col + offset, value=value).number_format = "0.00"
                for col in range(start_col, start_col + 3):
                    cell = ws.cell(row=row, column=col)
                    cell.font = self.font_regular
                    cell.border = self.border_cell
                    if index % 2:
                        cell.fill = self.zebra_fill

        if len(labels) > 1:
            for start_col, chart_title, anchor in [
                (1, "RLMT Menurut Asal Tamu", "I3"),
                (5, "RLMT Menurut Klasifikasi Hotel", "I22"),
            ]:
                chart = LineChart()
                chart.title = chart_title
                chart.style = 13
                chart.y_axis.title = "Malam"
                chart.x_axis.title = "Bulan"
                chart.width = 18
                chart.height = 10
                data_ref = Reference(ws, min_col=start_col + 1, min_row=3, max_col=start_col + 2, max_row=3 + len(labels))
                categories = Reference(ws, min_col=start_col, min_row=4, max_row=3 + len(labels))
                chart.add_data(data_ref, titles_from_data=True)
                chart.set_categories(categories)
                ws.add_chart(chart, anchor)

        for col, width in {"A": 18, "B": 23, "C": 27, "E": 18, "F": 23, "G": 27}.items():
            ws.column_dimensions[col].width = width

    def _build_slide_mapping_sheet(self, wb: openpyxl.Workbook, report: VerifiedReportObject):
        """
        Sheet 5: Kamus_Link_Slide (Panduan Pemetaan Cell ke Slide)
        Gives the user the exact recipe to link each cell into Google Slides.
        """
        ws = wb.create_sheet(title="Kamus_Link_Slide")
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells("A1:E1")
        ws["A1"] = "PANDUAN PEMETAAN CELL GOOGLE SHEETS KE GOOGLE SLIDES (AUTO-REFRESH WORKFLOW)"
        ws["A1"].font = self.font_header
        ws["A1"].fill = self.header_fill
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        headers = ["Target Slide", "Elemen Slide", "Sheet Sumber", "Alamat Cell / Range", "Cara Menghubungkan ke Google Slides"]
        ws.row_dimensions[3].height = 24
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=3, column=col_idx, value=h_text)
            cell.font = self.font_header
            cell.fill = self.sub_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.border_header

        mapping_rules = [
            ("Slide 1 (Cover)", "Judul Utama Rilis", "Cover_Ringkasan", "B3", "Copy cell B3 -> Paste di Title Google Slide -> Link to spreadsheet"),
            ("Slide 1 (Cover)", "Nomor BRS & Tanggal Rilis", "Cover_Ringkasan", "B4:B5", "Copy cell B4 atau B5 -> Paste di Subtitle -> Link to spreadsheet"),
            ("Slide 1 (Cover)", "Headline Ringkasan BRS", "Cover_Ringkasan", "B9", "Copy cell B9 -> Paste di Textbox Cover -> Link to spreadsheet"),
            ("Slide 2 (Executive)", "Poin-Poin Ringkasan Eksekutif", "Cover_Ringkasan", "B11", "Copy cell B11 -> Paste di Textbox Slide 2 -> Link to spreadsheet"),
            ("Slide 3 (TPK)", "Grafik Tren 13 Bulan", "Data_Grafik_Tren", "Grafik di F3", "Di Google Slide: Insert > Chart > From Sheets > Pilih file ini > Centang 'Link'"),
            ("Slide 4 (TPK Detail)", "Tabel Data TPK 3 Periode", "TPK_Hotel", "A3:F6", "Copy range A3:F6 -> Paste di Slide 4 -> Pilih 'Link to spreadsheet'"),
            ("Slide 4 (TPK Detail)", "Narasi Analisis TPK Lengkap", "TPK_Hotel", "A10", "Copy cell A10 -> Paste di Textbox Analisis -> Link to spreadsheet"),
            ("Slide 4 (RLMT Detail)", "Tabel RLMT Asal Tamu", "RLMT_Hotel", "A4:F7", "Copy range A4:F7 -> Paste di Slide 4 Kanan -> Link to spreadsheet"),
            ("Slide 4 (RLMT Detail)", "Tabel RLMT Klasifikasi Hotel", "RLMT_Hotel", "A10:F13", "Copy range A10:F13 -> Paste di Slide 4 Kiri -> Link to spreadsheet"),
            ("Slide 4 (RLMT Detail)", "RLMT Tamu Asing/Indonesia menurut Hotel", "RLMT_Hotel", "A16:F20", "Copy range A16:F20 -> Paste ke tabel RLMT silang -> Link to spreadsheet"),
            ("Slide 4 (RLMT Grafik)", "Grafik RLMT Menurut Asal Tamu", "Data_Grafik_RLMT", "Grafik di I3", "Insert > Chart > From Sheets -> Pilih grafik RLMT asal tamu -> Link"),
            ("Slide 4 (RLMT Grafik)", "Grafik RLMT Menurut Klasifikasi Hotel", "Data_Grafik_RLMT", "Grafik di I22", "Insert > Chart > From Sheets -> Pilih grafik RLMT klasifikasi -> Link"),
            ("Slide 4 (RLMT Detail)", "Narasi Analisis RLMT Lengkap", "RLMT_Hotel", "A23", "Copy cell A23 -> Paste di Textbox Slide 4 -> Link to spreadsheet"),
        ]

        for r_idx, (slide_target, elem, sheet_src, cell_ref, how_to) in enumerate(mapping_rules, start=4):
            ws.row_dimensions[r_idx].height = 24
            row_vals = [slide_target, elem, sheet_src, cell_ref, how_to]
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = self.font_regular
                cell.border = self.border_cell
                if r_idx % 2 == 1:
                    cell.fill = self.zebra_fill
                if c_idx in (1, 3, 4):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if c_idx == 4:
                        cell.font = self.font_bold

        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 20
        ws.column_dimensions["D"].width = 22
        ws.column_dimensions["E"].width = 65

    def sync_to_google_drive(
        self,
        report: VerifiedReportObject,
        time_series_data: Optional[Dict[str, Any]],
        credentials_file: str,
        spreadsheet_id: Optional[str] = None,
        share_email: Optional[str] = None
    ) -> Dict[str, Any]:
        """Create or update a seven-tab spreadsheet matching the seven-slide deck."""
        try:
            import gspread
            from google.oauth2.service_account import Credentials

            scopes = [
                "https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive"
            ]
            creds = Credentials.from_service_account_file(credentials_file, scopes=scopes)
            client = gspread.authorize(creds)
            if spreadsheet_id:
                ss = client.open_by_key(spreadsheet_id)
            else:
                period_label = report.metadata.get("period_label", "Juli 2026")
                ss = client.create(f"BRS Pariwisata Kota Tasikmalaya - {period_label}")
                if share_email:
                    ss.share(share_email, perm_type="user", role="writer")

            workbook = self._create_workbook(report, time_series_data)
            slide_names = workbook.sheetnames
            worksheets = {worksheet.title: worksheet for worksheet in ss.worksheets()}

            if "Slide_1_Cover" not in worksheets and "Sheet1" in worksheets:
                default_sheet = worksheets.pop("Sheet1")
                default_sheet.update_title("Slide_1_Cover")
                worksheets["Slide_1_Cover"] = default_sheet

            slide_worksheets = {}
            for name in slide_names:
                ws = worksheets.get(name)
                source_ws = workbook[name]
                if ws is None:
                    ws = ss.add_worksheet(
                        title=name,
                        rows=max(source_ws.max_row, 50),
                        cols=max(source_ws.max_column, 20),
                    )
                else:
                    ws.resize(
                        rows=max(source_ws.max_row, 50),
                        cols=max(source_ws.max_column, 20),
                    )
                slide_worksheets[name] = ws

            managed_old_names = {
                "Cover_Ringkasan", "TPK_Hotel", "RLMT_Hotel",
                "Data_Grafik_Tren", "Data_Grafik_RLMT", "Kamus_Link_Slide",
                "Sheet1",
            }
            cleanup_requests = []
            managed_sheet_ids = {ws.id for ws in slide_worksheets.values()}
            metadata = ss.fetch_sheet_metadata()
            existing_charts = {}
            for sheet in metadata.get("sheets", []):
                properties = sheet.get("properties", {})
                sheet_id = properties.get("sheetId")
                if sheet_id not in managed_sheet_ids:
                    continue
                sheet_name = properties.get("title")
                for merged_range in sheet.get("merges", []):
                    cleanup_requests.append({"unmergeCells": {"range": dict(merged_range, sheetId=sheet_id)}})
                for chart in sheet.get("charts", []):
                    chart_id = chart.get("chartId")
                    title = chart.get("spec", {}).get("title", "")
                    identity = self._managed_google_chart_identity(sheet_name, title)
                    if chart_id is not None and identity:
                        existing_charts.setdefault(sheet_name, {})[identity] = chart
            if cleanup_requests:
                ss.batch_update({"requests": cleanup_requests})

            for name, ws in slide_worksheets.items():
                source_ws = workbook[name]
                values = [
                    [source_ws.cell(row=row, column=col).value or "" for col in range(1, source_ws.max_column + 1)]
                    for row in range(1, source_ws.max_row + 1)
                ]
                ws.clear()
                ws.update(values=values, range_name="A1")

            for old_name in managed_old_names:
                old_ws = worksheets.get(old_name)
                if old_ws and old_ws not in slide_worksheets.values():
                    ss.del_worksheet(old_ws)

            requests = []
            header_color = {"red": 0.0, "green": 0.169, "blue": 0.286}
            white = {"red": 1.0, "green": 1.0, "blue": 1.0}
            for name, ws in slide_worksheets.items():
                source_ws = workbook[name]
                end_column = max(source_ws.max_column, 2)
                if end_column > 1:
                    requests.append({
                        "mergeCells": {
                            "range": {
                                "sheetId": ws.id,
                                "startRowIndex": 0,
                                "endRowIndex": 1,
                                "startColumnIndex": 0,
                                "endColumnIndex": end_column,
                            },
                            "mergeType": "MERGE_ALL",
                        }
                    })
                requests.append({
                    "repeatCell": {
                        "range": {
                            "sheetId": ws.id,
                            "startRowIndex": 0,
                            "endRowIndex": 1,
                            "startColumnIndex": 0,
                            "endColumnIndex": end_column,
                        },
                        "cell": {
                            "userEnteredFormat": {
                                "backgroundColor": header_color,
                                "textFormat": {"bold": True, "foregroundColor": white, "fontSize": 12},
                                "horizontalAlignment": "CENTER",
                                "verticalAlignment": "MIDDLE",
                            }
                        },
                        "fields": "userEnteredFormat",
                    }
                })
                for merged_range in source_ws.merged_cells.ranges:
                    if merged_range.min_row == 1:
                        continue
                    requests.append({
                        "mergeCells": {
                            "range": {
                                "sheetId": ws.id,
                                "startRowIndex": merged_range.min_row - 1,
                                "endRowIndex": merged_range.max_row,
                                "startColumnIndex": merged_range.min_col - 1,
                                "endColumnIndex": merged_range.max_col,
                            },
                            "mergeType": "MERGE_ALL",
                        }
                    })

                if name == "Slide_5_Infografis":
                    for row in range(4, 8):
                        for column in (7, 8):
                            arrow = source_ws.cell(row=row, column=column)
                            if not arrow.value:
                                continue
                            arrow_color = arrow.font.color
                            if not arrow_color or arrow_color.type != "rgb":
                                continue
                            rgb = arrow_color.rgb[-6:]
                            requests.append({
                                "repeatCell": {
                                    "range": {
                                        "sheetId": ws.id,
                                        "startRowIndex": row - 1,
                                        "endRowIndex": row,
                                        "startColumnIndex": column - 1,
                                        "endColumnIndex": column,
                                    },
                                    "cell": {
                                        "userEnteredFormat": {
                                            "textFormat": {
                                                "bold": True,
                                                "fontSize": 14,
                                                "foregroundColor": {
                                                    "red": int(rgb[0:2], 16) / 255,
                                                    "green": int(rgb[2:4], 16) / 255,
                                                    "blue": int(rgb[4:6], 16) / 255,
                                                },
                                            },
                                            "horizontalAlignment": "CENTER",
                                            "verticalAlignment": "MIDDLE",
                                        },
                                    },
                                    "fields": "userEnteredFormat",
                                }
                            })

            def source_range(sheet_name: str, start_row: int, end_row: int, start_col: int, end_col: int):
                return {
                    "sheetId": slide_worksheets[sheet_name].id,
                    "startRowIndex": start_row,
                    "endRowIndex": end_row,
                    "startColumnIndex": start_col,
                    "endColumnIndex": end_col,
                }

            def add_line_chart(title: str, sheet_name: str, header_row: int, data_end_row: int,
                               category_col: int, series_cols: List[int], anchor_row: int, anchor_col: int,
                               series_colors: Optional[Dict[int, Dict[str, float]]] = None):
                if data_end_row <= header_row + 1:
                    return
                chart_series = []
                chart_values = []
                source_ws = workbook[sheet_name]
                for col in series_cols:
                    values = [
                        source_ws.cell(row=row_index + 1, column=col + 1).value
                        for row_index in range(header_row + 1, data_end_row)
                    ]
                    chart_values.extend(values)
                    series = {
                        "series": {"sourceRange": {"sources": [
                            source_range(sheet_name, header_row, data_end_row, col, col + 1)
                        ]}},
                        "targetAxis": "LEFT_AXIS",
                        "pointStyle": {"size": 8, "shape": "CIRCLE"},
                        "dataLabel": {"type": "DATA", "placement": "ABOVE"},
                    }
                    if series_colors and col in series_colors:
                        series["color"] = series_colors[col]
                    chart_series.append(series)
                axis_min, axis_max = self._chart_axis_bounds(chart_values)
                chart_spec = {
                    "title": title,
                    "basicChart": {
                        "chartType": "LINE",
                        "legendPosition": "BOTTOM_LEGEND",
                        "headerCount": 1,
                        "axis": [{
                            "position": "LEFT_AXIS",
                            "viewWindowOptions": {
                                "viewWindowMin": axis_min,
                                "viewWindowMax": axis_max,
                            },
                        }],
                        "domains": [{
                            "domain": {"sourceRange": {"sources": [
                                source_range(sheet_name, header_row, data_end_row, category_col, category_col + 1)
                            ]}}
                        }],
                        "series": chart_series,
                    },
                }
                identity = self._managed_google_chart_identity(sheet_name, title)
                existing_chart = existing_charts.get(sheet_name, {}).get(identity)
                if existing_chart:
                    requests.append({
                        "updateChartSpec": {
                            "chartId": existing_chart["chartId"],
                            "spec": chart_spec,
                        }
                    })
                else:
                    requests.append({
                        "addChart": {
                            "chart": {
                                "spec": chart_spec,
                                "position": {
                                    "overlayPosition": {
                                        "anchorCell": {
                                            "sheetId": slide_worksheets[sheet_name].id,
                                            "rowIndex": anchor_row,
                                            "columnIndex": anchor_col,
                                        },
                                        "widthPixels": 720,
                                        "heightPixels": 400,
                                    }
                                }
                            }
                        }
                    })

            slide3_ws = workbook["Slide_3_TPK"]
            slide3_table_row = next(
                row
                for row in range(1, slide3_ws.max_row + 1)
                if str(slide3_ws.cell(row=row, column=1).value or "").startswith(
                    "Tingkat Penghunian Kamar Hotel Gabungan "
                )
            )
            slide3_table_row_index = slide3_table_row - 1
            tpk_labels = (time_series_data or {}).get("labels", [])
            slide3_point_count = len(tpk_labels) or 2
            slide3_data_end_row = slide3_table_row_index + 2 + slide3_point_count
            add_line_chart(
                str(slide3_ws.cell(row=slide3_table_row, column=1).value),
                "Slide_3_TPK",
                slide3_table_row_index + 1,
                slide3_data_end_row,
                0,
                [1, 4, 6],
                2,
                7,
                series_colors={4: {"red": 1.0, "green": 0.0, "blue": 0.0}},
            )
            add_line_chart(
                str(slide3_ws.cell(row=slide3_table_row, column=4).value),
                "Slide_3_TPK",
                slide3_table_row_index + 1,
                slide3_data_end_row,
                3,
                [4],
                23,
                7,
                series_colors={4: {"red": 1.0, "green": 0.0, "blue": 0.0}},
            )

            rlmt_labels = (time_series_data or {}).get("rlmt", {}).get("labels", [])
            add_line_chart("RLMT Menurut Asal Tamu", "Slide_5_Infografis", 13, 14 + len(rlmt_labels), 0, [1, 2], 2, 8)
            add_line_chart("RLMT Menurut Klasifikasi Hotel", "Slide_5_Infografis", 13, 14 + len(rlmt_labels), 4, [5, 6], 21, 8)
            if requests:
                ss.batch_update({"requests": requests})

            return {
                "success": True,
                "spreadsheet_id": ss.id,
                "spreadsheet_url": ss.url,
                "title": ss.title,
                "sheets_updated": slide_names,
                "chart_created": any("addChart" in request for request in requests),
                "chart_updated": any("updateChartSpec" in request for request in requests),
            }
        except Exception as e:
            return {"success": False, "error": str(e)}

    def _sync_to_google_drive_legacy(
        self,
        report: VerifiedReportObject,
        time_series_data: Optional[Dict[str, Any]],
        credentials_file: str,
        spreadsheet_id: Optional[str] = None,
        share_email: Optional[str] = None
    ) -> Dict[str, Any]:
        """
        Pushes verified report data directly to a Google Spreadsheet via gspread API.
        Requires a Google Service Account JSON file.
        """
        try:
            import gspread
            from google.oauth2.service_account import Credentials

            scopes = [
                "https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive"
            ]
            creds = Credentials.from_service_account_file(credentials_file, scopes=scopes)
            client = gspread.authorize(creds)

            period_code = report.metadata.get("period", "2026-07")
            period_label = report.metadata.get("period_label", "Juli 2026")
            title = f"BRS Pariwisata Kota Tasikmalaya - {period_label}"

            if spreadsheet_id:
                ss = client.open_by_key(spreadsheet_id)
            else:
                ss = client.create(title)
                if share_email:
                    ss.share(share_email, perm_type="user", role="writer")

            def get_or_create_ws(title: str, rows: int = 50, cols: int = 20):
                try:
                    return ss.worksheet(title)
                except Exception:
                    return ss.add_worksheet(title=title, rows=rows, cols=cols)

            sec_dict = {s.section_code: s for s in report.sections}
            fact_dict = {f.fact_code: f for f in report.facts}
            cover_headline = sec_dict.get("COVER_HEADLINE")
            exec_bullets = sec_dict.get("EXECUTIVE_BULLETS")
            analisis_tpk = sec_dict.get("ANALISIS_TPK")
            rlmt_sec_total = sec_dict.get("ANALISIS_RLMT_TOTAL")
            rlmt_sec_tamu = sec_dict.get("ANALISIS_RLMT_TAMU")

            # 1. Sheet: Cover_Ringkasan
            ws_cover = ss.sheet1 if ss.sheet1.title == "Sheet1" else get_or_create_ws("Cover_Ringkasan")
            if ws_cover.title != "Cover_Ringkasan":
                try:
                    ws_cover.update_title("Cover_Ringkasan")
                except Exception:
                    pass

            bullets = exec_bullets.bullets if (exec_bullets and exec_bullets.bullets) else (
                exec_bullets.text.split("\n") if exec_bullets else []
            )

            formatted_bullets = self._clean_executive_bullets(bullets)
            combined_bullets_text = "\n".join(formatted_bullets)

            cover_rows = [
                ["BERITA RESMI STATISTIK BPS - LEMBAR KONTEN GOOGLE SLIDES (SLIDE 1 & RINGKASAN)", ""],
                ["PARAMETER / ELEMEN SLIDE", "NILAI / KONTEN (LINK KE GOOGLE SLIDES)"],
                ["Judul Publikasi (Slide 1 Title)", report.metadata.get("title", f"Perkembangan Tingkat Penghunian Kamar Hotel di Kota Tasikmalaya, {period_label}")],
                ["Nomor Rilis (No. BRS)", report.metadata.get("release_no", "No. 15/07/3278/Th.XXIX")],
                ["Tanggal Rilis", report.metadata.get("release_date", "1 Juli 2026")],
                ["Wilayah Administrasi", report.metadata.get("region", "Kota Tasikmalaya")],
                ["Periode Pengamatan", period_label],
                ["", ""],
                ["Narasi Cover Headline (Slide 1 Subtitle)", cover_headline.text if cover_headline else ""],
                ["", ""],
                ["Ringkasan Eksekutif (Poin-poin Slide 2)", combined_bullets_text]
            ]
            ws_cover.clear()
            ws_cover.update(values=cover_rows, range_name="A1:B11")

            # 2. Sheet: TPK_Hotel
            ws_tpk = get_or_create_ws("TPK_Hotel")
            tpk_total_yoy = fact_dict.get("TPK_TOTAL_YOY")
            tpk_total_mom = fact_dict.get("TPK_TOTAL_MOM")
            yoy_label = tpk_total_yoy.comparison.period_label if (tpk_total_yoy and tpk_total_yoy.comparison) else "T-12"
            mom_label = tpk_total_mom.comparison.period_label if (tpk_total_mom and tpk_total_mom.comparison) else "T-1"

            rows_config = [
                ("Bintang", "TPK_BINTANG_LEVEL", "TPK_BINTANG_YOY", "TPK_BINTANG_MOM"),
                ("Non bintang", "TPK_NONBINTANG_LEVEL", "TPK_NONBINTANG_YOY", "TPK_NONBINTANG_MOM"),
                ("Total", "TPK_TOTAL_LEVEL", "TPK_TOTAL_YOY", "TPK_TOTAL_MOM")
            ]

            tpk_table_rows = [
                ["TABEL DAN NARASI TINGKAT PENGHUNIAN KAMAR (TPK) HOTEL - KOTA TASIKMALAYA", "", "", "", "", ""],
                ["", "", "", "", "", ""],
                ["Klasifikasi Hotel", f"{yoy_label} (%)", f"{mom_label} (%)", f"{period_label} (%)", "Perubahan YoY (poin)", "Perubahan MoM (poin)"]
            ]

            for cat_label, lvl_code, yoy_code, mom_code in rows_config:
                f_lvl = fact_dict.get(lvl_code)
                f_yoy = fact_dict.get(yoy_code)
                f_mom = fact_dict.get(mom_code)
                c_yoy = f_yoy.comparison.previous_value if (f_yoy and f_yoy.comparison) else 0.0
                c_mom = f_mom.comparison.previous_value if (f_mom and f_mom.comparison) else 0.0
                c_curr = f_lvl.value.value if f_lvl else 0.0
                diff_yoy = f_yoy.comparison.change_value if (f_yoy and f_yoy.comparison) else 0.0
                diff_mom = f_mom.comparison.change_value if (f_mom and f_mom.comparison) else 0.0
                tpk_table_rows.append([cat_label, c_yoy, c_mom, c_curr, diff_yoy, diff_mom])

            tpk_table_rows.extend([
                ["Catatan: Range A3:F6 dapat di-copy dan dipaste ke Google Slides sebagai Linked Table.", "", "", "", "", ""],
                ["", "", "", "", "", ""],
                ["TEKS NARASI ANALISIS TPK LENGKAP (LINK KE TEXTBOX SLIDE 2 / SLIDE 3)", "", "", "", "", ""],
                [analisis_tpk.text if analisis_tpk else "", "", "", "", "", ""]
            ])
            ws_tpk.clear()
            ws_tpk.update(values=tpk_table_rows, range_name="A1:F10")

            # 3. Sheet: RLMT_Hotel
            ws_rlmt = get_or_create_ws("RLMT_Hotel")
            guest_rows = [
                ("Tamu Asing (Malam)", "RLMT_TOTAL_ASING_LEVEL", "RLMT_TOTAL_ASING_YOY", "RLMT_TOTAL_ASING_MOM"),
                ("Tamu Indonesia (Malam)", "RLMT_TOTAL_NUSANTARA_LEVEL", "RLMT_TOTAL_NUSANTARA_YOY", "RLMT_TOTAL_NUSANTARA_MOM"),
                ("Total Tamu (Malam)", "RLMT_TOTAL_LEVEL", "RLMT_TOTAL_YOY", "RLMT_TOTAL_MOM")
            ]
            class_rows = [
                ("Hotel Bintang (Malam)", "RLMT_BINTANG_LEVEL", "RLMT_BINTANG_YOY", "RLMT_BINTANG_MOM"),
                ("Hotel Nonbintang (Malam)", "RLMT_NONBINTANG_LEVEL", "RLMT_NONBINTANG_YOY", "RLMT_NONBINTANG_MOM"),
                ("Total Hotel (Malam)", "RLMT_TOTAL_LEVEL", "RLMT_TOTAL_YOY", "RLMT_TOTAL_MOM")
            ]

            rlmt_table_rows = [
                ["TABEL DAN NARASI RATA-RATA LAMA MENGINAP TAMU (RLMT) - KOTA TASIKMALAYA", "", "", "", "", ""],
                ["", "", "", "", "", ""],
                ["Tabel 1: RLMT Menurut Asal Tamu (Malam) - Linked Table Slide 4 Kanan", "", "", "", "", ""],
                ["Asal Tamu", f"{yoy_label}", f"{mom_label}", f"{period_label}", "Perubahan YoY", "Perubahan MoM"]
            ]
            for cat_label, lvl_code, yoy_code, mom_code in guest_rows:
                f_lvl = fact_dict.get(lvl_code) or fact_dict.get(lvl_code.replace("NUSANTARA", "INDONESIA")) or fact_dict.get(lvl_code.replace("_LEVEL", "_GABUNGAN_LEVEL"))
                f_yoy = fact_dict.get(yoy_code) or fact_dict.get(yoy_code.replace("NUSANTARA", "INDONESIA")) or fact_dict.get(yoy_code.replace("_YOY", "_GABUNGAN_YOY"))
                f_mom = fact_dict.get(mom_code) or fact_dict.get(mom_code.replace("NUSANTARA", "INDONESIA")) or fact_dict.get(mom_code.replace("_MOM", "_GABUNGAN_MOM"))
                c_yoy = f_yoy.comparison.previous_value if (f_yoy and f_yoy.comparison) else 0.0
                c_mom = f_mom.comparison.previous_value if (f_mom and f_mom.comparison) else 0.0
                c_curr = f_lvl.value.value if f_lvl else 0.0
                diff_yoy = f_yoy.comparison.change_value if (f_yoy and f_yoy.comparison) else 0.0
                diff_mom = f_mom.comparison.change_value if (f_mom and f_mom.comparison) else 0.0
                rlmt_table_rows.append([cat_label, c_yoy, c_mom, c_curr, diff_yoy, diff_mom])

            rlmt_table_rows.extend([
                ["", "", "", "", "", ""],
                ["Tabel 2: RLMT Menurut Klasifikasi Hotel (Malam) - Linked Table Slide 4 Kiri", "", "", "", "", ""],
                ["Klasifikasi Hotel", f"{yoy_label}", f"{mom_label}", f"{period_label}", "Perubahan YoY", "Perubahan MoM"]
            ])
            for cat_label, lvl_code, yoy_code, mom_code in class_rows:
                f_lvl = fact_dict.get(lvl_code) or fact_dict.get(lvl_code.replace("_LEVEL", "_GABUNGAN_LEVEL"))
                f_yoy = fact_dict.get(yoy_code) or fact_dict.get(yoy_code.replace("_YOY", "_GABUNGAN_YOY"))
                f_mom = fact_dict.get(mom_code) or fact_dict.get(mom_code.replace("_MOM", "_GABUNGAN_MOM"))
                c_yoy = f_yoy.comparison.previous_value if (f_yoy and f_yoy.comparison) else 0.0
                c_mom = f_mom.comparison.previous_value if (f_mom and f_mom.comparison) else 0.0
                c_curr = f_lvl.value.value if f_lvl else 0.0
                diff_yoy = f_yoy.comparison.change_value if (f_yoy and f_yoy.comparison) else 0.0
                diff_mom = f_mom.comparison.change_value if (f_mom and f_mom.comparison) else 0.0
                rlmt_table_rows.append([cat_label, c_yoy, c_mom, c_curr, diff_yoy, diff_mom])

            rlmt_table_rows.extend([
                ["", "", "", "", "", ""],
                ["Tabel 3: RLMT Menurut Asal Tamu dan Klasifikasi Hotel (Malam)", "", "", "", "", ""],
                ["Klasifikasi Hotel dan Asal Tamu", yoy_label, mom_label, period_label, "Perubahan YoY", "Perubahan MoM"],
            ])
            cross_rows = [
                ("Hotel Bintang - Tamu Asing", "RLMT_BINTANG_ASING"),
                ("Hotel Bintang - Tamu Indonesia", "RLMT_BINTANG_NUSANTARA"),
                ("Hotel Nonbintang - Tamu Asing", "RLMT_NONBINTANG_ASING"),
                ("Hotel Nonbintang - Tamu Indonesia", "RLMT_NONBINTANG_NUSANTARA"),
            ]
            for cat_label, fact_prefix in cross_rows:
                f_lvl = fact_dict.get(f"{fact_prefix}_LEVEL")
                f_yoy = fact_dict.get(f"{fact_prefix}_YOY")
                f_mom = fact_dict.get(f"{fact_prefix}_MOM")
                rlmt_table_rows.append([
                    cat_label,
                    f_yoy.comparison.previous_value if f_yoy and f_yoy.comparison else None,
                    f_mom.comparison.previous_value if f_mom and f_mom.comparison else None,
                    f_lvl.value.value if f_lvl else None,
                    f_yoy.comparison.change_value if f_yoy and f_yoy.comparison else None,
                    f_mom.comparison.change_value if f_mom and f_mom.comparison else None,
                ])

            combined_rlmt = ""
            if rlmt_sec_total: combined_rlmt += f"{rlmt_sec_total.text}\n\n"
            if rlmt_sec_tamu: combined_rlmt += f"{rlmt_sec_tamu.text}"

            rlmt_table_rows.extend([
                ["", "", "", "", "", ""],
                ["TEKS NARASI ANALISIS RLMT LENGKAP (LINK KE TEXTBOX SLIDE 4)", "", "", "", "", ""],
                [combined_rlmt.strip(), "", "", "", "", ""]
            ])
            ws_rlmt.clear()
            ws_rlmt.update(values=rlmt_table_rows, range_name=f"A1:F{len(rlmt_table_rows)}")

            # 4. Sheet: Data_Grafik_Tren
            ws_chart = get_or_create_ws("Data_Grafik_Tren")
            labels = (time_series_data or {}).get("labels", [])
            totals = (time_series_data or {}).get("total", [])
            bintangs = (time_series_data or {}).get("bintang", [])
            nonbintangs = (time_series_data or {}).get("nonbintang", [])

            chart_rows = [
                ["DATA DERET WAKTU 13 BULAN (SUMBER GRAFIK SLIDE 2 GOOGLE SLIDES)", "", "", ""],
                ["", "", "", ""],
                ["Bulan", "TPK Total (%)", "Hotel Bintang (%)", "Hotel Nonbintang (%)"]
            ]
            for i in range(len(labels)):
                chart_rows.append([labels[i], totals[i], bintangs[i], nonbintangs[i]])

            ws_chart.clear()
            ws_chart.update(values=chart_rows, range_name=f"A1:D{len(chart_rows)}")

            # 5. Sheet: Data_Grafik_RLMT
            ws_rlmt_chart = get_or_create_ws("Data_Grafik_RLMT")
            rlmt_data = (time_series_data or {}).get("rlmt", {})
            rlmt_labels = rlmt_data.get("labels", [])
            rlmt_chart_rows = [
                ["DATA DERET WAKTU RLMT UNTUK BRS DAN INFOGRAFIS", "", "", "", "", "", ""],
                ["", "", "", "", "", "", ""],
                ["Bulan", "Tamu Asing (malam)", "Tamu Indonesia (malam)", "", "Bulan", "Hotel Bintang (malam)", "Hotel Nonbintang (malam)"],
            ]
            for i, label in enumerate(rlmt_labels):
                rlmt_chart_rows.append([
                    label,
                    rlmt_data.get("asing", [])[i] if i < len(rlmt_data.get("asing", [])) else None,
                    rlmt_data.get("indonesia", [])[i] if i < len(rlmt_data.get("indonesia", [])) else None,
                    "",
                    label,
                    rlmt_data.get("bintang", [])[i] if i < len(rlmt_data.get("bintang", [])) else None,
                    rlmt_data.get("nonbintang", [])[i] if i < len(rlmt_data.get("nonbintang", [])) else None,
                ])
            ws_rlmt_chart.clear()
            ws_rlmt_chart.update(values=rlmt_chart_rows, range_name=f"A1:G{len(rlmt_chart_rows)}")

            # 6. Sheet: Kamus_Link_Slide
            ws_map = get_or_create_ws("Kamus_Link_Slide")
            map_rows = [
                ["PANDUAN PEMETAAN CELL GOOGLE SHEETS KE GOOGLE SLIDES", "", "", "", ""],
                ["Target Slide", "Elemen Slide", "Sheet Sumber", "Alamat Cell / Range", "Cara Menghubungkan ke Google Slides"],
                ["Slide 1 (Cover)", "Judul Utama Rilis", "Cover_Ringkasan", "B3", "Copy B3 -> Paste di Title Google Slide -> Link to spreadsheet"],
                ["Slide 1 (Cover)", "Nomor BRS & Tanggal Rilis", "Cover_Ringkasan", "B4:B5", "Copy B4 atau B5 -> Paste di Subtitle -> Link to spreadsheet"],
                ["Slide 1 (Cover)", "Headline Ringkasan BRS", "Cover_Ringkasan", "B9", "Copy B9 -> Paste di Textbox Cover -> Link to spreadsheet"],
                ["Slide 2 (Executive)", "Poin-Poin Ringkasan Eksekutif", "Cover_Ringkasan", "B11", "Copy B11 -> Paste di Textbox Slide 2 -> Link to spreadsheet"],
                ["Slide 3 (TPK)", "Grafik Tren 13 Bulan (Native Chart)", "Data_Grafik_Tren", "Objek Chart di F3", "Di Google Slides: Insert > Chart > From Sheets -> Pilih chart ini (atau Copy Chart -> Paste Link)"],
                ["Slide 4 (TPK Detail)", "Tabel Data TPK 3 Periode (Styled Table)", "TPK_Hotel", "A3:F6", "Copy range A3:F6 -> Paste di Slide 4 -> Link to spreadsheet"],
                ["Slide 4 (TPK Detail)", "Narasi Analisis TPK Lengkap", "TPK_Hotel", "A10", "Copy A10 -> Paste di Textbox Analisis -> Link to spreadsheet"],
                ["Slide 4 (RLMT Detail)", "Tabel RLMT Asal Tamu (Styled Table)", "RLMT_Hotel", "A4:F7", "Copy range A4:F7 -> Paste di Slide 4 Kanan -> Link to spreadsheet"],
                ["Slide 4 (RLMT Detail)", "Tabel RLMT Klasifikasi Hotel (Styled Table)", "RLMT_Hotel", "A10:F13", "Copy range A10:F13 -> Paste di Slide 4 Kiri -> Link to spreadsheet"],
                ["Slide 4 (RLMT Detail)", "RLMT Asing/Indonesia menurut Hotel", "RLMT_Hotel", "A16:F20", "Copy range A16:F20 -> Paste ke tabel RLMT silang -> Link to spreadsheet"],
                ["Slide 4 (RLMT Grafik)", "Grafik RLMT Menurut Asal Tamu", "Data_Grafik_RLMT", "Grafik di I3", "Insert > Chart > From Sheets -> Pilih grafik RLMT asal tamu -> Link"],
                ["Slide 4 (RLMT Grafik)", "Grafik RLMT Menurut Klasifikasi Hotel", "Data_Grafik_RLMT", "Grafik di I22", "Insert > Chart > From Sheets -> Pilih grafik RLMT klasifikasi -> Link"],
                ["Slide 4 (RLMT Detail)", "Narasi Analisis RLMT Lengkap", "RLMT_Hotel", "A23", "Copy A23 -> Paste di Textbox Slide 4 -> Link to spreadsheet"]
            ]
            ws_map.clear()
            ws_map.update(values=map_rows, range_name=f"A1:E{len(map_rows)}")

            # Apply professional styling and native chart
            self._apply_google_sheets_styling_and_chart(
                ss=ss,
                ws_cover=ws_cover,
                ws_tpk=ws_tpk,
                ws_rlmt=ws_rlmt,
                ws_chart=ws_chart,
                num_chart_rows=len(chart_rows),
                ws_rlmt_chart=ws_rlmt_chart,
                num_rlmt_chart_rows=len(rlmt_chart_rows)
            )

            return {
                "success": True,
                "spreadsheet_id": ss.id,
                "spreadsheet_url": ss.url,
                "title": ss.title,
                "sheets_updated": ["Cover_Ringkasan", "TPK_Hotel", "RLMT_Hotel", "Data_Grafik_Tren", "Data_Grafik_RLMT", "Kamus_Link_Slide"],
                "chart_created": len(labels) > 1 or len(rlmt_labels) > 1
            }
        except Exception as e:
            return {
                "success": False,
                "error": str(e)
            }

    def _apply_google_sheets_styling_and_chart(
        self,
        ss,
        ws_cover,
        ws_tpk,
        ws_rlmt,
        ws_chart,
        num_chart_rows: int,
        ws_rlmt_chart,
        num_rlmt_chart_rows: int,
    ):
        """
        Applies BPS-standard styling (background, borders, bold headers) and embeds a native Google Sheets Line Chart.
        """
        try:
            requests = []
            c_blue = {"red": 0.008, "green": 0.518, "blue": 0.780}   # #0284c7 BPS Blue
            c_navy = {"red": 0.0, "green": 0.169, "blue": 0.286}     # #002b49 Deep Navy
            c_white = {"red": 1.0, "green": 1.0, "blue": 1.0}
            c_zebra = {"red": 0.97, "green": 0.98, "blue": 0.99}    # #f8fafc
            c_total = {"red": 0.94, "green": 0.96, "blue": 0.98}    # #f1f5f9
            border_light = {"style": "SOLID", "color": {"red": 0.85, "green": 0.85, "blue": 0.85}}
            border_header = {"style": "SOLID", "color": {"red": 0.7, "green": 0.7, "blue": 0.7}}

            # 1. Format TPK_Hotel (A3:F6)
            tpk_id = ws_tpk.id
            requests.append({
                "repeatCell": {
                    "range": {"sheetId": tpk_id, "startRowIndex": 2, "endRowIndex": 3, "startColumnIndex": 0, "endColumnIndex": 6},
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": c_blue,
                            "textFormat": {"bold": True, "foregroundColor": c_white, "fontSize": 10},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE"
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)"
                }
            })
            for r_idx in range(3, 6):
                bg = c_total if r_idx == 5 else (c_zebra if r_idx % 2 == 1 else c_white)
                requests.append({
                    "repeatCell": {
                        "range": {"sheetId": tpk_id, "startRowIndex": r_idx, "endRowIndex": r_idx + 1, "startColumnIndex": 0, "endColumnIndex": 6},
                        "cell": {
                            "userEnteredFormat": {
                                "backgroundColor": bg,
                                "textFormat": {"bold": (r_idx == 5), "fontSize": 10},
                                "verticalAlignment": "MIDDLE"
                            }
                        },
                        "fields": "userEnteredFormat(backgroundColor,textFormat,verticalAlignment)"
                    }
                })
            requests.append({
                "updateBorders": {
                    "range": {"sheetId": tpk_id, "startRowIndex": 2, "endRowIndex": 6, "startColumnIndex": 0, "endColumnIndex": 6},
                    "top": border_header, "bottom": border_header, "left": border_header, "right": border_header,
                    "innerHorizontal": border_light, "innerVertical": border_light
                }
            })

            # 2. Format RLMT_Hotel
            rlmt_id = ws_rlmt.id
            requests.append({
                "repeatCell": {
                    "range": {"sheetId": rlmt_id, "startRowIndex": 3, "endRowIndex": 4, "startColumnIndex": 0, "endColumnIndex": 6},
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": c_navy,
                            "textFormat": {"bold": True, "foregroundColor": c_white, "fontSize": 10},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE"
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)"
                }
            })
            requests.append({
                "updateBorders": {
                    "range": {"sheetId": rlmt_id, "startRowIndex": 3, "endRowIndex": 7, "startColumnIndex": 0, "endColumnIndex": 6},
                    "top": border_header, "bottom": border_header, "left": border_header, "right": border_header,
                    "innerHorizontal": border_light, "innerVertical": border_light
                }
            })
            requests.append({
                "repeatCell": {
                    "range": {"sheetId": rlmt_id, "startRowIndex": 9, "endRowIndex": 10, "startColumnIndex": 0, "endColumnIndex": 6},
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": c_navy,
                            "textFormat": {"bold": True, "foregroundColor": c_white, "fontSize": 10},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE"
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)"
                }
            })
            requests.append({
                "updateBorders": {
                    "range": {"sheetId": rlmt_id, "startRowIndex": 9, "endRowIndex": 13, "startColumnIndex": 0, "endColumnIndex": 6},
                    "top": border_header, "bottom": border_header, "left": border_header, "right": border_header,
                    "innerHorizontal": border_light, "innerVertical": border_light
                }
            })
            requests.append({
                "repeatCell": {
                    "range": {"sheetId": rlmt_id, "startRowIndex": 15, "endRowIndex": 16, "startColumnIndex": 0, "endColumnIndex": 6},
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": c_navy,
                            "textFormat": {"bold": True, "foregroundColor": c_white, "fontSize": 10},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE"
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)"
                }
            })
            requests.append({
                "updateBorders": {
                    "range": {"sheetId": rlmt_id, "startRowIndex": 15, "endRowIndex": 20, "startColumnIndex": 0, "endColumnIndex": 6},
                    "top": border_header, "bottom": border_header, "left": border_header, "right": border_header,
                    "innerHorizontal": border_light, "innerVertical": border_light
                }
            })

            # 3. Format chart data tables
            chart_sheet_id = ws_chart.id
            requests.append({
                "repeatCell": {
                    "range": {"sheetId": chart_sheet_id, "startRowIndex": 2, "endRowIndex": 3, "startColumnIndex": 0, "endColumnIndex": 4},
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": c_navy,
                            "textFormat": {"bold": True, "foregroundColor": c_white, "fontSize": 10},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE"
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)"
                }
            })
            requests.append({
                "updateBorders": {
                    "range": {"sheetId": chart_sheet_id, "startRowIndex": 2, "endRowIndex": num_chart_rows, "startColumnIndex": 0, "endColumnIndex": 4},
                    "top": border_header, "bottom": border_header, "left": border_header, "right": border_header,
                    "innerHorizontal": border_light, "innerVertical": border_light
                }
            })

            rlmt_chart_sheet_id = ws_rlmt_chart.id
            for start_col in (0, 4):
                requests.append({
                    "repeatCell": {
                        "range": {
                            "sheetId": rlmt_chart_sheet_id,
                            "startRowIndex": 2,
                            "endRowIndex": 3,
                            "startColumnIndex": start_col,
                            "endColumnIndex": start_col + 3,
                        },
                        "cell": {
                            "userEnteredFormat": {
                                "backgroundColor": c_navy,
                                "textFormat": {"bold": True, "foregroundColor": c_white, "fontSize": 10},
                                "horizontalAlignment": "CENTER",
                                "verticalAlignment": "MIDDLE",
                            }
                        },
                        "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)",
                    }
                })
                requests.append({
                    "updateBorders": {
                        "range": {
                            "sheetId": rlmt_chart_sheet_id,
                            "startRowIndex": 2,
                            "endRowIndex": num_rlmt_chart_rows,
                            "startColumnIndex": start_col,
                            "endColumnIndex": start_col + 3,
                        },
                        "top": border_header,
                        "bottom": border_header,
                        "left": border_header,
                        "right": border_header,
                        "innerHorizontal": border_light,
                        "innerVertical": border_light,
                    }
                })

            metadata = ss.fetch_sheet_metadata()
            chart_sheet_ids = {chart_sheet_id, rlmt_chart_sheet_id}
            for sheet in metadata.get("sheets", []):
                if sheet.get("properties", {}).get("sheetId") in chart_sheet_ids:
                    for chart in sheet.get("charts", []):
                        chart_id = chart.get("chartId")
                        if chart_id is not None:
                            requests.append({"deleteEmbeddedObject": {"objectId": chart_id}})

            # Add Native Line Chart
            if num_chart_rows > 3:
                requests.append({
                    "addChart": {
                        "chart": {
                            "spec": {
                                "title": "Tren Perkembangan TPK Hotel di Kota Tasikmalaya (13 Bulan Terakhir)",
                                "basicChart": {
                                    "chartType": "LINE",
                                    "legendPosition": "TOP_LEGEND",
                                    "axis": [
                                        {"position": "BOTTOM_AXIS", "title": "Bulan"},
                                        {"position": "LEFT_AXIS", "title": "TPK (%)"}
                                    ],
                                    "domains": [
                                        {
                                            "domain": {
                                                "sourceRange": {
                                                    "sources": [
                                                        {
                                                            "sheetId": chart_sheet_id,
                                                            "startRowIndex": 2,
                                                            "endRowIndex": num_chart_rows,
                                                            "startColumnIndex": 0,
                                                            "endColumnIndex": 1
                                                        }
                                                    ]
                                                }
                                            }
                                        }
                                    ],
                                    "series": [
                                        {
                                            "series": {
                                                "sourceRange": {
                                                    "sources": [
                                                        {
                                                            "sheetId": chart_sheet_id,
                                                            "startRowIndex": 2,
                                                            "endRowIndex": num_chart_rows,
                                                            "startColumnIndex": 1,
                                                            "endColumnIndex": 2
                                                        }
                                                    ]
                                                }
                                            },
                                            "targetAxis": "LEFT_AXIS"
                                        },
                                        {
                                            "series": {
                                                "sourceRange": {
                                                    "sources": [
                                                        {
                                                            "sheetId": chart_sheet_id,
                                                            "startRowIndex": 2,
                                                            "endRowIndex": num_chart_rows,
                                                            "startColumnIndex": 2,
                                                            "endColumnIndex": 3
                                                        }
                                                    ]
                                                }
                                            },
                                            "targetAxis": "LEFT_AXIS"
                                        },
                                        {
                                            "series": {
                                                "sourceRange": {
                                                    "sources": [
                                                        {
                                                            "sheetId": chart_sheet_id,
                                                            "startRowIndex": 2,
                                                            "endRowIndex": num_chart_rows,
                                                            "startColumnIndex": 3,
                                                            "endColumnIndex": 4
                                                        }
                                                    ]
                                                }
                                            },
                                            "targetAxis": "LEFT_AXIS"
                                        }
                                    ],
                                    "headerCount": 1
                                }
                            },
                            "position": {
                                "overlayPosition": {
                                    "anchorCell": {
                                        "sheetId": chart_sheet_id,
                                        "rowIndex": 2,
                                        "columnIndex": 5
                                    },
                                    "widthPixels": 650,
                                    "heightPixels": 380
                                }
                            }
                        }
                    }
                })

            def rlmt_chart_request(title: str, start_col: int, anchor_row: int) -> Dict[str, Any]:
                return {
                    "addChart": {
                        "chart": {
                            "spec": {
                                "title": title,
                                "basicChart": {
                                    "chartType": "LINE",
                                    "legendPosition": "TOP_LEGEND",
                                    "axis": [
                                        {"position": "BOTTOM_AXIS", "title": "Bulan"},
                                        {"position": "LEFT_AXIS", "title": "Rata-rata lama menginap (malam)"},
                                    ],
                                    "domains": [{
                                        "domain": {"sourceRange": {"sources": [{
                                            "sheetId": rlmt_chart_sheet_id,
                                            "startRowIndex": 2,
                                            "endRowIndex": num_rlmt_chart_rows,
                                            "startColumnIndex": start_col,
                                            "endColumnIndex": start_col + 1,
                                        }]}}
                                    }],
                                    "series": [{
                                        "series": {"sourceRange": {"sources": [{
                                            "sheetId": rlmt_chart_sheet_id,
                                            "startRowIndex": 2,
                                            "endRowIndex": num_rlmt_chart_rows,
                                            "startColumnIndex": start_col + offset,
                                            "endColumnIndex": start_col + offset + 1,
                                        }]}},
                                        "targetAxis": "LEFT_AXIS",
                                    } for offset in (1, 2)],
                                    "headerCount": 1,
                                },
                            },
                            "position": {
                                "overlayPosition": {
                                    "anchorCell": {
                                        "sheetId": rlmt_chart_sheet_id,
                                        "rowIndex": anchor_row,
                                        "columnIndex": 8,
                                    },
                                    "widthPixels": 650,
                                    "heightPixels": 380,
                                }
                            },
                        }
                    }
                }

            if num_rlmt_chart_rows > 4:
                requests.append(rlmt_chart_request("RLMT Menurut Asal Tamu", 0, 2))
                requests.append(rlmt_chart_request("RLMT Menurut Klasifikasi Hotel", 4, 21))

            if requests:
                ss.batch_update({"requests": requests})
        except Exception as err:
            raise RuntimeError(f"Failed to apply Google Sheets styling/chart: {err}") from err
