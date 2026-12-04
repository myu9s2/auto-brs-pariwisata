"""
Template Mapping Engine.
Maps verified report data to exact presentation elements in the official BRS PowerPoint template.
"""

from typing import Dict, Any, List, Optional
from schemas.contracts import VerifiedReportObject, FactJSON
from domain.nlg.nlg_adapter import format_id_num


class TemplateMapper:
    """
    Transforms a VerifiedReportObject into a structured payload for PPTX presentation rendering
    matching the 7-slide layout of BRS_Pariwisata_2026_07.pptx.
    """

    def map_to_presentation_payload(self, report: VerifiedReportObject) -> Dict[str, Any]:
        meta = report.metadata
        period_label = meta.get("period_label", "Juli 2026")
        period_code = meta.get("period", "2026-07")
        release_date = meta.get("release_date", "1 September 2026")
        release_no = meta.get("release_no", "No. 19/09/3278/Th.XXIX")
        region = meta.get("region", "Kota Tasikmalaya")

        full_release_title = f"{release_no}, {release_date}"
        slide_header = f"Perkembangan Tingkat Penghunian Kamar Hotel di {region}, {period_label} BRS {release_no}, {release_date}"
        report_title = f"Perkembangan Tingkat Penghunian Kamar Hotel di {region}, {period_label}"

        # Organize facts by fact_code
        fact_dict: Dict[str, FactJSON] = {f.fact_code: f for f in report.facts}

        # Organize narrative sections by section_code
        sec_dict = {s.section_code: s for s in report.sections}

        # 1. Slide 1 Elements (Cover, QR code updated by user)
        cover_headline = sec_dict.get("COVER_HEADLINE")
        slide1_text = cover_headline.text if cover_headline else ""

        # 2. Slide 2 Elements (Executive Summary & Key Bullets)
        exec_bullets = sec_dict.get("EXECUTIVE_BULLETS")
        slide2_bullets = exec_bullets.bullets if (exec_bullets and exec_bullets.bullets) else (
            exec_bullets.text.split("\n") if exec_bullets else []
        )

        # 3. Slide 3 Elements (Analisis TPK & Chart Tren 13 Bulan)
        analisis_tpk = sec_dict.get("ANALISIS_TPK")
        slide3_tpk_narrative = (
            f"A. Tingkat Penghunian Kamar Hotel\n\n"
            f"{analisis_tpk.text if analisis_tpk else ''}"
        )

        # 4. Slide 4 Elements (Tabel 1 TPK, Tabel 2 RLMT, dan Narasi Analisis RLMT)
        tpk_bintang_lvl = fact_dict.get("TPK_BINTANG_LEVEL")
        tpk_bintang_mom = fact_dict.get("TPK_BINTANG_MOM")
        tpk_bintang_yoy = fact_dict.get("TPK_BINTANG_YOY")

        tpk_nonbintang_lvl = fact_dict.get("TPK_NONBINTANG_LEVEL")
        tpk_nonbintang_mom = fact_dict.get("TPK_NONBINTANG_MOM")
        tpk_nonbintang_yoy = fact_dict.get("TPK_NONBINTANG_YOY")

        tpk_total_lvl = fact_dict.get("TPK_TOTAL_LEVEL")
        tpk_total_mom = fact_dict.get("TPK_TOTAL_MOM")
        tpk_total_yoy = fact_dict.get("TPK_TOTAL_YOY")

        # Period headers
        yoy_label = tpk_total_yoy.comparison.period_label if (tpk_total_yoy and tpk_total_yoy.comparison) else "Juli 2025"
        mom_label = tpk_total_mom.comparison.period_label if (tpk_total_mom and tpk_total_mom.comparison) else "Juni 2026"
        curr_label = period_label

        table1_data = {
            "headers": [yoy_label, mom_label, curr_label, f"Perubahan {curr_label}\nterhadap {yoy_label} (poin)", f"Perubahan {curr_label}\nterhadap {mom_label} (poin)"],
            "rows": [
                {
                    "category": "Bintang",
                    "t_minus_12": format_id_num(tpk_bintang_yoy.comparison.previous_value if (tpk_bintang_yoy and tpk_bintang_yoy.comparison) else None),
                    "t_minus_1": format_id_num(tpk_bintang_mom.comparison.previous_value if (tpk_bintang_mom and tpk_bintang_mom.comparison) else None),
                    "current": format_id_num(tpk_bintang_lvl.value.value if tpk_bintang_lvl else None),
                    "yoy_change": format_id_num(tpk_bintang_yoy.comparison.change_value if (tpk_bintang_yoy and tpk_bintang_yoy.comparison) else None),
                    "mom_change": format_id_num(tpk_bintang_mom.comparison.change_value if (tpk_bintang_mom and tpk_bintang_mom.comparison) else None),
                },
                {
                    "category": "Non bintang",
                    "t_minus_12": format_id_num(tpk_nonbintang_yoy.comparison.previous_value if (tpk_nonbintang_yoy and tpk_nonbintang_yoy.comparison) else None),
                    "t_minus_1": format_id_num(tpk_nonbintang_mom.comparison.previous_value if (tpk_nonbintang_mom and tpk_nonbintang_mom.comparison) else None),
                    "current": format_id_num(tpk_nonbintang_lvl.value.value if tpk_nonbintang_lvl else None),
                    "yoy_change": format_id_num(tpk_nonbintang_yoy.comparison.change_value if (tpk_nonbintang_yoy and tpk_nonbintang_yoy.comparison) else None),
                    "mom_change": format_id_num(tpk_nonbintang_mom.comparison.change_value if (tpk_nonbintang_mom and tpk_nonbintang_mom.comparison) else None),
                },
                {
                    "category": "Total",
                    "t_minus_12": format_id_num(tpk_total_yoy.comparison.previous_value if (tpk_total_yoy and tpk_total_yoy.comparison) else None),
                    "t_minus_1": format_id_num(tpk_total_mom.comparison.previous_value if (tpk_total_mom and tpk_total_mom.comparison) else None),
                    "current": format_id_num(tpk_total_lvl.value.value if tpk_total_lvl else None),
                    "yoy_change": format_id_num(tpk_total_yoy.comparison.change_value if (tpk_total_yoy and tpk_total_yoy.comparison) else None),
                    "mom_change": format_id_num(tpk_total_mom.comparison.change_value if (tpk_total_mom and tpk_total_mom.comparison) else None),
                }
            ]
        }

        rlmt_as_y = fact_dict.get("RLMT_TOTAL_ASING_YOY")
        rlmt_as_m = fact_dict.get("RLMT_TOTAL_ASING_MOM")
        rlmt_as_lvl = fact_dict.get("RLMT_TOTAL_ASING_LEVEL")

        rlmt_id_y = fact_dict.get("RLMT_TOTAL_NUSANTARA_YOY")
        rlmt_id_m = fact_dict.get("RLMT_TOTAL_NUSANTARA_MOM")
        rlmt_id_lvl = fact_dict.get("RLMT_TOTAL_NUSANTARA_LEVEL")

        rlmt_tot_y = fact_dict.get("RLMT_TOTAL_YOY") or fact_dict.get("RLMT_TOTAL_GABUNGAN_YOY")
        rlmt_tot_m = fact_dict.get("RLMT_TOTAL_MOM") or fact_dict.get("RLMT_TOTAL_GABUNGAN_MOM")
        rlmt_tot_lvl = fact_dict.get("RLMT_TOTAL_LEVEL") or fact_dict.get("RLMT_TOTAL_GABUNGAN_LEVEL")

        table2_data = {
            "headers": [yoy_label, mom_label, curr_label],
            "rows": [
                {
                    "category": "Asing",
                    "t_minus_12": format_id_num(rlmt_as_y.comparison.previous_value if (rlmt_as_y and rlmt_as_y.comparison) else None),
                    "t_minus_1": format_id_num(rlmt_as_m.comparison.previous_value if (rlmt_as_m and rlmt_as_m.comparison) else None),
                    "current": format_id_num(rlmt_as_lvl.value.value if rlmt_as_lvl else None),
                },
                {
                    "category": "Indonesia",
                    "t_minus_12": format_id_num(rlmt_id_y.comparison.previous_value if (rlmt_id_y and rlmt_id_y.comparison) else None),
                    "t_minus_1": format_id_num(rlmt_id_m.comparison.previous_value if (rlmt_id_m and rlmt_id_m.comparison) else None),
                    "current": format_id_num(rlmt_id_lvl.value.value if rlmt_id_lvl else None),
                },
                {
                    "category": "Total",
                    "t_minus_12": format_id_num(rlmt_tot_y.comparison.previous_value if (rlmt_tot_y and rlmt_tot_y.comparison) else None),
                    "t_minus_1": format_id_num(rlmt_tot_m.comparison.previous_value if (rlmt_tot_m and rlmt_tot_m.comparison) else None),
                    "current": format_id_num(rlmt_tot_lvl.value.value if rlmt_tot_lvl else None),
                }
            ]
        }

        analisis_rlmt_tot = sec_dict.get("ANALISIS_RLMT_TOTAL")
        analisis_rlmt_tamu = sec_dict.get("ANALISIS_RLMT_TAMU")

        slide4_rlmt_total_narrative = (
            f"{analisis_rlmt_tot.text if analisis_rlmt_tot else ''}\n"
            f"Tabel 2 Rata-Rata Lama Menginap Tamu Asing dan Indonesia Hotel Bintang dan Nonbintang"
        )
        slide4_rlmt_tamu_narrative = analisis_rlmt_tamu.text if analisis_rlmt_tamu else ""

        return {
            "metadata": meta,
            "period_code": period_code,
            "period_label": period_label,
            "report_title": report_title,
            "release_no": release_no,
            "release_date": release_date,
            "full_release_title": full_release_title,
            "slide_header": slide_header,
            "slide1": {
                "release_header": full_release_title,
                "title": report_title,
                "headline_text": slide1_text,
            },
            "slide2": {
                "slide_header": slide_header,
                "bullets": slide2_bullets
            },
            "slide3": {
                "slide_header": slide_header,
                "title_sub": "A. Tingkat Penghunian Kamar Hotel",
                "tpk_narrative": slide3_tpk_narrative,
                "chart_title": f"Gambar 1 Perkembangan Tingkat Penghunian Kamar (TPK) Hotel di {region},",
                "chart_subtitle": f"{yoy_label} - {curr_label} (%)",
            },
            "slide4": {
                "slide_header": slide_header,
                "table1_title": f"Tabel 1 Tingkat Penghunian Kamar (TPK) Hotel di {region}",
                "table1": table1_data,
                "table2_title": "Tabel 2 Rata-Rata Lama Menginap Tamu Asing dan Indonesia Hotel Bintang dan Nonbintang",
                "table2": table2_data,
                "rlmt_total_narrative": slide4_rlmt_total_narrative,
                "rlmt_tamu_narrative": slide4_rlmt_tamu_narrative,
            },
            "slide5": {
                "slide_header": slide_header,
                "infographic_title": f"Infografis Perkembangan Tingkat Penghunian Kamar Hotel {curr_label} di {region}",
            },
            "slide6": {
                "slide_header": slide_header,
            },
            "slide7": {
                "slide_header": slide_header,
                "contact_name": meta.get("head_name", "Agung Hartadi, S.ST.,M.E"),
                "contact_title": meta.get("head_title", "Kepala BPS Kota Tasikmalaya"),
                "contact_phone": meta.get("phone", "(0265) 346022"),
                "contact_email": meta.get("email", "bps3278@bps.go.id"),
            }
        }
        meta = report.metadata
        period_label = meta.get("period_label", "Juli 2026")
        period_code = meta.get("period", "2026-07")
        release_date = meta.get("release_date", "1 September 2026")
        release_no = meta.get("release_no", "No. 19/09/3278/Th.XXIX")
        region = meta.get("region", "Kota Tasikmalaya")

        full_release_title = f"{release_no}, {release_date}"
        slide_header = f"Perkembangan Tingkat Penghunian Kamar Hotel di {region}, {period_label} BRS {release_no}, {release_date}"
        report_title = f"Perkembangan Tingkat Penghunian Kamar Hotel di {region}, {period_label}"

        # Organize facts by fact_code
        fact_dict: Dict[str, FactJSON] = {f.fact_code: f for f in report.facts}

        # Organize narrative sections by section_code
        sec_dict = {s.section_code: s for s in report.sections}

        # 1. Slide 1 Elements
        cover_headline = sec_dict.get("COVER_HEADLINE")
        slide1_text = cover_headline.text if cover_headline else ""

        # 2. Slide 2 Elements
        analisis_tpk = sec_dict.get("ANALISIS_TPK")
        exec_bullets = sec_dict.get("EXECUTIVE_BULLETS")

        slide2_tpk_narrative = (
            f"A. Tingkat Penghunian Kamar Hotel\n\n"
            f"{analisis_tpk.text if analisis_tpk else ''}"
        )
        slide2_bullets = exec_bullets.bullets if (exec_bullets and exec_bullets.bullets) else (
            exec_bullets.text.split("\n") if exec_bullets else []
        )

        # 3. Slide 3 Table 1: TPK Data
        tpk_bintang_lvl = fact_dict.get("TPK_BINTANG_LEVEL")
        tpk_bintang_mom = fact_dict.get("TPK_BINTANG_MOM")
        tpk_bintang_yoy = fact_dict.get("TPK_BINTANG_YOY")

        tpk_nonbintang_lvl = fact_dict.get("TPK_NONBINTANG_LEVEL")
        tpk_nonbintang_mom = fact_dict.get("TPK_NONBINTANG_MOM")
        tpk_nonbintang_yoy = fact_dict.get("TPK_NONBINTANG_YOY")

        tpk_total_lvl = fact_dict.get("TPK_TOTAL_LEVEL")
        tpk_total_mom = fact_dict.get("TPK_TOTAL_MOM")
        tpk_total_yoy = fact_dict.get("TPK_TOTAL_YOY")

        # Period headers
        yoy_label = tpk_total_yoy.comparison.period_label if (tpk_total_yoy and tpk_total_yoy.comparison) else "Juli 2025"
        mom_label = tpk_total_mom.comparison.period_label if (tpk_total_mom and tpk_total_mom.comparison) else "Juni 2026"
        curr_label = period_label

        table1_data = {
            "headers": [yoy_label, mom_label, curr_label, f"Perubahan {curr_label}\nterhadap {yoy_label} (poin)", f"Perubahan {curr_label}\nterhadap {mom_label} (poin)"],
            "rows": [
                {
                    "category": "Bintang",
                    "t_minus_12": format_id_num(tpk_bintang_yoy.comparison.previous_value if (tpk_bintang_yoy and tpk_bintang_yoy.comparison) else None),
                    "t_minus_1": format_id_num(tpk_bintang_mom.comparison.previous_value if (tpk_bintang_mom and tpk_bintang_mom.comparison) else None),
                    "current": format_id_num(tpk_bintang_lvl.value.value if tpk_bintang_lvl else None),
                    "yoy_change": format_id_num(tpk_bintang_yoy.comparison.change_value if (tpk_bintang_yoy and tpk_bintang_yoy.comparison) else None),
                    "mom_change": format_id_num(tpk_bintang_mom.comparison.change_value if (tpk_bintang_mom and tpk_bintang_mom.comparison) else None),
                },
                {
                    "category": "Non bintang",
                    "t_minus_12": format_id_num(tpk_nonbintang_yoy.comparison.previous_value if (tpk_nonbintang_yoy and tpk_nonbintang_yoy.comparison) else None),
                    "t_minus_1": format_id_num(tpk_nonbintang_mom.comparison.previous_value if (tpk_nonbintang_mom and tpk_nonbintang_mom.comparison) else None),
                    "current": format_id_num(tpk_nonbintang_lvl.value.value if tpk_nonbintang_lvl else None),
                    "yoy_change": format_id_num(tpk_nonbintang_yoy.comparison.change_value if (tpk_nonbintang_yoy and tpk_nonbintang_yoy.comparison) else None),
                    "mom_change": format_id_num(tpk_nonbintang_mom.comparison.change_value if (tpk_nonbintang_mom and tpk_nonbintang_mom.comparison) else None),
                },
                {
                    "category": "Total",
                    "t_minus_12": format_id_num(tpk_total_yoy.comparison.previous_value if (tpk_total_yoy and tpk_total_yoy.comparison) else None),
                    "t_minus_1": format_id_num(tpk_total_mom.comparison.previous_value if (tpk_total_mom and tpk_total_mom.comparison) else None),
                    "current": format_id_num(tpk_total_lvl.value.value if tpk_total_lvl else None),
                    "yoy_change": format_id_num(tpk_total_yoy.comparison.change_value if (tpk_total_yoy and tpk_total_yoy.comparison) else None),
                    "mom_change": format_id_num(tpk_total_mom.comparison.change_value if (tpk_total_mom and tpk_total_mom.comparison) else None),
                }
            ]
        }

        # 4. Slide 3 Table 2: RLMT Data
        rlmt_as_y = fact_dict.get("RLMT_TOTAL_ASING_YOY")
        rlmt_as_m = fact_dict.get("RLMT_TOTAL_ASING_MOM")
        rlmt_as_lvl = fact_dict.get("RLMT_TOTAL_ASING_LEVEL")

        rlmt_id_y = fact_dict.get("RLMT_TOTAL_NUSANTARA_YOY")
        rlmt_id_m = fact_dict.get("RLMT_TOTAL_NUSANTARA_MOM")
        rlmt_id_lvl = fact_dict.get("RLMT_TOTAL_NUSANTARA_LEVEL")

        rlmt_tot_y = fact_dict.get("RLMT_TOTAL_YOY") or fact_dict.get("RLMT_TOTAL_GABUNGAN_YOY")
        rlmt_tot_m = fact_dict.get("RLMT_TOTAL_MOM") or fact_dict.get("RLMT_TOTAL_GABUNGAN_MOM")
        rlmt_tot_lvl = fact_dict.get("RLMT_TOTAL_LEVEL") or fact_dict.get("RLMT_TOTAL_GABUNGAN_LEVEL")

        table2_data = {
            "headers": [yoy_label, mom_label, curr_label],
            "rows": [
                {
                    "category": "Asing",
                    "t_minus_12": format_id_num(rlmt_as_y.comparison.previous_value if (rlmt_as_y and rlmt_as_y.comparison) else None),
                    "t_minus_1": format_id_num(rlmt_as_m.comparison.previous_value if (rlmt_as_m and rlmt_as_m.comparison) else None),
                    "current": format_id_num(rlmt_as_lvl.value.value if rlmt_as_lvl else None),
                },
                {
                    "category": "Indonesia",
                    "t_minus_12": format_id_num(rlmt_id_y.comparison.previous_value if (rlmt_id_y and rlmt_id_y.comparison) else None),
                    "t_minus_1": format_id_num(rlmt_id_m.comparison.previous_value if (rlmt_id_m and rlmt_id_m.comparison) else None),
                    "current": format_id_num(rlmt_id_lvl.value.value if rlmt_id_lvl else None),
                },
                {
                    "category": "Total",
                    "t_minus_12": format_id_num(rlmt_tot_y.comparison.previous_value if (rlmt_tot_y and rlmt_tot_y.comparison) else None),
                    "t_minus_1": format_id_num(rlmt_tot_m.comparison.previous_value if (rlmt_tot_m and rlmt_tot_m.comparison) else None),
                    "current": format_id_num(rlmt_tot_lvl.value.value if rlmt_tot_lvl else None),
                }
            ]
        }

        # Slide 3 Narratives
        analisis_rlmt_tot = sec_dict.get("ANALISIS_RLMT_TOTAL")
        analisis_rlmt_tamu = sec_dict.get("ANALISIS_RLMT_TAMU")

        slide3_rlmt_total_narrative = (
            f"{analisis_rlmt_tot.text if analisis_rlmt_tot else ''}\n\n"
            f"Tabel 2 Rata-Rata Lama Menginap Tamu Asing dan Indonesia Hotel Bintang dan Nonbintang"
        )
        slide3_rlmt_tamu_narrative = analisis_rlmt_tamu.text if analisis_rlmt_tamu else ""

        return {
            "metadata": meta,
            "period_code": period_code,
            "period_label": period_label,
            "report_title": report_title,
            "release_no": release_no,
            "release_date": release_date,
            "full_release_title": full_release_title,
            "slide_header": slide_header,
            "slide1": {
                "release_header": full_release_title,
                "title": report_title,
                "headline_text": slide1_text,
            },
            "slide2": {
                "slide_header": slide_header,
                "title_sub": f"A. Tingkat Penghunian Kamar Hotel",
                "tpk_narrative": slide2_tpk_narrative,
                "chart_title": f"Gambar 1 Perkembangan Tingkat Penghunian Kamar (TPK) Hotel di {region},",
                "chart_subtitle": f"{yoy_label} - {curr_label} (%)",
                "bullets": slide2_bullets
            },
            "slide3": {
                "slide_header": slide_header,
                "table1_title": f"Tabel 1 Tingkat Penghunian Kamar (TPK) Hotel di {region}",
                "table1": table1_data,
                "rlmt_total_narrative": slide3_rlmt_total_narrative,
                "table2_title": f"Tabel 2 Rata-Rata Lama Menginap Tamu Asing dan Indonesia Hotel Bintang dan Nonbintang",
                "table2": table2_data,
                "rlmt_tamu_narrative": slide3_rlmt_tamu_narrative,
                "infographic_title": f"Infografis Perkembangan Tingkat Penghunian Kamar Hotel {curr_label} di {region}"
            },
            "slide4": {
                "slide_header": slide_header,
                "contact_name": meta.get("head_name", "Agung Hartadi, S.ST.,M.E"),
                "contact_title": meta.get("head_title", "Kepala BPS Kota Tasikmalaya"),
                "contact_phone": meta.get("phone", "(0265) 346022"),
                "contact_email": meta.get("email", "bps3278@bps.go.id"),
            }
        }
