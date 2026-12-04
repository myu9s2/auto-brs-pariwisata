"""
Insight Selection Engine.
Selects key findings, drivers, and comparisons from FactJSON for inclusion in the ContentPlan.
"""

from typing import List, Dict
from schemas.contracts import FactJSON, InsightObject


class InsightEngine:
    """
    Selects relevant insights from FactJSON objects.
    """

    def select_insights(self, report_id: str, facts: List[FactJSON]) -> List[InsightObject]:
        insights: List[InsightObject] = []
        fact_dict: Dict[str, FactJSON] = {f.fact_code: f for f in facts}

        # 1. Headline Insight: TPK Total MoM and YoY
        total_level = fact_dict.get("TPK_TOTAL_LEVEL")
        total_mom = fact_dict.get("TPK_TOTAL_MOM")
        total_yoy = fact_dict.get("TPK_TOTAL_YOY")

        if total_level:
            refs = [total_level.fact_id]
            desc_parts = [f"TPK Total mencapai {total_level.value.value:.2f}%"]
            if total_mom and total_mom.comparison:
                refs.append(total_mom.fact_id)
                mom_dir = "turun" if total_mom.comparison.direction == "decrease" else "naik"
                desc_parts.append(f"{mom_dir} {abs(total_mom.comparison.change_value):.2f} poin MoM")
            if total_yoy and total_yoy.comparison:
                refs.append(total_yoy.fact_id)
                yoy_dir = "turun" if total_yoy.comparison.direction == "decrease" else "naik"
                desc_parts.append(f"{yoy_dir} {abs(total_yoy.comparison.change_value):.2f} poin YoY")

            insights.append(InsightObject(
                insight_id=f"ins_{report_id}_tpk_total_dynamics",
                report_id=report_id,
                insight_type="headline_dynamic",
                title="Dinamika Tingkat Penghunian Kamar (TPK) Total",
                description=", ".join(desc_parts),
                priority="high",
                fact_refs=refs,
                rationale="Performa agregat TPK merupakan indikator utama dalam laporan pariwisata bulanan.",
                selected=True
            ))

        # 2. Sector Divergence: Hotel Bintang vs Nonbintang
        bintang_level = fact_dict.get("TPK_BINTANG_LEVEL")
        nonbintang_level = fact_dict.get("TPK_NONBINTANG_LEVEL")
        if bintang_level and nonbintang_level:
            diff_level = round(bintang_level.value.value - nonbintang_level.value.value, 2)
            insights.append(InsightObject(
                insight_id=f"ins_{report_id}_bintang_vs_nonbintang",
                report_id=report_id,
                insight_type="classification_comparison",
                title="Perbandingan TPK Hotel Bintang dan Nonbintang",
                description=f"TPK Hotel Bintang ({bintang_level.value.value:.2f}%) lebih tinggi {diff_level:.2f} poin dibanding Hotel Nonbintang ({nonbintang_level.value.value:.2f}%).",
                priority="high",
                fact_refs=[bintang_level.fact_id, nonbintang_level.fact_id],
                rationale="Perbandingan performa antar klasifikasi hotel menunjukkan preferensi segmen akomodasi.",
                selected=True
            ))

        # 3. RLMT Guest Nationality Pattern (Asing vs Indonesia)
        rlmt_asing = fact_dict.get("RLMT_TOTAL_ASING_LEVEL") or fact_dict.get("RLMT_BINTANG_ASING_LEVEL")
        rlmt_indo = fact_dict.get("RLMT_TOTAL_NUSANTARA_LEVEL") or fact_dict.get("RLMT_BINTANG_NUSANTARA_LEVEL")
        rlmt_tot = fact_dict.get("RLMT_TOTAL_LEVEL") or fact_dict.get("RLMT_TOTAL_GABUNGAN_LEVEL")

        if rlmt_tot:
            refs = [rlmt_tot.fact_id]
            desc = f"Rata-rata lama menginap tamu secara total tercatat {rlmt_tot.value.value:.2f} malam."
            if rlmt_asing:
                refs.append(rlmt_asing.fact_id)
                desc += f" Tamu asing menginap rata-rata {rlmt_asing.value.value:.2f} malam."
            if rlmt_indo:
                refs.append(rlmt_indo.fact_id)
                desc += f" Tamu Indonesia menginap rata-rata {rlmt_indo.value.value:.2f} malam."

            insights.append(InsightObject(
                insight_id=f"ins_{report_id}_rlmt_guest_profile",
                report_id=report_id,
                insight_type="duration_profile",
                title="Profil Lama Menginap Tamu Asing dan Indonesia",
                description=desc,
                priority="medium",
                fact_refs=refs,
                rationale="Analisis durasi menginap memetakan pola kunjungan wisatawan mancanegara dan nusantara.",
                selected=True
            ))

        return insights
