"""
Macro Content Planner.
Produces section plans and assigns required claims and facts to ensure strict grounding.
"""

from typing import List, Dict
from schemas.contracts import (
    FactJSON,
    InsightObject,
    ContentPlan,
    ContentPlanSection,
    RequiredClaim,
    GenerationConstraints
)


class ContentPlanner:
    """
    Creates the macro ContentPlan structured into standard BRS report sections.
    """

    def plan_content(
        self,
        report_id: str,
        facts: List[FactJSON],
        insights: List[InsightObject]
    ) -> ContentPlan:
        fact_dict: Dict[str, FactJSON] = {f.fact_code: f for f in facts}
        sections: List[ContentPlanSection] = []

        # 1. Section: COVER_HEADLINE (Slide 1)
        cover_fact_codes = ["TPK_TOTAL_LEVEL", "TPK_BINTANG_LEVEL", "TPK_NONBINTANG_LEVEL"]
        cover_facts = [fact_dict[c].fact_id for c in cover_fact_codes if c in fact_dict]
        sections.append(ContentPlanSection(
            section_code="COVER_HEADLINE",
            section_title="Ringkasan Utama Cover",
            objective="Menyampaikan angka capaian TPK Total, Bintang, dan Nonbintang secara ringkas dan lugas pada slide cover.",
            priority="high",
            fact_refs=cover_facts,
            insight_refs=[i.insight_id for i in insights if i.insight_type == "headline_dynamic"],
            required_claims=[
                RequiredClaim(fact_id=fid, claim_role="headline" if idx == 0 else "supporting")
                for idx, fid in enumerate(cover_facts)
            ],
            generation_constraints=GenerationConstraints(
                language="id-ID",
                style="official_statistical",
                max_sentences=2,
                must_include_values=cover_facts,
                must_not_invent_values=True
            )
        ))

        # 2. Section: EXECUTIVE_BULLETS (Slide 2 Key Takeaways)
        bullet_codes = [
            "TPK_TOTAL_MOM",
            "TPK_BINTANG_MOM",
            "TPK_NONBINTANG_MOM",
            "RLMT_BINTANG_LEVEL",
            "RLMT_NONBINTANG_LEVEL",
            "RLMT_TOTAL_ASING_LEVEL",
            "RLMT_TOTAL_NUSANTARA_LEVEL"
        ]
        bullet_facts = [fact_dict[c].fact_id for c in bullet_codes if c in fact_dict]
        sections.append(ContentPlanSection(
            section_code="EXECUTIVE_BULLETS",
            section_title="Poin-Poin Utama Perkembangan (Executive Bullets)",
            objective="Menyajikan 4-5 poin utama perkembangan TPK dan durasi lama menginap tamu secara terperinci.",
            priority="high",
            fact_refs=bullet_facts,
            insight_refs=[i.insight_id for i in insights],
            required_claims=[
                RequiredClaim(fact_id=fid, claim_role="comparison" if "mom" in fid else "supporting")
                for fid in bullet_facts
            ],
            generation_constraints=GenerationConstraints(
                language="id-ID",
                style="official_statistical",
                max_sentences=5,
                must_include_values=bullet_facts,
                must_not_invent_values=True
            )
        ))

        # 3. Section: ANALISIS_TPK (Slide 2 Detailed Paragraph)
        tpk_narrative_codes = [
            "TPK_TOTAL_LEVEL", "TPK_TOTAL_MOM", "TPK_TOTAL_YOY",
            "TPK_BINTANG_LEVEL", "TPK_BINTANG_MOM", "TPK_BINTANG_YOY",
            "TPK_NONBINTANG_LEVEL", "TPK_NONBINTANG_MOM", "TPK_NONBINTANG_YOY"
        ]
        tpk_facts = [fact_dict[c].fact_id for c in tpk_narrative_codes if c in fact_dict]
        sections.append(ContentPlanSection(
            section_code="ANALISIS_TPK",
            section_title="Perkembangan Tingkat Penghunian Kamar Hotel",
            objective="Menyajikan narasi analitis komprehensif mengenai tingkat penghunian kamar hotel gabungan, bintang, dan nonbintang beserta perbandingan bulanan (MoM) dan tahunan (YoY).",
            priority="high",
            fact_refs=tpk_facts,
            insight_refs=[i.insight_id for i in insights if "tpk" in i.insight_type or "classification" in i.insight_type],
            required_claims=[
                RequiredClaim(fact_id=fid, claim_role="comparison")
                for fid in tpk_facts
            ],
            generation_constraints=GenerationConstraints(
                language="id-ID",
                style="official_statistical",
                max_sentences=6,
                must_include_values=tpk_facts,
                must_not_invent_values=True
            )
        ))

        # 4. Section: ANALISIS_RLMT_TOTAL (Slide 3 Paragraph 1)
        rlmt_tot_codes = [
            "RLMT_TOTAL_LEVEL", "RLMT_TOTAL_MOM", "RLMT_TOTAL_YOY",
            "RLMT_BINTANG_LEVEL", "RLMT_NONBINTANG_LEVEL"
        ]
        rlmt_tot_facts = [fact_dict[c].fact_id for c in rlmt_tot_codes if c in fact_dict]
        sections.append(ContentPlanSection(
            section_code="ANALISIS_RLMT_TOTAL",
            section_title="Rata-rata Lama Menginap Tamu Total dan Klasifikasi Hotel",
            objective="Menjelaskan rata-rata lama menginap tamu secara agregat serta perbandingan antara hotel bintang dan nonbintang.",
            priority="medium",
            fact_refs=rlmt_tot_facts,
            insight_refs=[i.insight_id for i in insights if "duration" in i.insight_type],
            required_claims=[
                RequiredClaim(fact_id=fid, claim_role="explanation")
                for fid in rlmt_tot_facts
            ],
            generation_constraints=GenerationConstraints(
                language="id-ID",
                style="official_statistical",
                max_sentences=4,
                must_include_values=rlmt_tot_facts,
                must_not_invent_values=True
            )
        ))

        # 5. Section: ANALISIS_RLMT_TAMU (Slide 3 Paragraph 2)
        rlmt_tamu_codes = [
            "RLMT_TOTAL_ASING_LEVEL", "RLMT_TOTAL_ASING_MOM", "RLMT_TOTAL_ASING_YOY",
            "RLMT_BINTANG_ASING_LEVEL",
            "RLMT_TOTAL_NUSANTARA_LEVEL", "RLMT_TOTAL_NUSANTARA_MOM", "RLMT_TOTAL_NUSANTARA_YOY",
            "RLMT_BINTANG_NUSANTARA_LEVEL", "RLMT_NONBINTANG_NUSANTARA_LEVEL"
        ]
        rlmt_tamu_facts = [fact_dict[c].fact_id for c in rlmt_tamu_codes if c in fact_dict]
        sections.append(ContentPlanSection(
            section_code="ANALISIS_RLMT_TAMU",
            section_title="Rata-rata Lama Menginap Tamu Asing dan Indonesia",
            objective="Menyajikan rincian lama menginap tamu berdasarkan asal wisatawan (asing vs Indonesia) pada hotel bintang dan nonbintang.",
            priority="medium",
            fact_refs=rlmt_tamu_facts,
            insight_refs=[i.insight_id for i in insights if "duration" in i.insight_type],
            required_claims=[
                RequiredClaim(fact_id=fid, claim_role="explanation")
                for fid in rlmt_tamu_facts
            ],
            generation_constraints=GenerationConstraints(
                language="id-ID",
                style="official_statistical",
                max_sentences=5,
                must_include_values=rlmt_tamu_facts,
                must_not_invent_values=True
            )
        ))

        return ContentPlan(
            schema_version="1.0",
            content_plan_id=f"plan_{report_id}",
            report_id=report_id,
            sections=sections
        )
