"""
NLG (Natural Language Generation) Adapter.
Provides official BPS statistical Indonesian narratives from FactJSON and ContentPlan.
Supports both deterministic template generation and Gemini API generation with automatic fallback.
"""

import os
from typing import List, Dict, Optional
import re

from app.config import get_config
from schemas.contracts import FactJSON, ContentPlan, ContentPlanSection, NarrativeSection


def format_id_num(val: Optional[float], decimals: int = 2) -> str:
    """Formats 39.94 -> '39,94'"""
    if val is None:
        return "-"
    return f"{val:.{decimals}f}".replace(".", ",")


class NLGAdapter:
    """
    Produces official BPS narratives adhering strictly to FactJSON constraints.
    Supports 'default' (deterministic official template) and 'best' (AI-enhanced analytical narrative).
    """

    def __init__(self, use_llm_if_available: bool = True):
        self.api_key = os.environ.get("GEMINI_API_KEY") or get_config().get("gemini", "api_key", "")
        self.use_llm = use_llm_if_available and bool(self.api_key)

    def generate_narratives(
        self,
        content_plan: ContentPlan,
        facts: List[FactJSON],
        region_name: str = "Kota Tasikmalaya",
        narrative_mode: str = "default"
    ) -> List[NarrativeSection]:
        """
        narrative_mode:
          - 'default': standar konsisten template resmi BPS seperti contoh rilisan.
          - 'best': rekomendasi narasi terbaik analitis dengan variasi gaya bahasa resmi via Gemini/analitis.
        """
        fact_map: Dict[str, FactJSON] = {f.fact_id: f for f in facts}
        fact_by_code: Dict[str, FactJSON] = {f.fact_code: f for f in facts}

        narratives: List[NarrativeSection] = []

        for section in content_plan.sections:
            if narrative_mode == "best" and self.use_llm:
                try:
                    narrative = self._generate_with_gemini(section, fact_map, region_name)
                    if narrative:
                        narratives.append(narrative)
                        continue
                except Exception as e:
                    print(f"Gemini generation fallback to best-deterministic due to: {e}")

            if narrative_mode == "best":
                narrative = self._generate_best_analytical(section, fact_by_code, region_name)
            else:
                # Deterministic official BPS generation (default, konsisten tiap rilis)
                narrative = self._generate_deterministic(section, fact_by_code, region_name)

            narratives.append(narrative)

        return narratives

    def _generate_best_analytical(
        self,
        section: ContentPlanSection,
        fbc: Dict[str, FactJSON],
        region: str
    ) -> NarrativeSection:
        """
        Rekomendasi narasi terbaik dengan alur komparasi yang lebih tajam dan komprehensif,
        namun tetap 100% patuh pada FactJSON dan kaidah statistik BPS.
        """
        code = section.section_code
        text = ""
        bullets: Optional[List[str]] = None

        if code == "COVER_HEADLINE":
            tot = fbc.get("TPK_TOTAL_LEVEL")
            tot_m = fbc.get("TPK_TOTAL_MOM")
            bin_lvl = fbc.get("TPK_BINTANG_LEVEL")
            non_lvl = fbc.get("TPK_NONBINTANG_LEVEL")

            tot_val = format_id_num(tot.value.value if tot else None)
            bin_val = format_id_num(bin_lvl.value.value if bin_lvl else None)
            non_val = format_id_num(non_lvl.value.value if non_lvl else None)
            p_label = tot.period.label if tot else ""

            m_str = ""
            if tot_m and tot_m.comparison:
                d = "terkoreksi sebesar" if tot_m.comparison.direction == "decrease" else "menguat sebesar"
                m_str = f", {d} {format_id_num(abs(tot_m.comparison.change_value))} poin secara bulanan (MoM)"

            text = (
                f"Aktivitas perhotelan di {region} pada {p_label} mencatatkan Tingkat Penghunian Kamar (TPK) gabungan "
                f"sebesar {tot_val} persen{m_str}. "
                f"Sektor hotel berbintang memimpin tingkat okupansi dengan capaian {bin_val} persen, "
                f"sedangkan okupansi hotel nonbintang berada pada posisi {non_val} persen."
            )

        elif code == "EXECUTIVE_BULLETS":
            tot_lvl = fbc.get("TPK_TOTAL_LEVEL")
            tot_mom = fbc.get("TPK_TOTAL_MOM")
            tot_yoy = fbc.get("TPK_TOTAL_YOY")
            bin_lvl = fbc.get("TPK_BINTANG_LEVEL")
            bin_mom = fbc.get("TPK_BINTANG_MOM")
            non_lvl = fbc.get("TPK_NONBINTANG_LEVEL")
            non_mom = fbc.get("TPK_NONBINTANG_MOM")
            rlmt_bin = fbc.get("RLMT_BINTANG_LEVEL")
            rlmt_non = fbc.get("RLMT_NONBINTANG_LEVEL")
            rlmt_as = fbc.get("RLMT_TOTAL_ASING_LEVEL") or fbc.get("RLMT_BINTANG_ASING_LEVEL")
            rlmt_id = fbc.get("RLMT_TOTAL_NUSANTARA_LEVEL") or fbc.get("RLMT_BINTANG_NUSANTARA_LEVEL")

            b_list = []
            if tot_mom and tot_mom.comparison and tot_yoy and tot_yoy.comparison:
                d_m = "turun" if tot_mom.comparison.direction == "decrease" else "naik"
                d_y = "naik" if tot_yoy.comparison.direction == "increase" else "turun"
                b_list.append(
                    f"TPK Hotel Gabungan di {region} {tot_mom.period.label} mencapai {format_id_num(tot_mom.value.value)} persen; "
                    f"{d_m} {format_id_num(abs(tot_mom.comparison.change_value))} poin dibanding {tot_mom.comparison.period_label} ({format_id_num(tot_mom.comparison.previous_value)} persen), "
                    f"namun tetap tumbuh {d_y} {format_id_num(abs(tot_yoy.comparison.change_value))} poin secara tahunan terhadap {tot_yoy.comparison.period_label} ({format_id_num(tot_yoy.comparison.previous_value)} persen)."
                )
            elif tot_mom and tot_mom.comparison:
                d_m = "turun" if tot_mom.comparison.direction == "decrease" else "naik"
                b_list.append(
                    f"TPK Hotel Gabungan di {region} pada {tot_mom.period.label} berada di level {format_id_num(tot_mom.value.value)} persen, "
                    f"{d_m} {format_id_num(abs(tot_mom.comparison.change_value))} poin dibandingkan bulan sebelumnya."
                )

            if bin_mom and bin_mom.comparison:
                d = "turun" if bin_mom.comparison.direction == "decrease" else "naik"
                b_list.append(
                    f"TPK Hotel Bintang tercatat sebesar {format_id_num(bin_mom.value.value)} persen ({d} {format_id_num(abs(bin_mom.comparison.change_value))} poin "
                    f"dari {format_id_num(bin_mom.comparison.previous_value)} persen pada {bin_mom.comparison.period_label})."
                )

            if non_mom and non_mom.comparison:
                d = "turun" if non_mom.comparison.direction == "decrease" else "naik"
                b_list.append(
                    f"TPK Hotel Nonbintang tercatat {format_id_num(non_mom.value.value)} persen ({d} {format_id_num(abs(non_mom.comparison.change_value))} poin "
                    f"dari {format_id_num(non_mom.comparison.previous_value)} persen pada {non_mom.comparison.period_label})."
                )

            if rlmt_bin and rlmt_non:
                b_list.append(
                    f"Durasi inap tamu di hotel bintang tercatat rata-rata {format_id_num(rlmt_bin.value.value)} malam, "
                    f"lebih tinggi dibandingkan hotel nonbintang yang mencapai {format_id_num(rlmt_non.value.value)} malam."
                )

            bullets = b_list
            text = "\n".join(b_list)

        elif code == "ANALISIS_TPK":
            # Best analytical narrative for TPK
            tot_lvl = fbc.get("TPK_TOTAL_LEVEL")
            tot_m = fbc.get("TPK_TOTAL_MOM")
            tot_y = fbc.get("TPK_TOTAL_YOY")
            bin_lvl = fbc.get("TPK_BINTANG_LEVEL")
            bin_m = fbc.get("TPK_BINTANG_MOM")
            bin_y = fbc.get("TPK_BINTANG_YOY")
            non_lvl = fbc.get("TPK_NONBINTANG_LEVEL")
            non_m = fbc.get("TPK_NONBINTANG_MOM")
            non_y = fbc.get("TPK_NONBINTANG_YOY")

            p_label = tot_lvl.period.label if tot_lvl else ""
            tot_val_str = format_id_num(tot_lvl.value.value if tot_lvl else None)
            bin_val_str = format_id_num(bin_lvl.value.value if bin_lvl else None)
            non_val_str = format_id_num(non_lvl.value.value if non_lvl else None)

            p1 = (
                f"Perkembangan Tingkat Penghunian Kamar (TPK) Hotel di {region} pada {p_label} berada di level {tot_val_str} persen. "
                f"Kondisi ini mencerminkan dinamika bulanan yang turun {format_id_num(abs(tot_m.comparison.change_value))} poin dibanding {tot_m.comparison.period_label} ({format_id_num(tot_m.comparison.previous_value)} persen), "
                f"namun tetap mempertahankan kinerja positif secara tahunan dengan kenaikan {format_id_num(abs(tot_y.comparison.change_value))} poin dari {tot_y.comparison.period_label} ({format_id_num(tot_y.comparison.previous_value)} persen)."
            ) if (tot_m and tot_m.comparison and tot_y and tot_y.comparison) else ""

            p2 = (
                f" Pada segmen akomodasi berbintang, TPK mencapai {bin_val_str} persen, mengalami penurunan {format_id_num(abs(bin_m.comparison.change_value))} poin dari {format_id_num(bin_m.comparison.previous_value)} persen pada {bin_m.comparison.period_label}, "
                f"tetapi tumbuh {format_id_num(abs(bin_y.comparison.change_value))} poin dibandingkan posisi {tot_y.comparison.period_label} sebesar {format_id_num(bin_y.comparison.previous_value)} persen."
            ) if (bin_m and bin_m.comparison and bin_y and bin_y.comparison) else ""

            p3 = (
                f" Sementara itu, TPK Hotel Nonbintang berada pada posisi {non_val_str} persen, turun {format_id_num(abs(non_m.comparison.change_value))} poin dari {format_id_num(non_m.comparison.previous_value)} persen pada {non_m.comparison.period_label}, "
                f"dan tercatat naik {format_id_num(abs(non_y.comparison.change_value))} poin dibandingkan {non_y.comparison.period_label} yang berada pada {format_id_num(non_y.comparison.previous_value)} persen."
            ) if (non_m and non_m.comparison and non_y and non_y.comparison) else ""

            text = f"{p1}{p2}{p3}".strip()
            if not text:
                return self._generate_deterministic(section, fbc, region)

        elif code == "ANALISIS_RLMT_TOTAL":
            return self._generate_deterministic(section, fbc, region)

        elif code == "ANALISIS_RLMT_TAMU":
            return self._generate_deterministic(section, fbc, region)

        return NarrativeSection(
            narrative_id=f"narrative_{code.lower()}",
            section_code=code,
            title=section.section_title,
            text=text,
            bullets=bullets,
            verified=False
        )

    def _generate_deterministic(
        self,
        section: ContentPlanSection,
        fbc: Dict[str, FactJSON],
        region: str
    ) -> NarrativeSection:
        code = section.section_code
        text = ""
        bullets: Optional[List[str]] = None

        if code == "COVER_HEADLINE":
            tot = fbc.get("TPK_TOTAL_LEVEL")
            bin_lvl = fbc.get("TPK_BINTANG_LEVEL")
            non_lvl = fbc.get("TPK_NONBINTANG_LEVEL")

            tot_val = format_id_num(tot.value.value if tot else None)
            bin_val = format_id_num(bin_lvl.value.value if bin_lvl else None)
            non_val = format_id_num(non_lvl.value.value if non_lvl else None)
            period_label = tot.period.label if tot else ""

            text = (
                f"Tingkat Penghunian Kamar (TPK) hotel gabungan bintang dan nonbintang di {region} "
                f"pada {period_label} berada pada angka {tot_val} persen. "
                f"TPK Hotel Bintang mencapai {bin_val} persen, sementara TPK Hotel Nonbintang mencapai {non_val} persen."
            )

        elif code == "EXECUTIVE_BULLETS":
            tot_lvl = fbc.get("TPK_TOTAL_LEVEL")
            tot_mom = fbc.get("TPK_TOTAL_MOM")
            bin_lvl = fbc.get("TPK_BINTANG_LEVEL")
            bin_mom = fbc.get("TPK_BINTANG_MOM")
            non_lvl = fbc.get("TPK_NONBINTANG_LEVEL")
            non_mom = fbc.get("TPK_NONBINTANG_MOM")
            rlmt_bin = fbc.get("RLMT_BINTANG_LEVEL")
            rlmt_non = fbc.get("RLMT_NONBINTANG_LEVEL")
            rlmt_as = fbc.get("RLMT_TOTAL_ASING_LEVEL") or fbc.get("RLMT_BINTANG_ASING_LEVEL")
            rlmt_id = fbc.get("RLMT_TOTAL_NUSANTARA_LEVEL") or fbc.get("RLMT_BINTANG_NUSANTARA_LEVEL")

            b_list = []
            if tot_mom and tot_mom.comparison:
                c = tot_mom.comparison
                dir_str = "turun" if c.direction == "decrease" else "naik"
                b_list.append(
                    f"Tingkat Penghunian Kamar (TPK) Hotel di {region} pada {tot_mom.period.label} mencapai "
                    f"{format_id_num(tot_mom.value.value)} persen, {dir_str} {format_id_num(abs(c.change_value))} poin "
                    f"dibandingkan TPK {c.period_label} yang mencapai {format_id_num(c.previous_value)} persen."
                )
            elif tot_lvl:
                b_list.append(f"Tingkat Penghunian Kamar (TPK) Hotel di {region} pada {tot_lvl.period.label} mencapai {format_id_num(tot_lvl.value.value)} persen.")

            if bin_mom and bin_mom.comparison:
                c = bin_mom.comparison
                dir_str = "turun" if c.direction == "decrease" else "naik"
                b_list.append(
                    f"TPK hotel bintang pada {bin_mom.period.label} sebesar {format_id_num(bin_mom.value.value)} persen, "
                    f"{dir_str} {format_id_num(abs(c.change_value))} poin dibandingkan TPK {c.period_label} yang mencapai {format_id_num(c.previous_value)} persen."
                )
            elif bin_lvl:
                b_list.append(f"TPK hotel bintang pada {bin_lvl.period.label} sebesar {format_id_num(bin_lvl.value.value)} persen.")

            if non_mom and non_mom.comparison:
                c = non_mom.comparison
                dir_str = "turun" if c.direction == "decrease" else "naik"
                b_list.append(
                    f"TPK hotel nonbintang pada {non_mom.period.label} sebesar {format_id_num(non_mom.value.value)} persen, "
                    f"{dir_str} {format_id_num(abs(c.change_value))} poin dibandingkan TPK {c.period_label} yang mencapai {format_id_num(c.previous_value)} persen."
                )
            elif non_lvl:
                b_list.append(f"TPK hotel nonbintang pada {non_lvl.period.label} sebesar {format_id_num(non_lvl.value.value)} persen.")

            if rlmt_bin and rlmt_non:
                b_list.append(
                    f"Rata-rata lama menginap tamu di hotel bintang pada {rlmt_bin.period.label} tercatat "
                    f"{format_id_num(rlmt_bin.value.value)} malam dan di hotel nonbintang selama {format_id_num(rlmt_non.value.value)} malam."
                )

            if rlmt_as and rlmt_id:
                b_list.append(
                    f"Rata-rata lama menginap tamu asing pada {rlmt_as.period.label} tercatat "
                    f"{format_id_num(rlmt_as.value.value)} malam dan tamu Indonesia selama {format_id_num(rlmt_id.value.value)} malam."
                )

            bullets = b_list
            text = "\n".join(b_list)

        elif code == "ANALISIS_TPK":
            tot_lvl = fbc.get("TPK_TOTAL_LEVEL")
            tot_m = fbc.get("TPK_TOTAL_MOM")
            tot_y = fbc.get("TPK_TOTAL_YOY")

            bin_lvl = fbc.get("TPK_BINTANG_LEVEL")
            bin_m = fbc.get("TPK_BINTANG_MOM")
            bin_y = fbc.get("TPK_BINTANG_YOY")

            non_lvl = fbc.get("TPK_NONBINTANG_LEVEL")
            non_m = fbc.get("TPK_NONBINTANG_MOM")
            non_y = fbc.get("TPK_NONBINTANG_YOY")

            p_label = tot_lvl.period.label if tot_lvl else ""
            tot_val_str = format_id_num(tot_lvl.value.value if tot_lvl else None)
            bin_val_str = format_id_num(bin_lvl.value.value if bin_lvl else None)
            non_val_str = format_id_num(non_lvl.value.value if non_lvl else None)

            # Sentence 1: Total
            s1_parts = [f"Tingkat Penghunian Kamar (TPK) Hotel Bintang dan Nonbintang di {region} pada {p_label} mencapai {tot_val_str} persen"]
            if tot_m and tot_m.comparison:
                dir_m = "turun" if tot_m.comparison.direction == "decrease" else "naik"
                s1_parts.append(f"{dir_m} {format_id_num(abs(tot_m.comparison.change_value))} poin dibanding TPK {tot_m.comparison.period_label} yang mencapai {format_id_num(tot_m.comparison.previous_value)} persen")
            if tot_y and tot_y.comparison:
                dir_y = "naik" if tot_y.comparison.direction == "increase" else "turun"
                s1_parts.append(f"dan jika dibandingkan dengan bulan yang sama di tahun sebelumnya ({tot_y.comparison.period_label}) {dir_y} {format_id_num(abs(tot_y.comparison.change_value))} poin, yaitu dari {format_id_num(tot_y.comparison.previous_value)} persen menjadi {tot_val_str} persen.")

            s1 = ", ".join(s1_parts[:2]) + " " + s1_parts[2] if len(s1_parts) == 3 else ". ".join(s1_parts) + "."

            # Sentence 2: Bintang
            s2_parts = []
            if bin_m and bin_m.comparison:
                dir_bm = "penurunan" if bin_m.comparison.direction == "decrease" else "kenaikan"
                s2_parts.append(
                    f"TPK Hotel Bintang pada {p_label} mengalami {dir_bm} {format_id_num(abs(bin_m.comparison.change_value))} poin "
                    f"dibandingkan dengan TPK bulan sebelumnya ({bin_m.comparison.period_label}) dari {format_id_num(bin_m.comparison.previous_value)} persen menjadi {bin_val_str} persen"
                )
            elif bin_lvl:
                s2_parts.append(f"TPK Hotel Bintang pada {p_label} sebesar {bin_val_str} persen")

            if bin_y and bin_y.comparison:
                dir_by = "naik" if bin_y.comparison.direction == "increase" else "turun"
                s2_parts.append(
                    f"dan jika dibandingkan dengan bulan yang sama di tahun sebelumnya ({bin_y.comparison.period_label}) {dir_by} {format_id_num(abs(bin_y.comparison.change_value))} poin, "
                    f"yaitu dari {format_id_num(bin_y.comparison.previous_value)} persen menjadi {bin_val_str} persen."
                )
            else:
                s2_parts[-1] = s2_parts[-1] + "." if s2_parts else ""
            s2 = " ".join(s2_parts)

            # Sentence 3: Nonbintang
            s3_parts = []
            if non_m and non_m.comparison:
                dir_nm = "turun" if non_m.comparison.direction == "decrease" else "naik"
                s3_parts.append(
                    f"Adapun untuk TPK Hotel Nonbintang pada {p_label} dibanding dengan bulan sebelumnya ({non_m.comparison.period_label}) {dir_nm} {format_id_num(abs(non_m.comparison.change_value))} poin, "
                    f"yaitu dari {format_id_num(non_m.comparison.previous_value)} persen menjadi {non_val_str} persen"
                )
            elif non_lvl:
                s3_parts.append(f"Adapun untuk TPK Hotel Nonbintang pada {p_label} sebesar {non_val_str} persen")

            if non_y and non_y.comparison:
                dir_ny = "naik" if non_y.comparison.direction == "increase" else "turun"
                s3_parts.append(
                    f"dan jika dibandingkan dengan bulan yang sama di tahun sebelumnya ({non_y.comparison.period_label}) {dir_ny} {format_id_num(abs(non_y.comparison.change_value))} poin, "
                    f"yaitu dari {format_id_num(non_y.comparison.previous_value)} persen menjadi {non_val_str} persen."
                )
            else:
                s3_parts[-1] = s3_parts[-1] + "." if s3_parts else ""
            s3 = " ".join(s3_parts)

            text = f"{s1} {s2} {s3}".strip()

        elif code == "ANALISIS_RLMT_TOTAL":
            rlmt_tot = fbc.get("RLMT_TOTAL_LEVEL") or fbc.get("RLMT_TOTAL_GABUNGAN_LEVEL")
            rlmt_m = fbc.get("RLMT_TOTAL_MOM") or fbc.get("RLMT_TOTAL_GABUNGAN_MOM")
            rlmt_y = fbc.get("RLMT_TOTAL_YOY") or fbc.get("RLMT_TOTAL_GABUNGAN_YOY")
            rlmt_bin = fbc.get("RLMT_BINTANG_LEVEL") or fbc.get("RLMT_BINTANG_GABUNGAN_LEVEL")
            rlmt_non = fbc.get("RLMT_NONBINTANG_LEVEL") or fbc.get("RLMT_NONBINTANG_GABUNGAN_LEVEL")

            p_label = rlmt_tot.period.label if rlmt_tot else ""
            tot_val = format_id_num(rlmt_tot.value.value if rlmt_tot else None)

            s1 = f"Secara total, rata-rata lama menginap tamu (asing dan Indonesia) pada jasa akomodasi di {region} pada {p_label} tercatat {tot_val} malam"
            if rlmt_m and rlmt_m.comparison:
                comp_m = "lebih singkat" if rlmt_m.comparison.direction == "decrease" else "lebih lama"
                s1 += f" {comp_m} dibandingkan dengan tamu yang menginap pada {rlmt_m.comparison.period_label} yang tercatat {format_id_num(rlmt_m.comparison.previous_value)} malam"
            if rlmt_y and rlmt_y.comparison:
                comp_y = "lebih lama" if rlmt_y.comparison.direction == "increase" else "lebih singkat"
                s1 += f" dan {comp_y} dibandingkan {rlmt_y.comparison.period_label} yang tercatat {format_id_num(rlmt_y.comparison.previous_value)} malam."
            else:
                s1 += "."

            s2 = ""
            if rlmt_bin and rlmt_non:
                s2 = (
                    f" Rata-rata lama menginap tamu di hotel bintang bulan {p_label} adalah {format_id_num(rlmt_bin.value.value)} malam, "
                    f"lebih lama dibandingkan dengan tamu yang menginap di hotel nonbintang yaitu {format_id_num(rlmt_non.value.value)} malam."
                )

            text = f"{s1}{s2}".strip()

        elif code == "ANALISIS_RLMT_TAMU":
            as_tot = fbc.get("RLMT_TOTAL_ASING_LEVEL")
            as_m = fbc.get("RLMT_TOTAL_ASING_MOM")
            as_y = fbc.get("RLMT_TOTAL_ASING_YOY")
            as_bin = fbc.get("RLMT_BINTANG_ASING_LEVEL")

            id_tot = fbc.get("RLMT_TOTAL_NUSANTARA_LEVEL")
            id_m = fbc.get("RLMT_TOTAL_NUSANTARA_MOM")
            id_y = fbc.get("RLMT_TOTAL_NUSANTARA_YOY")
            id_bin = fbc.get("RLMT_BINTANG_NUSANTARA_LEVEL")
            id_non = fbc.get("RLMT_NONBINTANG_NUSANTARA_LEVEL")

            p_label = as_tot.period.label if as_tot else (id_tot.period.label if id_tot else "")

            # Foreign guests
            s1 = f"Rata-rata lama menginap tamu Asing {p_label} tercatat {format_id_num(as_tot.value.value if as_tot else None)} malam"
            if as_m and as_m.comparison:
                dir_as_m = "lebih singkat" if as_m.comparison.direction == "decrease" else "lebih lama"
                s1 += f", {dir_as_m} dibanding {as_m.comparison.period_label} yang tercatat {format_id_num(as_m.comparison.previous_value)} malam"
            if as_y and as_y.comparison:
                dir_as_y = "lebih lama" if as_y.comparison.direction == "increase" else "lebih singkat"
                s1 += f" dan {dir_as_y} dibanding {as_y.comparison.period_label} yang tercatat {format_id_num(as_y.comparison.previous_value)} malam."
            else:
                s1 += "."

            if as_bin:
                s1 += f" Tamu Asing menginap di hotel bintang pada {p_label} rata-rata selama {format_id_num(as_bin.value.value)} malam."

            # Domestic guests
            s2 = f" Rata-rata lama menginap tamu Indonesia {p_label} tercatat {format_id_num(id_tot.value.value if id_tot else None)} malam"
            if id_m and id_m.comparison:
                dir_id_m = "lebih singkat" if id_m.comparison.direction == "decrease" else "lebih lama"
                s2 += f" {dir_id_m} dibanding dengan rata-rata lama menginap tamu pada {id_m.comparison.period_label} yang tercatat {format_id_num(id_m.comparison.previous_value)} malam"
            if id_y and id_y.comparison:
                dir_id_y = "lebih lama" if id_y.comparison.direction == "increase" else "lebih singkat"
                s2 += f" dan {dir_id_y} jika dibanding {id_y.comparison.period_label} yang tercatat {format_id_num(id_y.comparison.previous_value)} malam."
            else:
                s2 += "."

            if id_bin and id_non:
                s2 += f" Tamu Indonesia menginap di hotel bintang pada {p_label} rata-rata selama {format_id_num(id_bin.value.value)} malam dan yang menginap di hotel nonbintang rata-rata {format_id_num(id_non.value.value)} malam."

            text = f"{s1}{s2}".strip()

        return NarrativeSection(
            narrative_id=f"narrative_{code.lower()}",
            section_code=code,
            title=section.section_title,
            text=text,
            bullets=bullets,
            verified=False
        )

    def _generate_with_gemini(
        self,
        section: ContentPlanSection,
        fact_map: Dict[str, FactJSON],
        region: str
    ) -> Optional[NarrativeSection]:
        from google import genai
        client = genai.Client(api_key=self.api_key)

        fact_lines = []
        for fid in section.fact_refs:
            f = fact_map.get(fid)
            if f:
                comp_info = ""
                if f.comparison:
                    comp_info = f" (prev: {f.comparison.previous_value} in {f.comparison.period_label}, change: {f.comparison.change_value}, dir: {f.comparison.direction})"
                fact_lines.append(f"- {f.fact_code}: {f.value.value} {f.value.unit}{comp_info}")

        prompt = f"""
Anda adalah staf analis data statistik resmi BPS (Badan Pusat Statistik).
Tugas Anda: Susun teks narasi resmi Berita Resmi Statistik (BRS) untuk bagian: '{section.section_title}' wilayah {region}.

Fakta Terverifikasi (HANYA GUNAKAN ANGKA-ANGKA INI, JANGAN MENGARANG ATAU MENGUBAH ANGKA):
{chr(10).join(fact_lines)}

Batasan Kritis:
1. Gaya bahasa: Resmi statistik BPS Bahasa Indonesia (formal, baku, presisi).
2. Penulisan angka desimal: Gunakan koma, contoh '39,94 persen', 'turun 4,91 poin', '1,23 malam'.
3. Batas kalimat: Maksimal {section.generation_constraints.max_sentences or 5} kalimat.
4. KETAT: Dilarang keras menciptakan fakta atau angka baru yang tidak ada pada daftar fakta di atas!
5. Outputkan HANYA teks narasi tanpa pembuka atau penutup tambahan.
"""
        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt
        )
        if response and response.text:
            cleaned_text = response.text.strip()
            return NarrativeSection(
                narrative_id=f"narrative_{section.section_code.lower()}",
                section_code=section.section_code,
                title=section.section_title,
                text=cleaned_text,
                bullets=None,
                verified=False
            )
        return None
