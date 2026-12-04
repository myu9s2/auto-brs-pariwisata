"""
Presentation Adapter.
Populates the official BRS PowerPoint template with mapped report data, tables, and narratives.
Generates charts for TPK trend dynamics.
"""

import os
import shutil
from typing import Dict, Any, Optional
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

from reporting.template_mapping.template_mapper import TemplateMapper


class PresentationAdapter:
    """
    Populates official BPS PPTX presentation slides.
    """

    def __init__(
        self,
        template_path: str = "BRS_Pariwisata_2026_07.pptx",
        output_dir: str = "outputs"
    ):
        self.template_path = template_path
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)

    def generate_chart(self, time_series_data: Dict[str, list], output_img_path: str) -> str:
        """
        Generates a 13-month TPK trend line chart matching BPS styling.
        time_series_data: {
            'labels': ['Juli 2025', ..., 'Juli 2026'],
            'total': [34.14, ..., 39.94],
            'bintang': [48.15, ..., 54.94],
            'nonbintang': [18.31, ..., 23.73]
        }
        """
        plt.figure(figsize=(10, 5), dpi=200)
        labels = time_series_data.get("labels", [])
        total = time_series_data.get("total", [])
        bintang = time_series_data.get("bintang", [])
        nonbintang = time_series_data.get("nonbintang", [])

        x = range(len(labels))

        plt.plot(x, total, marker='o', linewidth=2.5, color='#0284c7', label='Gabungan (Bintang + Nonbintang)')
        plt.plot(x, bintang, marker='s', linewidth=2, color='#f59e0b', linestyle='--', label='Hotel Bintang')
        plt.plot(x, nonbintang, marker='^', linewidth=2, color='#10b981', linestyle=':', label='Hotel Nonbintang')

        # Add data labels for first and last point
        if total:
            plt.annotate(f"{total[0]:.2f}%", (0, total[0]), textcoords="offset points", xytext=(0, 8), ha='center', fontsize=9, fontweight='bold', color='#0284c7')
            plt.annotate(f"{total[-1]:.2f}%", (len(total)-1, total[-1]), textcoords="offset points", xytext=(0, 8), ha='center', fontsize=9, fontweight='bold', color='#0284c7')

        plt.title("Perkembangan Tingkat Penghunian Kamar (TPK) Hotel di Kota Tasikmalaya", fontsize=12, fontweight='bold', pad=15)
        plt.xticks(x, [l.replace(" ", "\n") for l in labels], fontsize=8)
        plt.ylabel("TPK (%)", fontsize=10)
        plt.grid(True, linestyle='--', alpha=0.5)
        plt.legend(loc='upper right', frameon=True, fontsize=9)
        plt.tight_layout()

        os.makedirs(os.path.dirname(os.path.abspath(output_img_path)), exist_ok=True)
        plt.savefig(output_img_path, format="png")
        plt.close()
        return output_img_path

    def populate_presentation(
        self,
        payload: Dict[str, Any],
        output_filename: Optional[str] = None,
        chart_img_path: Optional[str] = None
    ) -> str:
        """
        Loads the 7-slide official template (BRS_Pariwisata_2026_07.pptx) and updates content:
        Slide 1: Cover (No rilis, title, headline. QR Code diperbarui oleh user).
        Slide 2: Ringkasan Eksekutif (Bullets perkembangan).
        Slide 3: Analisis TPK & Chart tren deret waktu.
        Slide 4: Data Tabel TPK & RLMT (diambil dari sheets) & Narasi RLMT.
        Slide 5: Infografis Dinamis (dapat diunduh).
        Slide 6: Tambahan / Metadata.
        Slide 7: Penutup & Kontak BPS (QR Code diperbarui oleh user).
        """
        if not output_filename:
            p_code = payload.get("period_code", "report").replace("-", "_")
            output_filename = f"BRS_Pariwisata_{p_code}.pptx"

        dest_path = os.path.join(self.output_dir, output_filename)
        try:
            shutil.copy(self.template_path, dest_path)
        except PermissionError:
            base, ext = os.path.splitext(output_filename)
            output_filename = f"{base}_new{ext}"
            dest_path = os.path.join(self.output_dir, output_filename)
            shutil.copy(self.template_path, dest_path)

        prs = Presentation(dest_path)

        # 1. Slide 1 (Cover)
        if len(prs.slides) > 0:
            s1 = prs.slides[0]
            s1_data = payload.get("slide1", {})
            for sp in s1.shapes:
                if sp.has_text_frame:
                    if sp.name == "TextBox 16":
                        sp.text_frame.text = s1_data.get("release_header", sp.text_frame.text)
                    elif sp.name == "TextBox 17":
                        sp.text_frame.text = s1_data.get("headline_text", sp.text_frame.text)
                    elif sp.name == "TextBox 18":
                        sp.text_frame.text = s1_data.get("title", sp.text_frame.text)

        # 2. Slide 2 (Ringkasan Eksekutif)
        if len(prs.slides) > 1:
            s2 = prs.slides[1]
            s2_data = payload.get("slide2", {})
            for sp in s2.shapes:
                if sp.has_text_frame:
                    if sp.name in ["TextBox 8", "TextBox 9"]:
                        if "BRS No." in sp.text_frame.text or "Perkembangan" in sp.text_frame.text:
                            sp.text_frame.text = s2_data.get("slide_header", sp.text_frame.text)
                        elif "Tingkat Penghunian Kamar" in sp.text_frame.text or "mencapai" in sp.text_frame.text:
                            bullets = s2_data.get("bullets", [])
                            if bullets:
                                sp.text_frame.clear()
                                for b_idx, b_text in enumerate(bullets):
                                    p = sp.text_frame.paragraphs[0] if b_idx == 0 else sp.text_frame.add_paragraph()
                                    p.text = b_text
                                    p.font.size = Pt(11)

        # 3. Slide 3 (Analisis TPK & Chart Grafik)
        if len(prs.slides) > 2:
            s3 = prs.slides[2]
            s3_data = payload.get("slide3", {})
            for sp in s3.shapes:
                if sp.has_text_frame:
                    if sp.name == "TextBox 5":
                        sp.text_frame.text = s3_data.get("slide_header", sp.text_frame.text)
                    elif sp.name == "TextBox 6":
                        sp.text_frame.text = s3_data.get("tpk_narrative", sp.text_frame.text)
                    elif sp.name == "TextBox 7":
                        sp.text_frame.text = s3_data.get("chart_title", sp.text_frame.text)
                    elif sp.name == "TextBox 8":
                        sp.text_frame.text = s3_data.get("chart_subtitle", sp.text_frame.text)

            # Insert native chart image if generated
            if chart_img_path and os.path.exists(chart_img_path):
                # Posisi disesuaikan dengan Group 2 pada Slide 3
                s3.shapes.add_picture(chart_img_path, Inches(0.9), Inches(3.9), Inches(6.5), Inches(5.4))

        # 4. Slide 4 (Tabel & Narasi RLMT dari Google Sheets)
        if len(prs.slides) > 3:
            s4 = prs.slides[3]
            s4_data = payload.get("slide4", {})
            for sp in s4.shapes:
                if sp.has_text_frame:
                    if sp.name == "TextBox 7":
                        sp.text_frame.text = s4_data.get("slide_header", sp.text_frame.text)
                    elif sp.name == "TextBox 48":
                        sp.text_frame.text = s4_data.get("table1_title", sp.text_frame.text)
                    elif sp.name == "TextBox 49":
                        sp.text_frame.text = s4_data.get("rlmt_total_narrative", sp.text_frame.text)
                    elif sp.name == "TextBox 51":
                        sp.text_frame.text = s4_data.get("rlmt_tamu_narrative", sp.text_frame.text)

        # 5. Slide 5 (Infografis Dinamis)
        if len(prs.slides) > 4:
            s5 = prs.slides[4]
            s5_data = payload.get("slide5", {})
            for sp in s5.shapes:
                if sp.has_text_frame:
                    if sp.name in ["TextBox 5", "TextBox 6"]:
                        if "Perkembangan" in sp.text_frame.text or "BRS No." in sp.text_frame.text:
                            sp.text_frame.text = s5_data.get("slide_header", sp.text_frame.text)
                    elif sp.name == "TextBox 8":
                        sp.text_frame.text = s5_data.get("infographic_title", sp.text_frame.text)

        # 6. Slide 6 (Halaman Tambahan)
        if len(prs.slides) > 5:
            s6 = prs.slides[5]
            for sp in s6.shapes:
                if sp.has_text_frame and sp.name == "TextBox 5":
                    sp.text_frame.text = payload.get("slide_header", sp.text_frame.text)

        # 7. Slide 7 (Penutup & Kontak BPS, QR Code diperbarui oleh user)
        if len(prs.slides) > 6:
            s7 = prs.slides[6]
            s7_data = payload.get("slide7", {})
            for sp in s7.shapes:
                if sp.has_text_frame:
                    if sp.name == "TextBox 23":
                        sp.text_frame.text = s7_data.get("contact_title", sp.text_frame.text)
                    elif sp.name == "TextBox 24":
                        sp.text_frame.text = f"{s7_data.get('contact_phone', '')}  {s7_data.get('contact_email', '')}"
                    elif sp.name == "TextBox 25":
                        sp.text_frame.text = s7_data.get("contact_name", sp.text_frame.text)

        try:
            prs.save(dest_path)
        except PermissionError:
            base, ext = os.path.splitext(dest_path)
            dest_path = f"{base}_new{ext}"
            prs.save(dest_path)
        return dest_path

        try:
            prs.save(dest_path)
        except PermissionError:
            base, ext = os.path.splitext(dest_path)
            dest_path = f"{base}_new{ext}"
            prs.save(dest_path)
        return dest_path
