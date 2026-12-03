"""Gaya dokumen DRB pemerintah: font, spasi, margin, heading, caption.

Satu tanggung jawab: mendefinisikan dan menerapkan style pada objek Document
python-docx. Tidak membaca file, tidak menulis file.
"""
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Cm, Pt, RGBColor


def terapkan_gaya(doc, gaya_cfg):
    """Terapkan gaya dokumen pemerintah ke python-docx Document.

    gaya_cfg: dict dari profil YAML (kunci: font, ukuran_font, spasi, margin_cm).
    Return: dict berisi nama-nama style yang dipakai assembler.
    """
    from docx.shared import Mm

    # Kertas A4 (210x297 mm) standar naskah dinas.
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)

    font_name = gaya_cfg.get("font", "Times New Roman")
    ukuran = Pt(gaya_cfg.get("ukuran_font", 12))
    spasi = float(gaya_cfg.get("spasi", 1.5))

    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = ukuran
    pf = normal.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = spasi
    pf.space_after = Pt(6)

    # Heading bab: ALL CAPS, center, tebal (dibuat lewat helper karena
    # kapitalisasi isi teks dilakukan saat menulis paragraf).
    for nama, size in (("Heading 1", 14), ("Heading 2", 12), ("Heading 3", 12)):
        st = doc.styles[nama]
        st.font.name = font_name
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.paragraph_format.space_before = Pt(18 if nama == "Heading 1" else 12)
        st.paragraph_format.space_after = Pt(12 if nama == "Heading 1" else 6)
        st.paragraph_format.keep_with_next = True

    # Caption gambar/tabel: italic, center, di bawah objek.
    cap = _pastikan_style(doc, "Caption DRB")
    cap.font.name = font_name
    cap.font.size = Pt(10)
    cap.font.italic = True
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(4)
    cap.paragraph_format.space_after = Pt(12)

    # Placeholder ilustrasi yang belum digenerate.
    ph = _pastikan_style(doc, "Placeholder Gambar")
    ph.font.name = font_name
    ph.font.size = Pt(10)
    ph.font.italic = True
    ph.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    ph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    _terapkan_margin(doc, gaya_cfg.get("margin_cm", {}))
    return {
        "normal": "Normal",
        "bab": "Heading 1",
        "sub": "Heading 2",
        "subsub": "Heading 3",
        "caption": "Caption DRB",
        "placeholder": "Placeholder Gambar",
    }


def _pastikan_style(doc, nama):
    try:
        return doc.styles[nama]
    except KeyError:
        st = doc.styles.add_style(nama, WD_STYLE_TYPE.PARAGRAPH)
        st.quick_style = True
        return st


def _terapkan_margin(doc, margin_cm):
    """Margin standar naskah dinas: kiri 4 cm, atas/kanan/bawah 3 cm."""
    kiri = Cm(margin_cm.get("kiri", 4))
    atas = Cm(margin_cm.get("atas", 3))
    kanan = Cm(margin_cm.get("kanan", 3))
    bawah = Cm(margin_cm.get("bawah", 3))
    # Terapkan ke semua section yang sudah ada.
    for section in doc.sections:
        section.left_margin = kiri
        section.top_margin = atas
        section.right_margin = kanan
        section.bottom_margin = bawah


def pastikan_section_baru(doc):
    """Tambah satu section (untuk pergantian bagian front matter/badan)."""
    sec = doc.add_section(WD_SECTION_START.NEW_PAGE)
    return sec
