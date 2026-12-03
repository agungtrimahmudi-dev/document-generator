"""Kerangka dokumen DRB: sampul, pengesahan, kata pengantar, kontrol dokumen,
8 heading bab. Isi prosa TIDAK dibuat di sini (agent-driven), hanya kerangka.

Input: profil dict (dari config/profil-<proyek>.yaml) + Document python-docx
yang style-nya sudah diterapkan via tools.style_drb.
"""
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor

BAB = [
    ("BAB I", "PENDAHULUAN"),
    ("BAB II", "GAMBARAN UMUM DAN PROSES BISNIS"),
    ("BAB III", "ANALISIS KEBUTUHAN"),
    ("BAB IV", "RANCANG BANGUN SISTEM"),
    ("BAB V", "RANCANG BANGUN DATA"),
    ("BAB VI", "RANCANG KEAMANAN INFORMASI"),
    ("BAB VII", "RENCANA IMPLEMENTASI DAN UJI KELAIKAN"),
    ("BAB VIII", "PENUTUP"),
]


def daftar_bab(profil):
    """Struktur bab dari profil YAML; fallback ke template 8 bab."""
    struktur = profil.get("struktur")
    if not struktur:
        return BAB
    return [(f"BAB {item['romawi']}", item["judul"].upper()) for item in struktur]


def _p(doc, text, style=None, align=None, bold=False, size=None, space_after=None,
       placeholder_merah=False):
    par = doc.add_paragraph(style=style)
    run = par.add_run(text)
    run.bold = bold
    if size:
        run.font.size = Pt(size)
    if placeholder_merah:
        run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    if align is not None:
        par.alignment = align
    if space_after is not None:
        par.paragraph_format.space_after = Pt(space_after)
    return par


def sampul(doc, profil):
    """Halaman sampul: logo, judul dokumen, nama aplikasi, instansi, tahun."""
    logo = profil.get("logo_path")
    if logo:
        try:
            par = doc.add_paragraph()
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.add_run().add_picture(logo, width=Cm(6))
        except FileNotFoundError:
            _p(doc, "[LOGO TIDAK DITEMUKAN]", align=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, "", space_after=18)
    _p(doc, profil["dokumen"]["jenis"].upper(), align=WD_ALIGN_PARAGRAPH.CENTER,
       bold=True, size=16, space_after=6)
    _p(doc, profil["nama_aplikasi"], align=WD_ALIGN_PARAGRAPH.CENTER,
       bold=True, size=14, space_after=24)
    _p(doc, profil["nama_instansi"], align=WD_ALIGN_PARAGRAPH.CENTER, size=13)
    unit = profil.get("unit_kerja", "")
    if unit and not unit.startswith("PERLU_ISI"):
        _p(doc, unit, align=WD_ALIGN_PARAGRAPH.CENTER, size=13)
    _p(doc, str(profil["tahun"]), align=WD_ALIGN_PARAGRAPH.CENTER, size=13)


def lembar_pengesahan(doc, profil):
    """Lembar pengesahan + tempat tanda tangan."""
    dok = profil["dokumen"]
    _p(doc, "LEMBAR PENGESAHAN", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
       size=14, space_after=12)
    nomor = dok["nomor"]
    nomor_merah = nomor.startswith("PERLU_ISI")
    if nomor_merah:
        nomor = "(PERLU ISI: nomor dokumen)"
    _p(
        doc,
        f"Dokumen \"{profil['dokumen']['jenis']} {profil['nama_aplikasi']}\" "
        f"nomor {nomor} versi {dok['versi']} tahun {profil['tahun']} "
        "disusun untuk memenuhi kebutuhan dokumentasi pembangunan aplikasi.",
        placeholder_merah=nomor_merah,
        space_after=24,
    )
    for anggota in profil.get("tim_penyusun", []):
        nama = anggota.get("nama", "")
        if nama.startswith("PERLU_ISI"):
            nama = "(PERLU ISI: nama penyusun)"
        _p(doc, f"{anggota.get('peran','')}", space_after=0)
        _p(doc, "", space_after=36)
        _p(doc, f"{nama}", bold=True, space_after=0,
           placeholder_merah=nama.startswith("(PERLU ISI"))
        jabatan = anggota.get("jabatan", "")
        if jabatan.startswith("PERLU_ISI"):
            jabatan = "(PERLU ISI: jabatan)"
        _p(doc, f"{jabatan}", space_after=12,
           placeholder_merah=jabatan.startswith("(PERLU ISI"))


def kata_pengantar(doc, profil):
    """Kata pengantar berisi teks formal utuh; hanya tanggal tanda tangan merah."""
    _p(doc, "KATA PENGANTAR", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
       size=14, space_after=12)
    _p(
        doc,
        "Puji syukur kami panjatkan ke hadirat Tuhan Yang Maha Esea karena atas "
        "rahmat dan karunia-Nya penyusunan "
        f"{profil['dokumen']['jenis']} {profil['nama_aplikasi']} tahun "
        f"{profil['tahun']} ini dapat diselesaikan dengan baik.",
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    )
    _p(
        doc,
        "Dokumen ini disusun untuk mendokumentasikan rancang bangun aplikasi yang "
        "telah dibangun dan beroperasi pada lingkungan "
        f"{profil.get('unit_kerja', profil['nama_instansi'])}, mencakup gambaran "
        "umum dan arsitektur sistem, analisis kebutuhan dan perancangan sistem, "
        "serta rancang bangun basis datanya. Penyusunan dokumen ini sekaligus "
        "memenuhi kebutuhan dokumentasi tahapan siklus pembangunan aplikasi "
        "sebagaimana diatur dalam ketentuan Sistem Pemerintahan Berbasis Elektronik.",
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    )
    _p(
        doc,
        "Ucapan terima kasih kami sampaikan kepada pimpinan serta seluruh pihak "
        "yang telah memberikan bimbingan, masukan, dan dukungan selama proses "
        "pembangunan aplikasi maupun penyusunan dokumen ini.",
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    )
    _p(
        doc,
        "Kami menyadari bahwa dokumen ini masih memiliki keterbatasan. Oleh karena "
        "itu, kritik dan saran yang membangun sangat kami harapkan demi "
        "penyempurnaannya. Akhir kata, semoga dokumen ini bermanfaat bagi instansi "
        "maupun pihak yang akan mengelola dan mengembangkan aplikasi selanjutnya.",
        align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    )
    # First line indent untuk keempat paragraf prosa kata pengantar.
    for p in doc.paragraphs[-4:]:
        if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            p.paragraph_format.first_line_indent = Cm(1)
    # Blok penutup rata kanan; tanggal mengikuti profil (boleh kosong saat draft).
    kota = profil.get("kota", "")
    tgl = profil.get("tanggal_pengesahan", "")
    if str(tgl).startswith("[") or str(tgl).startswith("PERLU_ISI"):
        tgl = "-"
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    par.add_run(f"{kota}, {tgl}")
    par2 = doc.add_paragraph("Tim Penyusun")
    par2.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def kontrol_dokumen(doc, profil):
    """Tabel riwayat revisi dan identitas dokumen."""
    _p(doc, "KONTROL DOKUMEN", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
       size=14, space_after=12)
    dok = profil["dokumen"]
    nomor = dok["nomor"]
    nomor_merah = nomor.startswith("PERLU_ISI")
    if nomor_merah:
        nomor = "(PERLU ISI: nomor dokumen)"
    tbl = doc.add_table(rows=2, cols=2)
    tbl.style = "Table Grid"
    ident = [("Nama Dokumen", f"{dok['jenis']} {profil['nama_aplikasi']}"),
             ("Nomor / Versi", f"{nomor} / {dok['versi']}")]
    for i, (k, v) in enumerate(ident):
        tbl.rows[i].cells[0].text = k
        cell_v = tbl.rows[i].cells[1]
        cell_v.text = v
        if nomor_merah and i == 1:
            for par in cell_v.paragraphs:
                for run in par.runs:
                    run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    _p(doc, "", space_after=6)
    _p(doc, "Riwayat Revisi", bold=True, space_after=4)
    rev = doc.add_table(rows=2, cols=4)
    rev.style = "Table Grid"
    header = ["Versi", "Tanggal", "Uraian Perubahan", "Penyusun"]
    for c, h in enumerate(header):
        rev.rows[0].cells[c].text = h
    rev.rows[1].cells[0].text = str(dok["versi"])
    rev.rows[1].cells[1].text = "-"
    rev.rows[1].cells[2].text = "Penyusunan awal dokumen"
    rev.rows[1].cells[3].text = "Tim Penyusun"


def daftar_isi_placeholder(doc):
    """Daftar isi/tabel/gambar. Diisi field TOC Word yang bisa di-update."""
    _p(doc, "DAFTAR ISI", align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
       size=14, space_after=12)
    # Field TOC asli Word: user tekan F9 / Update Field saat membuka dokumen.
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    par = doc.add_paragraph()
    run = par.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r'TOC \o "1-3" \h \z \u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "Update field ini (blok semua -> F9) setelah dokumen selesai."
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr, fld_sep, txt, fld_end):
        run._r.append(el)


def bab_headings(doc, mulai_halaman_baru=False):
    """Tambah heading BAB I..VIII kosong (isi oleh assembler dari draft md)."""
    for romawi, judul in BAB:
        doc.add_page_break()
        _p(doc, romawi, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14,
           space_after=0)
        _p(doc, judul, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, size=14,
           space_after=12)


def bangun_front_matter(doc, profil):
    """Seluruh front matter dalam urutan final."""
    sampul(doc, profil)
    doc.add_page_break()
    lembar_pengesahan(doc, profil)
    doc.add_page_break()
    kata_pengantar(doc, profil)
    doc.add_page_break()
    kontrol_dokumen(doc, profil)
    doc.add_page_break()
    daftar_isi_placeholder(doc)
