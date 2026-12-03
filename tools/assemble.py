"""Rakit DOCX DRB utuh dari profil YAML + draft markdown per bab.

Konvensi draft markdown (subset sengaja kecil agar deterministik):
  ## Judul Sub-bab        -> Heading 2
  ### Judul Sub-sub       -> Heading 3
  paragraf biasa          -> Normal rata kiri-kanan
  - butir                 -> List Bullet
  ![caption](path.jpg)    -> gambar + caption "Gambar <bab>.<n>" di bawah
  <!--GEN: desk | prompt-->  -> slot ilustrasi AI; kotak abu bila PNG belum ada,
                                otomatis diganti jika assets/ilustrasi/ilustrasi-NN.png sudah disiapkan
  Tabel: caption          -> caption tabel berikutnya (dicetak DI ATAS tabel)
  | a | b |               -> tabel (baris |---| dilewati)

Penomoran Gambar/Tabel reset per bab (Gambar IV.2 dst). Slot GEN tetap
mendapat nomor agar posisi stabil saat ilustrasi selesai dibuat.
"""
import argparse
import re
import sys
from pathlib import Path

import yaml
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from tools.skeleton import bangun_front_matter  # noqa: E402
from tools.skeleton import daftar_bab  # noqa: E402
from tools.style_drb import terapkan_gaya  # noqa: E402

ROMAWI_KE_ANGKA = {}
STEM_BAB = {}


def _indeks_bab(profil):
    """Hitung ulang pemetaan bab dari profil (dipanggil sebelum rakit)."""
    ROMAWI_KE_ANGKA.clear()
    STEM_BAB.clear()
    for i, (r, _) in enumerate(daftar_bab(profil)):
        ROMAWI_KE_ANGKA[r] = i + 1
        STEM_BAB[r] = r.split()[-1].lower()  # "BAB IV" -> "iv"


GEN_RE = re.compile(r"<!--GEN:\s*(.+?)\s*\|\s*(.+?)-->")
IMG_RE = re.compile(r"^!\[(.*?)\]\((.+?)\)\s*$")
LEBAR_GAMBAR_CM = 13


def file_bab(draft_dir, romawi):
    """Path draft markdown untuk satu bab: bab-<romawi-kecil>.md."""
    return Path(draft_dir) / f"bab-{STEM_BAB[romawi]}.md"


def parse_md(text):
    """Ubah teks markdown bab menjadi list blok terstruktur."""
    blok = []
    buf_par = []
    pending_tabel_caption = None

    def flush_par():
        nonlocal buf_par
        if buf_par:
            blok.append(("p", " ".join(buf_par).strip()))
            buf_par = []

    for raw in text.splitlines():
        line = raw.rstrip()
        # Jejak sumber internal (<!-- src: ... -->) tidak pernah masuk dokumen.
        if re.search(r"<!--\s*src:", line):
            continue
        m_gen = GEN_RE.search(line)
        m_img = IMG_RE.match(line.strip())
        if m_gen:
            flush_par()
            blok.append(("gen", m_gen.group(1).strip(), m_gen.group(2).strip()))
        elif m_img:
            flush_par()
            blok.append(("img", m_img.group(1).strip(), m_img.group(2).strip()))
        elif line.startswith("## "):
            flush_par()
            blok.append(("h2", line[3:].strip()))
        elif line.startswith("### "):
            flush_par()
            blok.append(("h3", line[4:].strip()))
        elif line.startswith("- "):
            flush_par()
            blok.append(("li", line[2:].strip()))
        elif line.startswith("Tabel:"):
            pending_tabel_caption = line[len("Tabel:"):].strip()
        elif line.startswith("|"):
            flush_par()
            cells = [c.strip() for c in line.strip("|").split("|")]
            if not all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                blok.append(("trow", cells, pending_tabel_caption))
                pending_tabel_caption = None
        elif not line.strip():
            flush_par()
        else:
            buf_par.append(line.strip())
    flush_par()
    return _gabung_tabel(blok)


def _gabung_tabel(blok):
    """Gabungkan blok trow berurutan menjadi satu blok tabel."""
    out, i = [], 0
    while i < len(blok):
        if blok[i][0] == "trow":
            caption = blok[i][2]
            rows = [blok[i][1]]
            while i + 1 < len(blok) and blok[i + 1][0] == "trow":
                i += 1
                rows.append(blok[i][1])
            out.append(("table", rows, caption))
        else:
            out.append(blok[i])
        i += 1
    return out


def _kotak_placeholder(par):
    """Beri bingkai + abu-abu pada paragraf placeholder."""
    ppr = par._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    for tepi in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{tepi}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "12")
        el.set(qn("w:color"), "808080")
        el.set(qn("w:space"), "6")
        pbdr.append(el)
    ppr.append(pbdr)


class Rakit:
    """Renderer dokumen dengan penomoran per bab."""

    def __init__(self, doc, profil):
        self.doc = doc
        self.profil = profil
        self.root = ROOT
        self.gambar = []   # (nomor_label, caption, status)
        self.tabel = []
        self.gen_slot = 0
        self.manifest = []  # dict(nn, deskripsi, prompt, status)

    def render_bab(self, nomor_bab, blok):
        self.bab_no = nomor_bab
        self.fig_n = 0
        self.tab_n = 0
        for b in blok:
            getattr(self, f"_b_{b[0]}")(*b[1:])

    def _b_h2(self, teks):
        self.doc.add_paragraph(teks, style="Heading 2")

    def _b_h3(self, teks):
        self.doc.add_paragraph(teks, style="Heading 3")

    def _b_p(self, teks):
        par = self.doc.add_paragraph(teks)
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        # First line indent standar naskah dinas untuk paragraf prosa isi.
        par.paragraph_format.first_line_indent = Cm(1)

    def _b_li(self, teks):
        self.doc.add_paragraph(teks, style="List Bullet")

    def _nomor(self, jenis, n):
        return f"{jenis} {self.bab_no}.{n}"

    def _b_img(self, caption, path):
        # Pertahanan: buang nomor "Gambar X.Y" yang ditulis manual di sumber,
        # karena penomoran adalah tugas assembler.
        caption = re.sub(r"^Gambar \d+\.\d+\s+", "", caption)
        self.fig_n += 1
        label = self._nomor("Gambar", self.fig_n)
        penuh = (self.root / path).resolve()
        try:
            par = self.doc.add_paragraph()
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.add_run().add_picture(str(penuh), width=Cm(LEBAR_GAMBAR_CM))
            status = "terisi"
        except FileNotFoundError:
            status = self._slot_kosong(label, caption, f"[FILE GAMBAR TIDAK ADA: {path}]")
        cap = self.doc.add_paragraph(f"{label} {caption}", style="Caption DRB")
        self.gambar.append((label, caption, status))

    def _b_gen(self, deskripsi, prompt):
        deskripsi = re.sub(r"^Gambar \d+\.\d+\s+", "", deskripsi)
        self.fig_n += 1
        label = self._nomor("Gambar", self.fig_n)
        self.gen_slot += 1
        nn = self.gen_slot
        # Folder aset ilustrasi diturunkan dari lokasi logo profil: ../ilustrasi
        base_assets = Path(self.profil["logo_path"]).parent
        kandidat = base_assets / "ilustrasi" / f"ilustrasi-{nn:02d}.png"
        par = self.doc.add_paragraph(style="Placeholder Gambar")
        if kandidat.exists():
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.add_run().add_picture(str(kandidat), width=Cm(LEBAR_GAMBAR_CM))
            status = "terisi"
        else:
            par.add_run(f"[GAMBAR PERLU DIGENERATE #{nn:02d}] {deskripsi}\nPROMPT: {prompt}")
            _kotak_placeholder(par)
            status = "menunggu"
        self.doc.add_paragraph(f"{label} {deskripsi}", style="Caption DRB")
        self.gambar.append((label, deskripsi, status))
        self.manifest.append({"nn": nn, "label": label, "deskripsi": deskripsi,
                              "prompt": prompt, "status": status})

    def _slot_kosong(self, label, caption, pesan):
        par = self.doc.add_paragraph(pesan, style="Placeholder Gambar")
        _kotak_placeholder(par)
        return "file-hilang"

    def _b_table(self, rows, caption):
        self.tab_n += 1
        label = self._nomor("Tabel", self.tab_n)
        if caption:
            caption = re.sub(r"^Tabel \d+\.\d+\s+", "", caption)
            self.doc.add_paragraph(f"{label} {caption}", style="Caption DRB")
            self.tabel.append((label, caption, "terisi"))
        ncols = max(len(r) for r in rows)
        tbl = self.doc.add_table(rows=len(rows), cols=ncols)
        tbl.style = "Table Grid"
        for r, rowdata in enumerate(rows):
            for c in range(ncols):
                cell = tbl.rows[r].cells[c]
                cell.text = rowdata[c] if c < len(rowdata) else ""
                if r == 0:
                    for run in cell.paragraphs[0].runs:
                        run.bold = True


def scan_captions(profil, draft_dir):
    """Pass pertama: kumpulkan daftar gambar/tabel tanpa menulis dokumen."""
    _indeks_bab(profil)
    doc_scratch = Document()
    terapkan_gaya(doc_scratch, profil["gaya"])
    r = Rakit(doc_scratch, profil)
    for romawi, judul in daftar_bab(profil):
        f = file_bab(draft_dir, romawi)
        if not f.exists():
            continue
        r.render_bab(ROMAWI_KE_ANGKA[romawi], parse_md(f.read_text(encoding="utf-8")))
    return r.gambar, r.tabel, r.manifest


def rakit(profil_path, draft_dir, out_path):
    profil = yaml.safe_load(Path(profil_path).read_text(encoding="utf-8"))
    draft_dir = Path(draft_dir)
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    g, t, _ = scan_captions(profil, draft_dir)

    doc = Document()
    terapkan_gaya(doc, profil["gaya"])
    bangun_front_matter(doc, profil)

    # Daftar Gambar & Daftar Tabel statis (penomoran deterministik).
    doc.add_page_break()
    _statis_list(doc, "DAFTAR GAMBAR", g)
    doc.add_page_break()
    _statis_list(doc, "DAFTAR TABEL", t)

    r = Rakit(doc, profil)
    for romawi, judul in daftar_bab(profil):
        f = file_bab(draft_dir, romawi)
        doc.add_page_break()
        _judul_bab(doc, romawi, judul)
        if f.exists():
            r.render_bab(ROMAWI_KE_ANGKA[romawi], parse_md(f.read_text(encoding="utf-8")))
        else:
            doc.add_paragraph(f"[BAB BELUM DITULIS - draft {f.name} tidak ditemukan]",
                              style="Placeholder Gambar")
    doc.save(out_path)

    manifest_path = out_path.parent / "gambar-perlu-generate.md"
    tulis_manifest(manifest_path, r.manifest)
    return out_path, r.manifest


def _judul_bab(doc, romawi, judul):
    for teks in (romawi, judul):
        par = doc.add_paragraph(teks)
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in par.runs:
            run.bold = True
            run.font.size = Pt(14)


def _statis_list(doc, judul, entries):
    par = doc.add_paragraph(judul)
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in par.runs:
        run.bold = True
        run.font.size = Pt(14)
    if not entries:
        doc.add_paragraph("(belum ada)", style="Caption DRB")
        return
    for label, caption, status in entries:
        tag = "" if status == "terisi" else "  [{}]".format(status.upper())
        doc.add_paragraph(f"{label}  {caption}{tag}")


def tulis_manifest(path, manifest):
    lines = ["# Manifest gambar perlu digenerate",
             "",
             "Generate ilustrasinya di ChatGPT/Gemini, simpan sesuai nama file:",
             ""]
    ada = False
    for m in manifest:
        if m["status"] != "menunggu":
            continue
        ada = True
        lines += [f"## {m['label']} -> simpan sebagai `ilustrasi-{m['nn']:02d}.png`",
                  f"Deskripsi: {m['deskripsi']}",
                  "",
                  "PROMPT (copy-paste):",
                  "```",
                  m["prompt"],
                  "```",
                  ""]
    if not ada:
        lines.append("(tidak ada slot yang menunggu - semua terisi)")
    Path(path).write_text("\n".join(lines), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Rakit DOCX DRB dari draft markdown")
    ap.add_argument("--profil", required=True)
    ap.add_argument("--draft", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    out, manifest = rakit(args.profil, args.draft, args.out)
    menunggu = sum(1 for m in manifest if m["status"] == "menunggu")
    print(f"DOKUMEN: {out}")
    print(f"SLOT MENUNGGU ILUSTRASI: {menunggu} (lihat {Path(out).parent / 'gambar-perlu-generate.md'})")


if __name__ == "__main__":
    main()
