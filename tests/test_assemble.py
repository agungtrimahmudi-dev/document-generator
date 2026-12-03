"""Test assembler: parsing markdown bab, penomoran per bab, manifest GEN."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import docx
import yaml
import pytest

from tools.assemble import parse_md, rakit, scan_captions
from tools.style_drb import terapkan_gaya

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture()
def profil():
    return yaml.safe_load((ROOT / "config" / "profil-sample.yaml").read_text(encoding="utf-8"))


@pytest.fixture()
def draft_mini(tmp_path):
    """Fixture mini: 2 bab, 2 gambar (1 file ada, 1 GEN), 1 tabel."""
    img = tmp_path / "mini.png"
    # PNG 1x1 valid
    import struct, zlib
    def chunk(t, data):
        c = t + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c))
    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    idat = zlib.compress(b"\x00\xff\x00\x00")
    img.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b""))
    d = tmp_path / "draft"
    d.mkdir()
    (d / "bab-I.md").write_text(
        "## Latar Belakang\nParagraf pertama.\n- butir satu\n- butir dua\n\nTabel: Ringkasan aktor\n| Aktor | Peran |\n|---|---|\n| Tamu | Mendaftar |\n",
        encoding="utf-8")
    (d / "bab-IV.md").write_text(
        f"## Skema Data\n![Skema entitas data]({img.name.replace(chr(92), '/')})\n<!--GEN: ilustrasi konsep registrasi | buat ilustrasi flat design formulir digital-->\n",
        encoding="utf-8")
    return d, img


def test_parse_md_blok():
    blok = parse_md("## A\nisi.\n### B\n- x\n")
    kinds = [b[0] for b in blok]
    assert kinds == ["h2", "p", "h3", "li"]


def test_parse_gen_marker():
    blok = parse_md("<!--GEN: deskripsi singkat | prompt panjang-->")
    assert blok[0][0] == "gen"
    assert blok[0][1] == "deskripsi singkat"
    assert blok[0][2] == "prompt panjang"


def test_penomoran_per_bab(profil, draft_mini):
    d, _ = draft_mini
    out = ROOT / ".tmp" / "runs" / "test-mini.docx"
    out.parent.mkdir(parents=True, exist_ok=True)
    _, manifest = rakit(ROOT / "config" / "profil-sample.yaml", d, out)
    assert out.exists() and out.stat().st_size > 10000
    doc = docx.Document(str(out))
    teks = "\n".join(p.text for p in doc.paragraphs)
    # konvensi the reference system: nomor arab per bab (Gambar 4.1), reset tiap bab
    assert "Gambar 4.1 Skema entitas data" in teks
    assert "Gambar 4.2 ilustrasi konsep registrasi" in teks
    # tabel di bab I bernomor sendiri
    assert "Tabel 1.1 Ringkasan aktor" in teks


def test_manifest_gen_menunggu(profil, draft_mini):
    d, _ = draft_mini
    _, _, manifest = scan_captions(profil, d)
    menunggu = [m for m in manifest if m["status"] == "menunggu"]
    assert len(menunggu) == 1
    assert menunggu[0]["prompt"].startswith("buat ilustrasi")


def test_tabel_terdeteksi_dengan_caption(profil, draft_mini):
    d, _ = draft_mini
    g, t, _m = scan_captions(profil, d)
    assert any(cap == "Ringkasan aktor" for _l, cap, _s in t)


def test_daftar_gambar_statis(profil, draft_mini):
    from tools.skeleton import BAB  # noqa: F401
    d, _ = draft_mini
    out = ROOT / ".tmp" / "runs" / "test-mini2.docx"
    out.parent.mkdir(parents=True, exist_ok=True)
    rakit(ROOT / "config" / "profil-sample.yaml", d, out)
    doc = docx.Document(str(out))
    teks = "\n".join(p.text for p in doc.paragraphs)
    assert "DAFTAR GAMBAR" in teks and "DAFTAR TABEL" in teks
