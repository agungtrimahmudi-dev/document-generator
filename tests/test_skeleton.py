"""Test kerangka DRB: urutan front matter + 8 heading bab + substitusi profil."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import docx
import yaml
import pytest

from tools.style_drb import terapkan_gaya
from tools.skeleton import bangun_front_matter, bab_headings, BAB

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture()
def profil():
    return yaml.safe_load((ROOT / "config" / "profil-sample.yaml").read_text(encoding="utf-8"))


@pytest.fixture()
def doc(profil):
    d = docx.Document()
    terapkan_gaya(d, profil["gaya"])
    return d


def _semua_teks(doc):
    return "\n".join(p.text for p in doc.paragraphs)


def test_urutan_front_matter(doc, profil):
    bangun_front_matter(doc, profil)
    t = _semua_teks(doc)
    pos = [t.find(x) for x in ("LEMBAR PENGESAHAN", "KATA PENGANTAR", "KONTROL DOKUMEN")]
    assert all(p >= 0 for p in pos), pos
    assert pos == sorted(pos), "urutan front matter salah"


def test_sampul_memuat_identitas(doc, profil):
    bangun_front_matter(doc, profil)
    t = _semua_teks(doc)
    assert profil["nama_aplikasi"] in t
    assert profil["nama_instansi"] in t
    assert profil["dokumen"]["jenis"].upper() in t


def test_placeholder_tertandai(doc, profil):
    """Field PERLU_ISI tidak boleh lolos diam-diam ke lembar pengesahan."""
    bangun_front_matter(doc, profil)
    t = _semua_teks(doc)
    assert "PERLU ISI" in t or "PERLU_ISI" in t  # terlihat jelas untuk diisi


def test_delapan_bab_lengkap(doc):
    n_before = len(doc.paragraphs)
    bab_headings(doc)
    t = _semua_teks(doc)
    for romawi, judul in BAB:
        assert romawi in t and judul in t
    # heading bab ditulis center bold via paragraf biasa (bukan style heading)
    assert len(doc.paragraphs) > n_before


def test_kontrol_dokumen_ada_tabel_revisi(doc, profil):
    bangun_front_matter(doc, profil)
    assert len(doc.tables) >= 2  # tabel identitas + tabel riwayat revisi
