"""Test gaya dokumen DRB: font TNR 12, spasi 1.5, margin 4-3-3-4, style khusus."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import docx
import pytest

from tools.style_drb import terapkan_gaya


@pytest.fixture()
def doc_ber_gaya():
    d = docx.Document()
    nama_style = terapkan_gaya(
        d,
        {
            "font": "Times New Roman",
            "ukuran_font": 12,
            "spasi": 1.5,
            "margin_cm": {"kiri": 4, "atas": 3, "kanan": 3, "bawah": 3},
        },
    )
    return d, nama_style


def test_normal_font_dan_ukuran(doc_ber_gaya):
    d, _ = doc_ber_gaya
    n = d.styles["Normal"]
    assert n.font.name == "Times New Roman"
    assert n.font.size.pt == 12


def test_spasi_15(doc_ber_gaya):
    d, _ = doc_ber_gaya
    pf = d.styles["Normal"].paragraph_format
    assert pf.line_spacing == pytest.approx(1.5)


def test_margin_dari_profil(doc_ber_gaya):
    d, _ = doc_ber_gaya
    s = d.sections[0]
    assert round(s.left_margin.cm) == 4
    assert round(s.top_margin.cm) == 3
    assert round(s.right_margin.cm) == 3
    assert round(s.bottom_margin.cm) == 3


def test_style_khusus_ada(doc_ber_gaya):
    _, ns = doc_ber_gaya
    d, _ = doc_ber_gaya
    for k in ("caption", "placeholder"):
        assert ns[k] in [s.name for s in d.styles]


def test_heading_hitam_bold(doc_ber_gaya):
    d, _ = doc_ber_gaya
    h = d.styles["Heading 1"]
    assert h.font.bold is True
    assert h.font.color.rgb == docx.shared.RGBColor(0, 0, 0)
