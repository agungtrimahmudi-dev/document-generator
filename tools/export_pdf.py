"""Ekspor DOCX ke PDF via MS Word COM (pywin32).

Syarat: MS Word terpasang (terverifikasi di laptop ini). Script idempoten:
menimpa PDF lama tanpa bertanya. Instance Word ditutup rapi setelah selesai.
"""
import argparse
import sys
from pathlib import Path


def docx_ke_pdf(docx_path, pdf_path=None):
    docx_path = Path(docx_path).resolve()
    if not docx_path.exists():
        raise FileNotFoundError(f"DOCX tidak ditemukan: {docx_path}")
    if pdf_path is None:
        pdf_path = docx_path.with_suffix(".pdf")
    pdf_path = Path(pdf_path).resolve()

    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        dok = word.Documents.Open(str(docx_path), ReadOnly=True)
        try:
            # Update semua field (TOC) sebelum ekspor supaya daftar isi terisi.
            dok.Fields.Update()
            for toc in dok.TablesOfContents:
                toc.Update()
            # 17 = wdExportFormatPDF
            dok.ExportAsFixedFormat(
                str(pdf_path),
                ExportFormat=17,
                OpenAfterExport=False,
                OptimizeFor=0,
                CreateBookmarks=1,
            )
        finally:
            dok.Close(SaveChanges=False)
    finally:
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()

    if not pdf_path.exists():
        raise RuntimeError("Ekspor selesai tapi PDF tidak ditemukan")
    return pdf_path


def main():
    ap = argparse.ArgumentParser(description="Konversi DOCX ke PDF via MS Word")
    ap.add_argument("docx")
    ap.add_argument("--out", default=None, help="path PDF keluaran (opsional)")
    args = ap.parse_args()
    pdf = docx_ke_pdf(args.docx, args.out)
    print(f"PDF: {pdf}")


if __name__ == "__main__":
    sys.exit(main())
