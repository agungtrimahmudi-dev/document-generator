"""Render semua file .mmd di folder diagrams ke PNG via mermaid-cli (mmdc).

Fallback: jika mmdc belum terpasang, cetak instruksi dan keluar non-zero.
Pemakaian: python tools/render_diagrams.py [--hanya nama-file.mmd]
"""
import argparse
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DIAGRAMS = ROOT / "konteks" / "sample" / "diagrams"

# Skala tinggi agar tajam saat dicetak (dokumen pemerintah sering dicetak).
# Browser: Edge lokal via puppeteer config (tidak ada Chromium bawaan puppeteer).
PPTR_CONFIG = ROOT / "tools" / "puppeteer-config.json"
PARAMS = ["--scale", "3", "--backgroundColor", "white", "-p", str(PPTR_CONFIG)]


def mmdc_path():
    exe = shutil.which("mmdc")
    if exe:
        return [exe]
    npx = shutil.which("npx")
    if npx:
        return [npx, "-y", "@mermaid-js/mermaid-cli"]
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--hanya", default=None, help="render satu file saja")
    args = ap.parse_args()

    cmd = mmdc_path()
    if cmd is None:
        print("mmdc tidak ditemukan. Instal dengan:")
        print("  npm install -g @mermaid-js/mermaid-cli")
        return 1

    files = sorted(DIAGRAMS.glob("*.mmd"))
    if args.hanya:
        files = [f for f in files if f.name == args.hanya]
    gagal = []
    for f in files:
        out = f.with_suffix(".png")
        print(f"render {f.name} -> {out.name} ...", flush=True)
        r = subprocess.run(cmd + PARAMS + ["-i", str(f), "-o", str(out)],
                           capture_output=True, text=True, timeout=180)
        if r.returncode == 0 and out.exists():
            print(f"  OK ({out.stat().st_size} bytes)")
        else:
            gagal.append(f.name)
            print("  GAGAL:", (r.stderr or r.stdout)[-500:])
    if gagal:
        print("Gagal:", ", ".join(gagal))
        return 1
    print(f"Selesai: {len(files)} diagram.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
