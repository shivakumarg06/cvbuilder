"""Build, verify, and optionally sync both CV editions (2-page and 3-page)."""

import argparse
import shutil
import subprocess
import sys
from pathlib import Path
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = ROOT / "output" / "2026"

TARGETS = [
    (ROOT / "src" / "build_cv.py", "Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026", 2),
    (ROOT / "src" / "build_cv_3page.py", "Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026_3Page", 3),
]


def main():
    parser = argparse.ArgumentParser(description="Build and verify ATS-optimized CV editions.")
    parser.add_argument(
        "--sync-documents",
        action="store_true",
        help="Also copy generated PDF and DOCX files to ~/Documents/CV/2026",
    )
    args = parser.parse_args()

    for script, stem, expected_pages in TARGETS:
        print(f"Running {script.name}...")
        subprocess.run([sys.executable, str(script)], check=True)

        pdf_path = OUTPUT_DIR / f"{stem}.pdf"
        docx_path = OUTPUT_DIR / f"{stem}.docx"
        if not pdf_path.exists() or not docx_path.exists():
            raise FileNotFoundError(f"Expected outputs missing for {stem}")

        reader = PdfReader(str(pdf_path))
        actual_pages = len(reader.pages)
        print(f"  Verified {pdf_path.name}: {actual_pages} page(s) (expected {expected_pages})")
        if actual_pages != expected_pages:
            raise RuntimeError(f"Page count mismatch for {pdf_path.name}: got {actual_pages}, expected {expected_pages}")

    if args.sync_documents:
        dest = Path.home() / "Documents" / "CV" / "2026"
        dest.mkdir(parents=True, exist_ok=True)
        for _, stem, _ in TARGETS:
            for ext in (".pdf", ".docx"):
                src = OUTPUT_DIR / f"{stem}{ext}"
                shutil.copy2(src, dest / src.name)
        print(f"Synced all 4 outputs to {dest}")


if __name__ == "__main__":
    main()
