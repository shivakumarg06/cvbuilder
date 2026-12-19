# cvbuilder

ATS-optimized CV generator and versioned output archive for **Shiva Kumar G — Senior Lead Azure Infrastructure & Automation Engineer**.

## Structure

```text
cvbuilder/
├── build_all.py          # Builds both editions, verifies page counts, optionally syncs to ~/Documents/CV/2026
├── requirements.txt      # Python dependencies (python-docx, reportlab, pypdf)
├── src/
│   ├── build_cv.py       # 2-page compact ATS edition
│   └── build_cv_3page.py # 3-page executive ATS edition
├── docs/
│   └── ats_cv_draft.md   # Clean Markdown source/reference
├── archive/
│   ├── 2019/
│   │   └── SHIVA KUMAR_CV_DEVOPS.pdf
│   ├── 2023/
│   │   └── Shiva_Kumar_G_Senior_DevOps_Engineer_CV_2023.pdf
│   └── 2024/
│       └── Shiva_Kumar_G_Senior_DevOps_Engineer_CV_2024.pdf
└── output/
    └── 2026/             # Exported PDF & DOCX deliverables (versioned alongside code)
        ├── Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026.pdf
        ├── Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026.docx
        ├── Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026_3Page.pdf
        └── Shiva_Kumar_G_Senior_Lead_Azure_Infrastructure_Engineer_2026_3Page.docx
```

## Quick Start

```powershell
pip install -r requirements.txt
python build_all.py
```

To also copy the generated files to `C:\Users\<user>\Documents\CV\2026\`:

```powershell
python build_all.py --sync-documents
```

## Design Principles

- **100% ATS-safe single-column layout** — no sidebars, photos, badge images, or layout tables in DOCX.
- **Dual editions** — compact **2-page** version for quick screening and **3-page** executive version for full depth across 16+ years.
- **Single-command reproducibility** — `build_all.py` regenerates both PDF and DOCX files and verifies exact page counts.
- **No external certification hyperlinks** — clean plain-text certification records with active dates.

> **Privacy Note:** Because exported CVs contain personal contact information, keep this repository **Private** on GitHub.
