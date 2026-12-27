# The Digital Twin of Polymer Matrix Composites—From Non-Destructive Testing to Property Prediction: A Scoping Review

[![DOI](https://zenodo.org/badge/1446809201.svg)](https://doi.org/10.5281/zenodo.24319924)

This repository contains the supplementary materials (review protocol, PRISMA-ScR checklist, database exports, screening data, and helper scripts) for the PRISMA-ScR scoping review of digital twins (DTs) of polymer matrix composites (PMCs).

**Search overview.** The main search in Scopus and Web of Science (WoS) was run on 20 March 2026 (2011–2026, English) and yielded 74 records (38 Scopus, 36 WoS), corresponding to 46 unique sources after deduplication. A supplementary search in IEEE Xplore and PubMed used the same three-part query, with database date-added fields restricted to entries added on or before 20 March 2026 (see `./data/Review_Protocol_PMC_DT.pdf`, Section 3, for the full search strings and eligibility criteria). The supplementary search added 6 export records (2 IEEE Xplore, 4 PubMed), of which 3 overlapped with Scopus/WoS, giving **49 unique sources** in total: 41 included, 4 excluded at full-text eligibility assessment, and 4 not retrieved (full texts inaccessible).

## Contents

### 1. Project and environment files

- `pyproject.toml` — project metadata and dependencies (Python ≥ 3.12; `pandas`, `openpyxl`, `argparse`, and `pyreadline3` on Windows for interactive Tab completion). Configured with `[tool.poetry] package-mode = false` (non-package mode).
- `poetry.lock`, `uv.lock` — lockfiles for Poetry and `uv`, respectively.
- `.python-version` — pinned Python version (`3.12`).
- `.gitignore` — ignores Python bytecode, build artifacts, and `.venv`.

### 2. Data files (`./data/`)


- `./data/Review_Protocol_PMC_DT.pdf` —  Review protocol (2 pages, unregistered): research questions RQ1–RQ3, eligibility criteria, full Scopus / Web of Science search strings and explanation of the supplementary IEEE Xplore / PubMed search, dual-reviewer screening procedure, DT maturity tiers (Tier A / B / C) and four thematic clusters, and the PRISMA flow summary (74 main records → 49 unique sources → 41 included).
- `./data/PRISMA-ScR Checklist.pdf` —  Completed PRISMA-ScR checklist (items 1–22), with item-by-item page references updated for the revised manuscript and reference to the review protocol (Item 5: protocol not registered, provided as a supplementary file and in this repository).
- `./data/screening.xlsm` —  Screening workbook logging the inclusion/exclusion decision for every screened unique record. Now covers **49 records** (up from 46), incorporating the supplementary IEEE Xplore and PubMed hits. Main columns on `Sheet1`: record number, `year`, `name` (title), `doi`, `Inclusion/Exclusion` (`Included` = 41, `Excluded` = 4; the 4 not-retrieved records have a blank decision cell), `Reason`, `Cluster`, `Clusterization rationale` (renamed from `Classification rationale`), and `Source DB` (`Scopus`, `WoS`, `Scopus + WoS`, `IEEE Xplore`, `PubMed`, `Scopus + WoS + PubMed`). Below the record table are descriptions of the four thematic clusters and summary count blocks by screening status and source database.
- `./data/raw_export` — directory with the raw database export files:
  - `./data/raw_export/scopus_export.csv` — raw Scopus CSV export (38 records; malformed field quoting/boundaries, fixed by `fix_scopus.py`).
  - `./data/raw_export/scopus_export_fixed.xlsx` — cleaned Scopus table produced by `./scripts/fix_scopus.py` from `scopus_export.csv`, with correct data split and column titles.
  - `./data/raw_export/wos_export.xlsx` — raw Web of Science export (36 records, `Sheet1`).
  - `./data/raw_export/ieee_export.csv` —  Raw IEEE Xplore CSV export from the supplementary search (2 records, 26 metadata fields). Note: semicolon-delimited (`;`) and encoded in Windows-1252 (not UTF-8).
  - `./data/raw_export/pubmed_export.csv` —  Raw PubMed CSV export from the supplementary search (4 records: PMID, Title, Authors, Citation, Journal/Book, Publication Year, Create Date, PMCID, DOI, etc.). Semicolon-delimited, UTF-8 with BOM.
- `./data/additional_search_ieee_pubmed/` —  directory documenting the supplementary database searches:
  - `./data/additional_search_ieee_pubmed/additional_search.txt` — exact reproducible search URLs: line 1 is the IEEE Xplore search URL (All Metadata three-group query, date-added range up to 20 March 2026), line 2 is the PubMed search URL (`[tiab]` three-group query, publication date 2011-01-01 to 2026-12-31, entry date (`edat`) up to 2026-03-20, journal article / review publication types, English language, preprints excluded).
- `./data/scopus_wos_merged.xlsx` — merged workbook created with `./scripts/merge_scopus_wos.py` from the fixed Scopus and the WoS exports (74 records → 46 unique sources on `Combined_Data`, plus `Scopus_Original`, `WoS_Original`, and `Statistics` sheets).

### 3. Helper scripts (`./scripts/`)

- `./scripts/fix_scopus.py` — repairs the malformed Scopus CSV export (broken quoting / field boundaries) and writes the cleaned table to `.xlsx` or `.csv` based on the output extension. This is how `scopus_export_fixed.xlsx` was produced from `scopus_export.csv`:

  ```
  python scripts/fix_scopus.py data/raw_export/scopus_export.csv data/raw_export/scopus_export_fixed.xlsx
  ```

- `./scripts/merge_scopus_wos.py` — combines the Scopus and WoS exports into a single Excel workbook with deduplication: papers are matched across the databases by DOI first, then by title similarity (with year / first-author boosts). The result contains four sheets: `Combined_Data` (unique papers), `Scopus_Original` (all Scopus records), `WoS_Original` (all WoS records) and `Statistics`:

  ```
  python scripts/merge_scopus_wos.py data/raw_export/scopus_export_fixed.xlsx data/raw_export/wos_export.xlsx -o data/scopus_wos_merged.xlsx
  ```

## Installation and running the scripts

Set up the environment with `uv` (`uv sync`) or Poetry (`poetry install`), or install the dependencies from `pyproject.toml` directly into a Python 3.12+ environment. Then run the scripts from the repository root using `uv run python ...`, `poetry run python ...`, or the activated environment's `python`.

Both scripts can also be run with no arguments: missing file paths are prompted for interactively, and for Excel inputs the sheets are listed so one can be picked by number or name (Enter keeps the default). In an interactive terminal the path prompts support Tab completion of file and directory names (type a leading `"` to complete paths containing spaces); piped runs skip all prompts and fall back to defaults (first sheet, `<input_stem>_fixed.xlsx` / `<scopus_stem>_combined.xlsx`). On Windows, Tab completion additionally requires `pyreadline3` — included in dependencies (`win32` only).

Run `python scripts/<script>.py --help` for the full list of options (encoding, sheet overrides, title similarity threshold, etc.).
