# BioReviewPy

> **Current development release: BioReviewPy v0.30.42.** See the [GitHub v0.30.42 tag](https://github.com/rodrigomartins1391-blip/BioReviewPy/tree/v0.30.42) and the [Zenodo record labeled v0.30.42](https://doi.org/10.5281/zenodo.23462602). The previously validated v0.23.1 release remains archived separately.

**BioReviewPy** is an open-source Python application designed to support bibliographic data management and screening workflows in biomedical systematic reviews and evidence-synthesis projects.

The software integrates bibliographic file importation, metadata harmonization, duplicate detection, manual verification of uncertain matches, record classification, screening support, audit tracking, and export of cleaned datasets within a single workflow. Its deduplication strategy is intentionally conservative: uncertain matches are retained for researcher review rather than being automatically deleted.

## Main features

- Automatic detection of supported bibliographic databases and compatible export formats
- Importation of records from multiple bibliographic sources
- Metadata cleaning and harmonization
- Automatic detection of exact duplicates
- Fuzzy matching for potentially duplicated records
- Manual confirmation or rejection of uncertain duplicate matches
- Identification and classification of systematic reviews and meta-analyses
- Sequential title/abstract screening with Include / Exclude / Maybe decisions
- Standardized exclusion-reason menu with multilingual support
- PRISMA 2020 preview and high-resolution export (PNG, JPG, and PDF)
- PRISMA-oriented record tracking
- Reproducibility and audit reports
- Export of cleaned datasets and audit tables
- Bibliometric dataset preparation for selected workflows
- Multilingual interface: English, Portuguese, and Spanish
- Optional cloud-based collaboration and an independent bibliometrics module in the current development source (not part of the original quantitative validation)

## Supported databases and recognized import formats

| Database | Recognized/importable formats |
|---|---|
| PubMed | NBIB, TXT, CSV |
| ERIC | NBIB |
| Web of Science | TXT/CIW, RIS, CSV, XLSX, XLS, HTML, BIB |
| Scopus | TXT, RIS, CSV, BIB |
| Embase | RIS, TXT, CSV, XML, DOCX, XLSX, PDF |
| LILACS/BVS | RIS, TXT, CSV |
| Cochrane Library | TXT |
| SciELO | BIB |

BioReviewPy attempts to identify the source database and compatible file structure automatically, reducing the need for manual file conversion before processing.

## General workflow

1. Import bibliographic files
2. Standardize and harmonize metadata
3. Detect exact and potential duplicates
4. Manually verify uncertain duplicate matches
5. Generate the deduplicated dataset
6. Classify records when required using auxiliary review/meta-analysis tools
7. Screen titles/abstracts with Include / Exclude / Maybe decisions and standardized exclusion reasons
8. Preview and export the PRISMA 2020 study-selection flow diagram
9. Export cleaned datasets, PRISMA-oriented outputs, and audit reports

## Current version

Current source version: **0.30.42** (October 2026)

BioReviewPy is under active development. Versions used for software demonstrations and for quantitative validation must be distinguished.

## Installation

BioReviewPy v0.30.42 can be run directly from the Python source file on Windows. The primary GUI entry point is `BioReviewPy.pyw`; `BioReviewPy.py` remains a compatibility launcher.

```bash
pip install -r requirements.txt
python BioReviewPy.pyw
```

The GUI requires a Python installation with Tkinter support. Cloud functionality requires an internet connection and an authorized project account; source availability does not guarantee backend access. Some import formats use optional local components or libraries. In particular, PDF extraction requires `pypdf` or PyMuPDF, and legacy `.xls` files may require `xlrd` or a local LibreOffice installation.

## Citation and validation status

For reproducible scholarly use, cite the exact software version used in your study. The current source release in this repository is **BioReviewPy v0.30.42**. Citation metadata are provided in [`CITATION.cff`](CITATION.cff); the corresponding Zenodo record lists v0.30.42 (DOI: 10.5281/zenodo.23462602). Archive contents should be checked against the GitHub tag before claiming an exact match.

### Scope of the duplicate-detection benchmark

The original v0.23.1 benchmark used 1,835 records from five bibliographic databases. Two reviewers independently classified the records, and their consensus served as the reference. The reported confusion matrix (975 true positives, 46 false positives, 4 false negatives and 810 true negatives) describes the final deduplication workflow, including manual confirmation of five flagged records. The benchmark does not measure screening, classification, collaboration or bibliometric functionality.

For a version-to-version comparison, retain the software commit, input exports, matching settings, record-level decisions and any manual adjudications. A repeat run on the same dataset tests reproducibility on that dataset. Independent evaluation requires separate data.


### Archive a release

Check Zenodo for an existing record for the exact version before creating another deposit. Verify the version shown on the record and compare the archived files with the corresponding GitHub tag or commit. Use the version-specific DOI in the manuscript and citation metadata.

If the version is not archived, connect the repository to Zenodo before publishing a new GitHub release from the intended commit. For an already published GitHub release without a Zenodo record, use the manual software deposit workflow when appropriate. See the [Zenodo software archiving guide](https://help.zenodo.org/docs/github/).

## License

BioReviewPy is distributed under the **MIT License**. See [`LICENSE`](LICENSE) for details.

Copyright © 2026 Rodrigo Martins dos Santos.

## Disclaimer

BioReviewPy is intended to support systematic review and evidence-synthesis workflows. Automated classifications and duplicate-detection results should be verified by researchers whenever appropriate. Users remain responsible for methodological decisions, study eligibility assessment, and final data interpretation.

## Developer and maintainer

**Rodrigo Martins dos Santos**  
E-mail: rodrigoms13@hotmail.com  
Repository: https://github.com/rodrigomartins1391-blip/BioReviewPy

## Version history

Major changes are documented in [`CHANGELOG.md`](CHANGELOG.md).