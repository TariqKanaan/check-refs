# check_refs v2

A zero-dependency Python script for auditing academic reference lists against **Crossref** (and **doi.org** / CSL-JSON for non-Crossref DOIs such as arXiv or Zenodo), exporting a UTF-8 CSV report with Arabic status labels.

## Features

* **Supported inputs:** `.docx`, `.tex` (follows `\input`, `\include`, `\subfile`, `\bibliography`, and `\addbibresource`), `.bib`, and `.txt`.
* **Read-only on source files:** Never modifies your manuscripts or bibliographies; writes `refs_report.csv` next to the first input file (or appends a timestamp if the existing report is locked, e.g., open in Excel).
* **DOI verification & suggestions:** Looks up DOIs via Crossref with a `doi.org` CSL-JSON fallback; for entries without a DOI, queries Crossref and only suggests a match when the title and first author appear in the reference text.
* **Metadata & integrity checks:** Flags retracted/withdrawn titles and update notices, notes preprints (`posted-content` or `10.48550/`), detects duplicates, checks uncited `.tex` keys / missing citations, and compares fields (`.bib`) or text (`.docx`/`.txt`/`.bibitem`) including Arabic digits and diacritics.
* **Interruption-safe output:** Saves whatever references were already checked if interrupted (`Ctrl+C`).

## Requirements

* Python 3.8+
* Internet access
* No third-party packages

## Usage

```bash
python check_refs_v2.py thesis.docx [more files ...] [your@email]
```

* Passing an email address enables the Crossref `mailto` polite pool parameter.
* Running with no file arguments prints usage and prompts for a file path.
* `.doc` and PDF files are not supported (save `.doc` as `.docx`, or paste references into `.txt`, one per line).

## Report Output (`refs_report.csv`)

Saved with `utf-8-sig` encoding so Excel opens Arabic text cleanly, sorted by severity:

| Severity (CSV) | English Label | Meaning |
| :--- | :--- | :--- |
| `حرج` | `CRITICAL` | Unresolved/invalid DOI, retraction/withdrawal notice, or missing cited `.tex` entry |
| `اختلاف` | `MISMATCH` | Metadata differs from registered record (title, authors, year, journal, volume/issue/pages) |
| `لم يُفحص` | `NOT CHECKED` | No DOI and no confident Crossref match, or network/lookup error |
| `ناقص` | `MISSING` | Missing DOI (with a suggested DOI) or missing expected bibliographic fields |
| `تنبيه` | `NOTE` | Preprint, non-retraction update notice, duplicate, or uncited bibliography entry |
| `لا اختلاف` | `no mismatch` | No issues detected |

## Limitations & Notes

* Rate-limited to stay within Crossref's public pool (`DELAY = 0.25s`, `QUERY_DELAY = 1.1s`), so large bibliographies take time.
* Automated text/field matching can produce false positives or miss subtle errors (especially unusual abbreviations, non-English entries, or complex LaTeX macros)—treat `refs_report.csv` as a triage aid and verify flagged items manually.
