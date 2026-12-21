# Cross-app compatibility & WPS export

BigDogOffice natively reads and writes standard `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.md` and `.html` files while aligning layout, formulas and slide structures with Microsoft Office and WPS Office.

## Format interoperability highlights

- **Word (DOCX / DOC / ODT)**: unified defaults for theme, fonts and compatibility settings; improved mixed CJK/Latin spacing, line spacing, grid inheritance and table column widths while preserving untouched paragraphs and package parts.
- **Excel (XLSX / XLS / XLSB / CSV / TSV)**: improved cross-sheet references, range and lookup formulas in legacy XLS/XLSB and preserved hidden sheets; workbook checks flag cached-vs-recalculated mismatches; CSV/TSV preserve date strings, long IDs and leading `=` literals by default.
- **PowerPoint (PPTX / POTX / PPT / ODP)**: custom template import, independent notes masters, native transitions, animations and embedded media with export verification.
- **Local PDF conversion & OCR**: convert PDFs locally to editable Word, Excel or PowerPoint with borderless table structure detection; scanned pages without a text layer can use system OCR (Windows / macOS). Always verify OCR amounts, dates, IDs and checkboxes against the scan.

## Exporting a WPS copy on Windows (`.wps` / `.et` / `.dps`)

When a recipient requires native WPS formats on Windows with WPS Office installed:

1. Save the current document first.
2. Right-click its top tab and choose **Export WPS copy**.
3. Pick a standard OOXML format or `.wps` / `.et` / `.dps` and a new file name. The original file is never overwritten and the copy is revealed in File Explorer.

| Source | Cross-platform copy | Native Windows WPS copy |
| --- | --- | --- |
| Word (.docx) | `.docx` | `.wps` |
| Excel (.xlsx) | `.xlsx` | `.et` |
| PowerPoint (.pptx) | `.pptx` | `.dps` |
| PDF (.pdf) | `.docx` / `.xlsx` / `.pptx` | `.wps` / `.et` / `.dps` |
| Markdown / HTML | `.docx` | `.wps` |

## Verification and limits

- **Local readback check**: exports run strictly offline through the local WPS component and reopen the saved copy to verify paragraph/table counts, sheet ranges or slide/notes/animation counts.
- **Audio & video presentations**: keep `.pptx` when a deck contains audio or video, as legacy `.dps` may flatten media to a static cover; the exporter warns and stops before losing playback.
- **CLI parity**: run `bigdogoffice convert report.docx --to wps --out report-copy.wps --json` (also supports `--to et` and `--to dps`).

## Related topics

- Batch conversions and automation: [Command line and agents](help://cli).
- Editor guides: [Docs](help://docs), [Sheets](help://sheets), [Slides](help://slides) and [PDF](help://pdf).
