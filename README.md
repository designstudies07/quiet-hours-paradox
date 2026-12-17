# The Paradox of Quiet Hours: Sensory Inclusion or Temporal Exclusion?

Supplementary material, codebook, coded data, and analysis scripts for the paper of the same title (IHIET 2027). The paper is a comparative document analysis of official retailer documents on quiet hours in 30 supermarket and grocery chain–market cases in 15 countries (277 documents, December 2026).

## Contents

| Folder | File | What it contains |
|---|---|---|
| `supplementary/` | `Supplementary_Material_S1.pdf` / `.docx` | Supplementary Material S1: eligibility criteria and search terms, full case details (Table S2), excluded and pending candidates, detailed coding rules, the coding form, the document list (Table S8), and Figures S1–S3. |
| `codebook/` | `QuietHours_Codebook_v1.5.pdf` / `.docx` | Codebook with 20 headings (Blocks A–C), 56 coding rows, six temporal categories, and the 20 decision rules added after the pilot (Section 9). |
| `data/` | `coded_data.csv` | Reconciled codes: one row per case and coding row (30 × 56 = 1,680 rows), in English. |
| `data/` | `cases.csv` | The 30 chain–market cases, with a flag for cases documented only in English (sensitivity analysis). |
| `data/` | `document_list.csv` | The 277 official documents: identifier, case, source type, language, official URL, date of the text copy, and archive copy (Wayback Machine) where one was made. |
| `analysis/` | `coded_form_final_v1.5.xlsx` | The reconciled coding form used as input to the scripts (one sheet per case; working notes in Turkish). |
| `analysis/` | `schedule_windows.xlsx` | Current schedule of each case, one row per weekly window. |
| `analysis/scripts/` | `*.py` | Scripts that produce the results tables, the agreement statistics, and Figures 2, 3 and S3. |
| `analysis/results/` | `results_tables.xlsx`, `agreement_before_reconciliation.xlsx` | Output of the scripts. |
| `figures/` | `fig*.png` / `.pdf` | Figures 1–3 of the paper and Figures S1–S3. |

## Coded data (`data/coded_data.csv`)

| Column | Meaning |
|---|---|
| `case_id` | Case identifier (UKI = United Kingdom and Ireland, ANA = North America and Australia, EUT = continental Europe). |
| `heading` | Codebook heading (A1–A5, B1–B10, C1–C5, R). |
| `code` | Coding row (e.g., `B2.muzik` = music). Row identifiers follow the coding form; `indicator` gives the English label. |
| `response` | A and C rows: Documented / Explicitly absent / Not found / Unclear (A3: All stores / Selected stores (specified) / Selected stores (not specified) / Not found / Unclear). B rows: temporal category T1–T6, or Not found / Explicitly not offered / Unclear. |
| `documents` | Document identifiers the code is based on (see `document_list.csv`). |
| `quote_original_language` | Short supporting excerpt in the original language, where recorded. |

Temporal categories (B rows): T1 complementary (also available outside the window); T2 explicitly time-restricted; T3 window-associated (described only in relation to the quiet hour); T4 outside the window only; T5 timing not stated; T6 conflicting. "Not found" means the documents are silent; it is not read as absence of the support in stores.

Routine references (R) are counted but not included in the agreement statistics.

## Reproducing the results

Python 3.12 with `openpyxl` and `matplotlib`:

```
python analysis/scripts/analyze_v14.py analysis/coded_form_final_v1.5.xlsx analysis/schedule_windows.xlsx results_tables.xlsx
python analysis/scripts/make_results_figs.py analysis/schedule_windows.xlsx results_tables.xlsx figures_out
```

The scripts read the coding form, whose response labels are in Turkish. Their English equivalents: Bilgi bulundu = Documented; Açıkça yok = Explicitly absent; Bilgi bulunamadı = Not found; Belirsiz = Unclear; Açıkça sunulmuyor = Explicitly not offered; Tüm şubeler = All stores; Belirli şubeler (belirtilmiş / belirtilmemiş) = Selected stores (specified / not specified); T1 Tamamlayıcı … T6 Çelişkili = T1 … T6 as above.

## What is not included

Full-text copies, screenshots, and PDF files of the retailers' web pages and reports are kept in the study archive but are not redistributed here, because they are the retailers' copyrighted material. Each document can be checked through its official URL and, where made, its Wayback Machine copy in `data/document_list.csv`.

## License

Data, codebook, supplementary material, and figures: Creative Commons Attribution 4.0 International (CC BY 4.0). Code in `analysis/scripts/`: MIT License (see `LICENSE`).

## Citation

Please cite the paper (IHIET 2027 proceedings; full reference to be added on publication).
