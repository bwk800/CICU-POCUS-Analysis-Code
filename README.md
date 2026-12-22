# Analysis code: The State of Point-of-Care Ultrasound in Pediatric Cardiac Critical Care

This repository holds the code for every statistic, table and data figure in the manuscript and its supplement, except the Figure S1 map.

## Files

| File | Purpose |
|---|---|
| `pocus_analysis.py` | Loads the survey export, applies exclusions and recodes, and runs all analyses. Writes the results workbook and a log of the numbers cited in the text. |
| `make_figures.py` | Draws Figure 1 (POCUS use) and Figure 2 (feasibility and relevance) as EPS files for submission, plus PDF copies. Uses the same data loading as `pocus_analysis.py`. |
| `center_merge_example.json` | Format of the local file that merges spelling variants of the same institution (see Data handling). |
| `example_output/` | The output from running both scripts on the final data file, for reference. Contains summary results only; no respondent- or institution-level data. |
| `LICENSE` | MIT License. |

## How to run

```
pip install pandas numpy scipy matplotlib openpyxl
python pocus_analysis.py  <survey_data.xlsx>  output
python make_figures.py    <survey_data.xlsx>  output
```

`<survey_data.xlsx>` is the final survey export (not included; see Data availability). The scripts read the sheet named "Data" and locate items by spreadsheet column letter.

To reproduce the 66-center count, place `center_merge.json` (the institution-spelling map, available from the study team with the data) next to the scripts. Without it, the scripts still run but merge no spellings, giving 68 centers and slightly different center-level results.

The code was tested with Python 3.13, pandas 3.0, NumPy 2.5, SciPy 1.18, matplotlib 3.11 and openpyxl 3.1.

## Data handling

- **Exclusions:** records 1, 11 and 14 are excluded (119 records → n = 116).
- **Recodes:**
  - Record 6's country is recoded to USA.
  - Two pairs of spellings of the same institution are merged, giving 66 centers. The mapping is read from a local file, `center_merge.json`, which is not posted so that participating institutions are not named.
  - 7 respondents named no center.
- **Skipped questions:** for a multi-select question, a respondent who left the whole question blank is excluded from that question's denominator.
  - Exception: Q18 (who credentials). Blank means none selected.
- **Free-text numbers** (beds, machines): the leading number is used. A range gives its midpoint, and "One" is read as 1.

## Methods

- **Respondent-level percentages** use the denominator of respondents who answered the question.
  - Exception: "any endorsement" in Q24 (Figure 2 and the text) is out of all 116 respondents.
- **Center-level percentages:**
  1. Answers within each center are summarized as the median of the 0/1 responses. A center split evenly counts as 0.5.
  2. Centers are then averaged.
  3. "I don't know" and blank answers are excluded.
  4. A sensitivity check counts split centers as 1 (upper bound) or 0 (lower bound). These are the ranges reported in Table 2.
- **Program components (Table 3)** have four mutually exclusive categories: present and adequately developed; present, needs improvement; absent, needed; absent, not needed. Each center is assigned its respondents' most common category; a tie is divided equally among the tied categories (for example, a 1–1 split counts 0.5 in each). Center-level percentages are the mean across centers, so each row sums to 100%. For two-category items such as barriers, this is identical to the median rule above.
- **Within-center agreement:** for centers with at least two usable answers to an item, the share of centers where all respondents agreed, and the share of same-center respondent pairs agreeing compared with pairs from different centers.
- **Subgroup comparisons** (APP vs. physician; >10 vs. ≤10 years in practice; Supplemental Table S3):
  - Fisher's exact test, two-sided.
  - P-values are adjusted with Benjamini–Hochberg across all 81 items within each comparison.
  - The strict "feasible and relevant" sensitivity analysis is its own family of 13 items.
- **Use vs. endorsement** (Supplemental Table S2): exact McNemar test (binomial on discordant pairs), with Benjamini–Hochberg adjustment across the 8 applications.
- **Experience comparison, adjusted for clustering:**
  - Logistic regression with cluster-robust (CR1) standard errors, clustered by center.
  - Respondents with no named center form their own clusters (73 clusters).
- **Within-center check of the role difference:** limited to the 11 centers with both APP and physician respondents (19 APPs, 23 physicians).
- **Beds per machine:** the median across centers of (center median beds ÷ center median machines).

## Where each result appears

Sheet names keep the original table numbers; the table below gives the numbering used in the submitted manuscript.

| Manuscript item | Output |
|---|---|
| Table 1, Supplemental Table S1 | `Table1_S1` sheet |
| Supplemental Table S4 (competency/credentialing) | `Table2_competency` sheet |
| Table 2 (barriers, center level) | `Table3_barriers` sheet |
| Table 3 (program components, center level) | `Table4_components` sheet |
| Supplemental Table S5 (within-center agreement) | `Within_center_agreement` sheet (S5 omits the 4-category rows and the anesthesia and general surgery chest tube rows) |
| Supplemental Table S2 | `S2_use_vs_endorsement` sheet |
| Supplemental Table S3 | `S3_subgroups` sheet; footnote values for the within-center APP vs. physician check are in `analysis_log.txt` |
| Experience ORs (clustered), Supplemental Table S3 footnote | `Experience_clustered` sheet |
| Q24 feasibility/relevance | `Feasibility_relevance` sheet; Figure 2 |
| POCUS use | Figure 1 |
| Numbers cited in Results text (countries, states, centers, beds, within-center check, image review agreement, chest tubes, etc.) | `analysis_log.txt` |

## External input not in the survey file

The share of PC4-participating centers represented uses the study team's PC4 center roster, which was matched to respondent institutions by hand. It cannot be reproduced from the survey export alone.

## Data availability

The survey data are not publicly available because they include respondent and institution identifiers. De-identified data are available from the corresponding author on reasonable request.

## Citation

If you use this code, please cite: Kozyak BW, et al: The State of Point-of-Care Ultrasound in Pediatric Cardiac Critical Care. *Pediatr Crit Care Med* [year; volume:pages, to be added on publication].

## License

Released under the MIT License (see `LICENSE`).
