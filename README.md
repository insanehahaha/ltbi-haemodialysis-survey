# LTBI knowledge and practice in haemodialysis units: analysis code

This repository contains the analysis code for the study:

> Latent tuberculosis infection screening in haemodialysis units: a physician survey.

The study is a cross-sectional online survey of physicians (nephrologists, internists and general practitioners) working in haemodialysis units in Türkiye. The code reproduces every number, table and figure reported in the article and its supplementary material.

## Data availability

The survey data are **not** included in this repository because they are participant-level data. The anonymised dataset is available from the corresponding author on reasonable request.

## Requirements

- Python 3.11
- Package versions are pinned in `çıktılar/kodlar/requirements.txt`:

```
pip install -r çıktılar/kodlar/requirements.txt
```

- R 4.3 (base R only, no additional packages) for the independent replication

Firth penalized logistic regression is fitted with the `firthmodels` package (version 0.8.2).

## How to run

1. Place the raw survey export (Google Forms CSV) at the following path relative to the repository root:

```
Hemodiyaliz Ünitelerinde TB_LTBI Yönetimi_ Farkındalık–Bilgi–Uygulama Anketi.csv/Hemodiyaliz Ünitelerinde TB/LTBI Yönetimi_ Farkındalık–Bilgi–Uygulama Anketi.csv
```

2. Run the scripts in this order from the repository root:

```
python çıktılar/kodlar/01_veri_hazirlama.py
python çıktılar/kodlar/02_tanimlayici.py
python çıktılar/kodlar/03_modeller.py
python çıktılar/kodlar/07_duyarlilik.py
python çıktılar/kodlar/04_tablolar.py
python çıktılar/kodlar/05_sekiller.py
Rscript çıktılar/kodlar/bagimsiz_tekrar.R
python çıktılar/kodlar/06_kontrol.py
```

On Linux the R script needs a UTF-8 locale (`LC_ALL=C.UTF-8 Rscript çıktılar/kodlar/bagimsiz_tekrar.R`).

## Scripts

| Script | Content |
|---|---|
| `01_veri_hazirlama.py` | Reads the raw data, applies the answer key and the scoring rules, creates the coded dataset |
| `02_tanimlayici.py` | Descriptive statistics, internal consistency (KR-20, Cronbach's alpha), group comparisons, comparison of barrier items with Benjamini–Hochberg correction |
| `03_modeller.py` | Linear regression models with HC3 standard errors for the knowledge score; Firth penalized logistic regression for having requested LTBI screening; the same models with the alternative scoring rule |
| `07_duyarlilik.py` | Sensitivity analyses of the regression models (handling of "don't know" responses, barrier score removed, unit-level characteristics added one at a time) |
| `04_tablolar.py` | Tables 1–4 and Tables S1–S3 (Word) |
| `05_sekiller.py` | Figure 1 (vector EPS and PDF, 174 mm wide, with a PNG preview) |
| `bagimsiz_tekrar.R` | Independent replication from the raw data in base R: scoring, scores, comparisons, linear models (HC3 computed by hand) and Firth models (penalized likelihood written by hand) |
| `06_kontrol.py` | Compares the Python results and the cells of the Word tables with the independent replication and writes a verification ledger |

Outputs are written to `çıktılar/veri`, `çıktılar/tablolar` and `çıktılar/şekiller`.

Code comments and variable names are in Turkish.

## Scoring rule

Knowledge items were designed as single-answer questions but were presented as check boxes in the online form. In the primary analysis an item is scored as correct only when the correct option alone is marked. The alternative rule, which also accepts the correct option marked together with one other option, is reported as a sensitivity analysis (Table S1).

## Citation

If you use this code, please cite the article (citation details will be added after publication).

## License

MIT License (see `LICENSE`).
