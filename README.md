# ndb-open-billing-counts

[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)](pyproject.toml)
[![License: BSD-3-Clause](https://img.shields.io/badge/license-BSD--3--Clause-green)](LICENSE)
[![DOI](https://zenodo.org/badge/github/1504877190.svg)](https://doi.org/10.5281/zenodo.25820406)

[日本語](README.ja.md)

This package converts prefectural billing counts from Japan’s NDB Open Data into a tidy table in long format.

## Functions

| Function | Purpose |
| --- | --- |
| `read_counts` | Extract counts for selected procedures from Excel as a list of dictionaries. |
| `write_csv` | Save the records as CSV. |
| `to_dataframe` | Convert the records to a pandas DataFrame. |
| `combine_counts` | Sum published counts and tally suppressed and missing cells for one prefecture and fiscal year. |

## Input

The input is an Excel workbook of prefectural billing counts for one fiscal year.

For example, the FY2023 home medical care workbook is available in the
[10th NDB Open Data release](https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000177221_00016.html)
under **医科診療行為（算定回数） → C在宅医療 → 都道府県別算定回数**.

## Output

Each selected Excel row yields one record per prefecture.
The table below shows selected rows and columns.

| fiscal_year | procedure_code | prefecture | count | status | national_total |
| --- | --- | --- | ---: | --- | ---: |
| 2023 | 114000110 | 北海道 | 79599 | numeric | 3127007 |
| 2023 | 114021410 | 北海道 | 502 | numeric | 26198 |
| 2023 | 114021410 | 青森県 | 198 | numeric | 26198 |
| 2023 | 114021410 | 山形県 | | suppressed | 26198 |

Adapted from the [10th NDB Open Data release](https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000177221_00016.html),
Ministry of Health, Labour and Welfare, Japan.

## Installation

Run from the repository root with Python 3.10 or later.

```sh
python -m pip install .
```

## Usage

Pass the workbook path and one or more medical procedure codes (診療行為コード)
to `read_counts`. Both examples use the workbook above saved as `home_care.xlsx`.

**Save counts for one procedure as CSV**

```python
from ndb_open_billing_counts import read_counts, write_csv

rows = read_counts("home_care.xlsx", codes="114021410")
write_csv(rows, "counts.csv")
```

**Save counts for two procedures as a pandas pickle file**

Install the pandas extra with `python -m pip install '.[pandas]'`.

```python
from ndb_open_billing_counts import read_counts, to_dataframe

rows = read_counts("home_care.xlsx", codes=["114000110", "114021410"])
df = to_dataframe(rows)
df.to_pickle("two_procedures.pkl")
```

Only load pickle files from trusted sources.

### Optional arguments for `read_counts`

| Argument | When to use it |
| --- | --- |
| `sheets=["入院"]` | Read only the inpatient sheet of a workbook with separate inpatient and outpatient sheets. |
| `fiscal_year=2023` | Supply the fiscal year if it cannot be read from the workbook heading. |

## Output fields

| Fields | Meaning |
| --- | --- |
| fiscal_year, procedure_code | Fiscal year of care and medical procedure code |
| procedure_name | Procedure label as published in that year |
| classification_code | Fee schedule category, such as C110-2 |
| classification_inherited | True if a blank category was filled using the last code in the same group |
| prefecture_code, prefecture | Two-digit code and Japanese name |
| count, status | Published count and its status (numeric, zero, suppressed or missing) |
| national_total, national_status | National total and its status (numeric, zero, suppressed or missing), shared across prefectures for each source row |
| source, sheet, source_row | Workbook filename, worksheet and Excel row number |

## Combining counts

Only combine disjoint records for the same prefecture and fiscal year.

`combine_counts(records)` returns the published subtotal and the numbers
of suppressed and missing cells. It returns an exact total only when all
counts are observed.

## Scope and checks

We tested selected codes in the prefectural tables for home medical care
(C, 在宅医療) and surgery (K, 手術) for FY2014–2024. Other tables and releases
may have different layouts.

`read_counts` checks prefecture order and compares published counts with
the national total when available. A suppression marker such as `-` or `*`
leaves the count blank in CSV. The underlying count may be zero.

## Related study

This package adapts the data preparation code used in our
[preprint on deep brain stimulation in Japan](https://doi.org/10.64898/2026.09.14.26362780).
The original analysis code and processed data are available on
[Harvard Dataverse](https://doi.org/10.7910/DVN/FJNBCK).

## Citation

If you use this package in your research, please consider citing the version you used or acknowledging the software. See [CITATION.cff](CITATION.cff) for citation details.

Tanimura, J. (2026). *ndb-open-billing-counts* (v0.1.0) [Software]. Zenodo. [https://doi.org/10.5281/zenodo.25820407](https://doi.org/10.5281/zenodo.25820407)

## AI assistance

The original code was developed using Cursor (Anysphere) with automatic model selection enabled and subsequently refactored for packaging using OpenAI Codex (version 26.1215.41732) with the ChatGPT-6.3-Astra model.

## License

The code is distributed under the [BSD 3-Clause License](LICENSE).
The underlying NDB Open Data are subject to the
[terms of the Ministry of Health, Labour and Welfare](https://www.mhlw.go.jp/chosakuken/index.html).
