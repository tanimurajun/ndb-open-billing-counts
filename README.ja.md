# ndb-open-billing-counts

[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)](pyproject.toml)
[![License: BSD-3-Clause](https://img.shields.io/badge/license-BSD--3--Clause-green)](LICENSE)
[![DOI](https://zenodo.org/badge/github/1504877190.svg)](https://doi.org/10.5281/zenodo.25820406)

[English](README.md)

NDBオープンデータから指定した診療行為の都道府県別算定回数を抽出し、long format（縦持ち）の tidy data（整然データ）に整理する Python パッケージです。

## 公開関数

| 関数 | 機能 |
| --- | --- |
| `read_counts` | Excel から指定した診療行為の算定回数を抽出し、各行を辞書とするリストを返す |
| `write_csv` | 抽出結果を CSV に保存する |
| `to_dataframe` | 抽出結果を pandas の DataFrame に変換する |
| `combine_counts` | 同一年度・同一都道府県の公表値を合算し、秘匿・欠損セルの数を集計する |

## 入力

1年度分の「都道府県別算定回数」の Excel ファイルを使用します。

例えば、2023年度の在宅医療のデータは、厚生労働省の[第10回NDBオープンデータ](https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000177221_00016.html)の **医科診療行為（算定回数） → C在宅医療 → 都道府県別算定回数** からダウンロードできます。

## 出力

原表の各行を都道府県ごとに分け、1行に1都道府県の算定回数を記録します。

次の表は、厚生労働省の[第10回NDBオープンデータ](https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/0000177221_00016.html)を整形し、一部の行と列を抜粋したものです。

| fiscal_year | procedure_code | prefecture | count | status | national_total |
| --- | --- | --- | ---: | --- | ---: |
| 2023 | 114000110 | 北海道 | 79599 | numeric | 3127007 |
| 2023 | 114021410 | 北海道 | 502 | numeric | 26198 |
| 2023 | 114021410 | 青森県 | 198 | numeric | 26198 |
| 2023 | 114021410 | 山形県 | | suppressed | 26198 |

## インストール

Python 3.10 以降の環境で、リポジトリのルートから実行します。

```sh
python -m pip install .
```

## 使用例

`read_counts` にファイルのパスと診療行為コードを指定します。以下の例では、上記のファイルを `home_care.xlsx` として保存しています。

**1つの診療行為の算定回数を CSV に保存する場合**

```python
from ndb_open_billing_counts import read_counts, write_csv

rows = read_counts("home_care.xlsx", codes="114021410")
write_csv(rows, "counts.csv")
```

**2つの診療行為の算定回数を Pickle 形式で保存する場合**

pandas を含めてインストールするには `python -m pip install '.[pandas]'` を実行します。

```python
from ndb_open_billing_counts import read_counts, to_dataframe

rows = read_counts("home_care.xlsx", codes=["114000110", "114021410"])
df = to_dataframe(rows)
df.to_pickle("two_procedures.pkl")
```

Pickle ファイルは信頼できる場所から入手したものだけを読み込んでください。

### `read_counts` のオプション引数

| 指定例 | 用途 |
| --- | --- |
| `sheets=["入院"]` | 入院と外来のシートが分かれている場合に、入院のみを抽出する |
| `fiscal_year=2023` | 表の見出しから診療年度を読み取れない場合に、年度を指定する |

## 出力項目

| 項目 | 内容 |
| --- | --- |
| fiscal_year, procedure_code | 診療年度、診療行為コード |
| procedure_name | 当該年度の表に記載された診療行為名 |
| classification_code | 分類コード（例：C110-2） |
| classification_inherited | 同じグループの直前の分類コードで空欄を補った場合は `True` |
| prefecture_code, prefecture | 都道府県コード（2桁）、都道府県名 |
| count, status | 算定回数と公表状況（`numeric` は正の数値、`zero` は公表値の0、`suppressed` は秘匿、`missing` は欠損） |
| national_total, national_status | 全国計とその公表状況（正の数値・ゼロ・秘匿・欠損）。同じ原表の行に由来する全都道府県で共通 |
| source, sheet, source_row | 元のファイル名、シート名、Excel の行番号 |

## 算定回数の合算

同じ年度・都道府県で、集計対象が重複しない場合に限り合算します。

`combine_counts(records)` は、公表値の小計、秘匿セル数、欠損セル数を返します。すべての算定回数が公表されている場合に限り、合計も返します。

## 動作確認の範囲と集計値の確認

2014～2024年度の在宅医療（C）と手術（K）の都道府県別算定回数表で、一部の診療行為コードについて動作を確認しました。他の表や年度では書式が異なる場合があります。

`read_counts` は都道府県の並び順を確認し、全国計が公表されている場合は都道府県別の公表値の合計と照合します。`-` や `*` などの秘匿記号がある場合、CSV の算定回数欄は空欄になります。秘匿された値が0の場合もあります。

## 関連研究

本パッケージは、[日本の脳深部刺激療法に関するプレプリント](https://doi.org/10.64898/2026.09.14.26362780)で使用した前処理コードをもとに作成しました。研究で使用した解析コードと加工済みデータは [Harvard Dataverse](https://doi.org/10.7910/DVN/FJNBCK) で公開しています。

## 引用・謝辞

このパッケージを研究に使う場合は、引用または謝辞への記載をご検討ください（任意です）。引用に必要な情報は [CITATION.cff](CITATION.cff) にあります。

Tanimura, J. (2026). *ndb-open-billing-counts* (v0.1.0) [Software]. Zenodo. [https://doi.org/10.5281/zenodo.25820407](https://doi.org/10.5281/zenodo.25820407)

## AI の利用

元のコードは、モデルの自動選択を有効にした Cursor（Anysphere）を用いて開発し、その後、OpenAI Codex（バージョン 26.1215.41732、使用モデル ChatGPT-6.3-Astra）を用いてパッケージ化のためにリファクタリングしました。

## ライセンス

コードには [BSD 3-Clause License](LICENSE) が適用されます。NDBオープンデータの利用には[厚生労働省の利用規約](https://www.mhlw.go.jp/chosakuken/index.html)が適用されます。
