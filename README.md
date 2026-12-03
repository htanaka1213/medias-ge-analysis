# Generic drug volume share after selected medical care for long-listed drugs in Japan

Code and processed data for the article:

> Tanaka H, Umiji N, Tamaki H, Hayashi H, Iguchi K, Nakamura M. Changes in Generic Drug Volume Share and Interprefectural Variation Following the Introduction of Selected Medical Care for Long-Listed Drugs in Japan. *BPB Reports* (submitted).

日本語の説明は[後半](#日本語の概要)にあります。

## Overview

The scripts extract monthly generic drug (GE) volume shares from the statistical tables published by the Ministry of Health, Labour and Welfare (MHLW) of Japan and reproduce the analyses, Table 1, Tables S1–S10, Figs. 1–6, and Fig. S1 of the article.

- **Period:** April 2022–May 2026 (50 months); selected medical care was introduced in October 2024.
- **Units:** national; 21 age groups; 47 prefectures; 72 therapeutic categories (20 two-digit categories and 52 three-digit subcategories).
- **Outcome:** GE volume share (official quantity-based indicator, new indicator), %.
- **Analyses:** September-to-October 2024 changes; segmented interrupted time-series (ITS) regression of the national GE share and the between-prefecture standard deviation (OLS with 11 calendar-month indicators and Newey–West HAC standard errors, maximum lag 3; sensitivity analyses without month indicators and with lag 6); exploratory ITS by age group, prefecture, and two-digit category with Benjamini–Hochberg adjustment; relative reduction in the non-GE share (100 − GE share).

## Contents

```text
.
├── README.md
├── scripts/
│   ├── 01_build_dataset.py   MHLW Excel tables -> four monthly CSV files
│   └── 02_analysis.py        CSV files -> analyses, tables, figures
└── data/
    └── processed/            monthly datasets created by 01_build_dataset.py
        ├── national_monthly.csv
        ├── age_monthly.csv
        ├── prefecture_monthly.csv
        └── therapeutic_monthly.csv
```

The MHLW source files are not included (see [Source files](#source-files)). The scripts create `results/` and `data/processed/qa/` when they are run.

## Usage

```bash
git clone https://github.com/htanaka1213/medias-ge-analysis.git
cd medias-ge-analysis
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install pandas==2.2.2 numpy==1.26.4 statsmodels==0.14.2 "scipy<1.16" matplotlib==3.9.2 "openpyxl>=3.1"

# Reproduce the analyses from the processed data
python scripts/02_analysis.py
```

The versions above are those used for the article and require Python 3.12. With a newer Python, install current versions instead (`pip install pandas numpy scipy statsmodels matplotlib openpyxl`).

To rebuild the processed data from the MHLW tables, download the 43 source files into `data/raw/` and run:

```bash
python scripts/01_build_dataset.py
python scripts/02_analysis.py
```

- Each script runs in under a minute.
- Other folders can be given with `--input-dir` and `--output-dir` (`01_build_dataset.py`) or `--data-dir` and `--output-dir` (`02_analysis.py`).
- In Jupyter, run `%run scripts/01_build_dataset.py` and `%run scripts/02_analysis.py`.
- Both scripts stop with an error if a quality check fails.

## Data source and processing

**Source.** MHLW, 「最近の調剤医療費（電算処理分）の動向」 (*Trends in Dispensing Medical Expenditures (Electronic Claims)*), monthly reports: <https://www.mhlw.go.jp/bunya/iryouhoken/database/zenpan/cyouzai_doukou_itiran.html>. We used the second half of the statistical tables (後半の表, `YYYYMM-2.xlsx`) of 43 issues, from the fiscal year 2022 April–July issue (`202207-2.xlsx`) to the fiscal year 2026 April–May issue (`202605-2.xlsx`).

**Tables.** All tables report the quantity-based GE share (new indicator):

| Data | Table | Sheet |
|---|---|---|
| National | V-1 (Ⅴ-1), row 8 | 1 |
| Age group | VI-3 (Ⅵ-3) | 3 |
| Therapeutic category | VII-3 (Ⅶ-3) | 5 |
| Prefecture | VIII-2 (Ⅷ-2) | 11 |

**Rules.**

- Each dispensing month is taken once, from the first issue in which it appears; later revisions are not used.
- Within each issue, the totals of the age-group, prefecture, and therapeutic-category tables must agree with the national value (tolerance 0.005 percentage points).
- Symbols are interpreted according to the legend of the MHLW tables:

| Entry in source cell | Meaning | Treatment | Cells |
|---|---|---|---|
| Number from 0 to 100 | Percentage | Used as is | 6,876 |
| `-` (hyphen) | Zero | 0% | 11 |
| `・` (middle dot) | Cannot be calculated (e.g., the denominator is zero) | Missing | 163 |
| Blank, error value, or value outside 0–100 | — | Missing | 0 |

All 174 symbols are in the therapeutic-category table. The 163 missing cells are in categories 51, 52, and 59 (crude drugs and Kampo preparations; all 50 months) and subcategory 442 (stimulation therapy agents; 13 months). The 11 zeros are also in subcategory 442.

- Missing values are not imputed. An analysis includes a category only when all months required for that analysis are available.
- Every extracted value is checked by re-reading its source cell (7,050 cells; no mismatches).

### Source files

On each issue page, the file is linked as 「後半の表、データをxlsx形式でダウンロードできます。」. The first issue of each fiscal year covers several months (4～7月号 in fiscal year 2022, 4～5月号 afterwards). `01_build_dataset.py` records the SHA-256 checksum of every input file in `data/processed/qa/source_registry.csv`; compare it with the table below to confirm that you have the files used for the article.

<details>
<summary>43 source files: download links, issues, data months used, and SHA-256 checksums</summary>

| File | Issue (号) | Data months used | SHA-256 |
|---|---|---|---|
| [`202207-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2022/07/xls/202207-2.xlsx) | [令和4年度4～7月号](https://www.mhlw.go.jp/topics/medias/c-med/2022/07/) | 2022-04 to 2022-07 | `21f005b5d931fc95c7bba1ce90cdc44a5bdc5deabcb40b434b9535e84c1352f0` |
| [`202208-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2022/08/xls/202208-2.xlsx) | [令和4年度8月号](https://www.mhlw.go.jp/topics/medias/c-med/2022/08/) | 2022-08 | `9613fb11e2f2cf38c71a7c33d213bd64d74f62e695381ce5244c3e35045f910f` |
| [`202209-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2022/09/xls/202209-2.xlsx) | [令和4年度9月号](https://www.mhlw.go.jp/topics/medias/c-med/2022/09/) | 2022-09 | `653fca5b6ebeb0006e023931b3d7ac3b18a01e24a34abb5e4d548cdcb2d411ef` |
| [`202210-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2022/10/xls/202210-2.xlsx) | [令和4年度10月号](https://www.mhlw.go.jp/topics/medias/c-med/2022/10/) | 2022-10 | `225c122cac8c4fff396140d31ca10b7d03bd895ca9d592810cb9c884164b9f62` |
| [`202211-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2022/11/xls/202211-2.xlsx) | [令和4年度11月号](https://www.mhlw.go.jp/topics/medias/c-med/2022/11/) | 2022-11 | `55834a0b2509cf040f60c86bbf3dcd0cfb9d4b047f94fa86958a74836f4f14af` |
| [`202212-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2022/12/xls/202212-2.xlsx) | [令和4年度12月号](https://www.mhlw.go.jp/topics/medias/c-med/2022/12/) | 2022-12 | `b0dc9432e783ac092b2d6a5ce53c6cff6b083cba9b8191f4922e927e2f9e9c37` |
| [`202301-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/01/xls/202301-2.xlsx) | [令和4年度1月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/01/) | 2023-01 | `aa9c5c1d9fe2969618580567b4ca60bb64c218611791cb06c4d61a3e40da82ab` |
| [`202302-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/02/xls/202302-2.xlsx) | [令和4年度2月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/02/) | 2023-02 | `79517a93174ac6b534cd7c4e6bbf1dbf3ee804f164c1a93aab4d381f646f8476` |
| [`202303-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/03/xls/202303-2.xlsx) | [令和4年度3月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/03/) | 2023-03 | `c248dba72752629ab0ff9268efe4caa55edc7916531e54cf9fd56860e8770e1a` |
| [`202305-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/05/xls/202305-2.xlsx) | [令和5年度4～5月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/05/) | 2023-04 to 2023-05 | `938429d8ddc51aad7fb95e9110ebbaeb83b074f44f9fe778fcece18a3c08a136` |
| [`202306-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/06/xls/202306-2.xlsx) | [令和5年度6月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/06/) | 2023-06 | `a617b791bee336d38dbb0f757be4a046961345281ed687debba06b453f9d5bed` |
| [`202307-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/07/xls/202307-2.xlsx) | [令和5年度7月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/07/) | 2023-07 | `9742b309bf187f09e031fc3bea8fb5f96070f5f71abf3a7abe0afefe39f3f4e8` |
| [`202308-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/08/xls/202308-2.xlsx) | [令和5年度8月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/08/) | 2023-08 | `1b4df19922d82f3c7c76486ff471c5b0bdab81b45294ab49532a8a1ceda40674` |
| [`202309-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/09/xls/202309-2.xlsx) | [令和5年度9月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/09/) | 2023-09 | `7c3af4e77d6ba7dfc7e5f57c0d7d6fdcb6ead539804bba11b987c2f311c84a46` |
| [`202310-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/10/xls/202310-2.xlsx) | [令和5年度10月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/10/) | 2023-10 | `9acff8dac7681a85fcb1fcf4ab3f478d0f93f307a9ca033bbf01ac401f667e69` |
| [`202311-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/11/xls/202311-2.xlsx) | [令和5年度11月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/11/) | 2023-11 | `b9093d2601403acc2435167f25cb8fda1b1c65cefe1ed71730b6175f8f92717d` |
| [`202312-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2023/12/xls/202312-2.xlsx) | [令和5年度12月号](https://www.mhlw.go.jp/topics/medias/c-med/2023/12/) | 2023-12 | `4f4b14ef4f788a1ec38e0bfdeed89502824ded2e43a0d59f8c82f0919c407ff9` |
| [`202401-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/01/xls/202401-2.xlsx) | [令和5年度1月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/01/) | 2024-01 | `5b4e263399f01a77ce688d0d7ee69b9c770d017b6a38a698d616eab0133111ce` |
| [`202402-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/02/xls/202402-2.xlsx) | [令和5年度2月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/02/) | 2024-02 | `9f0cd0048f93402a9ffdc6287b014073c8fdbc649ab9c36ee53f85a7039fdccf` |
| [`202403-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/03/xls/202403-2.xlsx) | [令和5年度3月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/03/) | 2024-03 | `2a8560b06e091da5239e4040a103c1a4419955e09ae1617603d289a43de02d1f` |
| [`202405-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/05/xls/202405-2.xlsx) | [令和6年度4～5月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/05/) | 2024-04 to 2024-05 | `05d6e05c6ded5ebbc3baed17419a425cebce6d6fad929c49155dfcb5391a29d1` |
| [`202406-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/06/xls/202406-2.xlsx) | [令和6年度6月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/06/) | 2024-06 | `33544ff2a10b0a5f1fd4bc49dde6faceb3b235daa49b0bf3fb0def60f102bc89` |
| [`202407-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/07/xls/202407-2.xlsx) | [令和6年度7月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/07/) | 2024-07 | `69b73d452576b655b689f7ed37dd81943fa14b332079b7cdc989544e0c2efa36` |
| [`202408-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/08/xls/202408-2.xlsx) | [令和6年度8月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/08/) | 2024-08 | `78083f488bebfed426786d0c3923b282f8fa6d23d813ed16dfac63062949b9fc` |
| [`202409-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/09/xls/202409-2.xlsx) | [令和6年度9月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/09/) | 2024-09 | `0dfb3fd30977e576d51cb00d44b790bfa1bee15f8925d8ba2165481a3d754009` |
| [`202410-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/10/xls/202410-2.xlsx) | [令和6年度10月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/10/) | 2024-10 | `a0551328b96ec5245195dfb57d09e76ffe63bae1842de725fa0131cc551da05c` |
| [`202411-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/11/xls/202411-2.xlsx) | [令和6年度11月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/11/) | 2024-11 | `9cdad190f9f0a1495c4693fe2da964614031587bd19d8e1e6bd94c2703612178` |
| [`202412-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2024/12/xls/202412-2.xlsx) | [令和6年度12月号](https://www.mhlw.go.jp/topics/medias/c-med/2024/12/) | 2024-12 | `2d4651d97fcdbd57cf000021c5dd7ebd851f704d1691c3d155eae04cb7ac2cb5` |
| [`202501-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/01/xls/202501-2.xlsx) | [令和6年度1月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/01/) | 2025-01 | `781044871fc739eb704502c7cb2bdabdec2925517b9fc16eddc7707b88ad214a` |
| [`202502-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/02/xls/202502-2.xlsx) | [令和6年度2月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/02/) | 2025-02 | `072f2c9f4f69f3efc10acdf9c1340316f43fe1a3c5657d26b3d31d81213fa463` |
| [`202503-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/03/xls/202503-2.xlsx) | [令和6年度3月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/03/) | 2025-03 | `fe897392e131bb344bc628ab9ad28ec4b6b4815fefd2ce499273cea85d9d1492` |
| [`202505-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/05/xls/202505-2.xlsx) | [令和7年度4～5月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/05/) | 2025-04 to 2025-05 | `5dced6186321b49a07cd01ae08ac0b9f3bce2dc51049b60b298a3bc84780ad03` |
| [`202506-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/06/xls/202506-2.xlsx) | [令和7年度6月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/06/) | 2025-06 | `9452c8a7763eea3287966e9e0236c691635ed3a637f9e90060b989378023b10d` |
| [`202507-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/07/xls/202507-2.xlsx) | [令和7年度7月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/07/) | 2025-07 | `44ae6b35c5622dbb1007d34a76bd741127d76463aec57f5ff6d416e43580b713` |
| [`202508-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/08/xls/202508-2.xlsx) | [令和7年度8月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/08/) | 2025-08 | `85208debed1110fdf0ad5a1bd21496f1ee30e289bfa751b8ca13f8bef307efc8` |
| [`202509-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/09/xls/202509-2.xlsx) | [令和7年度9月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/09/) | 2025-09 | `bb746d058d626735233f05e10f1d4b05e757eb8dc2660f81ec1f73a872bf482b` |
| [`202510-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/10/xls/202510-2.xlsx) | [令和7年度10月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/10/) | 2025-10 | `1ea3b37b507a125fab9b01049411a854d2b62c874453cae2803bdba3f71e73a7` |
| [`202511-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/11/xls/202511-2.xlsx) | [令和7年度11月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/11/) | 2025-11 | `226dfb7b14381a843a7e022c6844e66cc4e75fc8867f5dc77d3dcc91fe25ceb2` |
| [`202512-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2025/12/xls/202512-2.xlsx) | [令和7年度12月号](https://www.mhlw.go.jp/topics/medias/c-med/2025/12/) | 2025-12 | `b8895e649383c4c72fd5c242d8f5988de1c18ac2df7f75f7936e248ba175d981` |
| [`202601-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2026/01/xls/202601-2.xlsx) | [令和7年度1月号](https://www.mhlw.go.jp/topics/medias/c-med/2026/01/) | 2026-01 | `0782d0fa290ec00f07dfe2c702c47b5d128662870c259936a0ec2fbe68835429` |
| [`202602-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2026/02/xls/202602-2.xlsx) | [令和7年度2月号](https://www.mhlw.go.jp/topics/medias/c-med/2026/02/) | 2026-02 | `6aeb3f53ffe708a8614553840de08decf0d620bf83bcc5bc97981a0cbe682606` |
| [`202603-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2026/03/xls/202603-2.xlsx) | [令和7年度3月号](https://www.mhlw.go.jp/topics/medias/c-med/2026/03/) | 2026-03 | `824f957c23b037308d51a2893ed9f4b8156c0562c8ddc4a2c4a9e71234cc4747` |
| [`202605-2.xlsx`](https://www.mhlw.go.jp/topics/medias/c-med/2026/05/xls/202605-2.xlsx) | [令和8年度4～5月号](https://www.mhlw.go.jp/topics/medias/c-med/2026/05/) | 2026-04 to 2026-05 | `15187b83141d2a3e4aac0f070c042fb41b20c341a331b0759e885cd9e3d16d22` |

</details>

## Processed data

The four CSV files in `data/processed/` have one row per dispensing month and category (UTF-8 with a byte order mark, so they open directly in Excel).

| File | Source table | Categories | Rows |
|---|---|---|---|
| `national_monthly.csv` | V-1 | national | 50 |
| `age_monthly.csv` | VI-3 | 21 age groups | 1,050 |
| `prefecture_monthly.csv` | VIII-2 | 47 prefectures | 2,350 |
| `therapeutic_monthly.csv` | VII-3 | 72 therapeutic categories | 3,600 |

| Column | Description |
|---|---|
| `month` | Dispensing month (YYYY-MM) |
| `age_group`, `age_lower`, `age_upper_exclusive` | Age group as labelled in the source (e.g., `0-4歳`), its lower bound, and its exclusive upper bound (blank for ≥100 years) |
| `prefecture` | Prefecture name as in the source, without 都, 府, or 県 |
| `therapeutic_code`, `therapeutic_name`, `therapeutic_level` | Category code, Japanese name, and level (2 = two-digit category; 3 = three-digit subcategory) |
| `ge_share_percent` | GE volume share (%), new indicator. Blank = missing |
| `metric`, `unit` | Always `GE数量割合_新指標` (quantity-based GE share, new indicator) and `percent` |
| `raw_value` | Content of the source cell (a number, `-`, or `・`) |
| `source_file`, `source_sheet`, `source_table`, `source_cell` | Location of the value in the source Excel file |
| `report_month` | Month of the issue the value was taken from (YYYY-MM) |

Category names are in Japanese, as in the source tables; the English labels used in the article are defined in `scripts/02_analysis.py`.

## Outputs

`02_analysis.py` writes the following files to `results/`:

| Item | Files |
|---|---|
| Table 1 | `Table1_ITS_formatted.xlsx` (also `.csv`); unrounded values in `Table1_ITS_source_values.csv` |
| Tables S1–S10 | `supplementary_tables/Table_S1.xlsx` … `Table_S10.xlsx`; `supp_*.csv` (formatted) and `supp_*_values.csv` (unrounded) |
| Figures | `figures/<variant>/`, PNG (600 dpi) and SVG, in four variants: `color_annotated`, `color_clean`, `mono_annotated`, `mono_clean` |
| Data plotted in the figures | `figdata_*.csv` |
| Intermediate tables | `table_*.csv` |
| Quality control | `QA_*.csv`, `analysis_manifest.json` |

| Figure | File name begins with |
|---|---|
| Fig. 1 | `fig_national_trend` |
| Fig. 2 | `fig_pref_baseline_vs_change` |
| Fig. 3 | `fig_pref_sep_oct_dotplot` |
| Fig. 4 | `fig_pref_sd_trend` |
| Fig. 5 | `fig_age_change` |
| Fig. 6 | `fig_therapeutic2_change` |
| Fig. S1 | `figS_pref_heatmap` |

| Table | Content |
|---|---|
| S1 | Missing values in therapeutic categories |
| S2 | National monthly GE share and month-to-month change |
| S3 | Residual diagnostics of the ITS models |
| S4 | September–October 2024 change by prefecture |
| S5 | Monthly between-prefecture SD, range, and IQR |
| S6 | September–October 2024 change by age group |
| S7 | September–October 2024 change by two-digit therapeutic category |
| S8 | September–October 2024 change by three-digit therapeutic subcategory |
| S9 | Exploratory ITS by age group and prefecture |
| S10 | Exploratory ITS by two-digit therapeutic category |

The scripts produce the numerical content of the tables and figures. The published versions were formatted for the journal, so titles, labels, and footnotes may be worded differently. The zero values counted in Table S1 are the cells with `raw_value` `-` in `therapeutic_monthly.csv`.

## Quality control

`01_build_dataset.py` stops if a month is missing, a month or category key is duplicated, a table total disagrees with the national value, or a re-read source cell differs from the extracted value. It writes its records to `data/processed/qa/`, including the re-reading of all 7,050 source cells (`QA_12_source_cell_verification.csv`) and the checksums of the input files (`source_registry.csv`).

`02_analysis.py` checks the structure of the input files (months, categories, indicator, source tables) and compares the main counts with those reported in the article (`results/QA_07_manuscript_consistency_checks.csv`). It also saves the ITS design matrices (`QA_04_ITS_design_*.csv`), residual diagnostics (`QA_05_ITS_residual_diagnostics.csv`), and the categories excluded from the subgroup ITS (`QA_06_subgroup_ITS_exclusions.csv`).

## Software

The analyses in the article used Python 3.12.3, pandas 2.2.2, NumPy 1.26.4, statsmodels 0.14.2, and matplotlib 3.9.2. SciPy must be earlier than 1.16 with these versions, because statsmodels 0.14.2 does not run with SciPy 1.16 or later.

With Python 3.13.18, pandas 3.0.5, NumPy 2.5.3, SciPy 1.18.1, statsmodels 0.15.0, and matplotlib 3.11.2, all values in the tables were identical (unrounded values agreed within 10<sup>−12</sup>), and the figures differed only slightly in how text was rendered.

SVG files contain the creation date and random element IDs, so they differ between runs even when the figures are identical.

## Use of generative AI

Claude (Anthropic) was used to write and revise the Python code, and ChatGPT (OpenAI) was used to check the reanalysis independently. The authors specified the analyses, reviewed and executed all code, and verified the extracted values against the source tables.

## Citation

Please cite the article above.

## License

**Data.** The datasets in `data/processed/` were created by the authors from MHLW statistics; they are not official MHLW statistics. MHLW website content is available under the Public Data License (Version 1.0) (公共データ利用規約（第1.0版）). When you use these data, cite the source and state that it was processed, for example:

- 出典：「最近の調剤医療費（電算処理分）の動向」（厚生労働省）（https://www.mhlw.go.jp/bunya/iryouhoken/database/zenpan/cyouzai_doukou_itiran.html）を加工して作成
- Source: Ministry of Health, Labour and Welfare, *Trends in Dispensing Medical Expenditures (Electronic Claims)* (https://www.mhlw.go.jp/bunya/iryouhoken/database/zenpan/cyouzai_doukou_itiran.html), processed by the authors.

**Code.** The scripts are released under the MIT License:

```text
MIT License

Copyright (c) 2026 Hideyuki Tanaka

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

---

## 日本語の概要

論文「Changes in Generic Drug Volume Share and Interprefectural Variation Following the Introduction of Selected Medical Care for Long-Listed Drugs in Japan」（BPB Reports、投稿中）の解析コードと、解析に用いた月次データです。

### 内容

- `scripts/01_build_dataset.py`：厚生労働省「最近の調剤医療費（電算処理分）の動向」の統計表（後半、`YYYYMM-2.xlsx`、43ファイル）から、後発医薬品の数量シェア（新指標）の月次データを作成します（全国、年齢階級別21区分、都道府県別47区分、薬効分類別72区分。2022年4月～2026年5月の50か月）。
- `scripts/02_analysis.py`：作成した4つのCSVから、2024年9月→10月の変化、分割時系列解析（ITS）、表1、補足表S1～S10、図1～6、補足図S1を作成します。
- `data/processed/`：作成済みの月次データ（4つのCSV）。
- 元のExcelは含めていません。上の[Source files](#source-files)の表のリンクからダウンロードし、`data/raw/` に置いてください。表のSHA-256で、論文に用いたファイルと同一か確認できます。

### 使い方

```bash
pip install pandas==2.2.2 numpy==1.26.4 statsmodels==0.14.2 "scipy<1.16" matplotlib==3.9.2 "openpyxl>=3.1"
python scripts/02_analysis.py          # 作成済みのデータから解析（結果は results/ に保存）
python scripts/01_build_dataset.py     # 元のExcelからデータを作り直す場合（data/raw/ に43ファイルを置いてから）
```

上のバージョン指定は論文で用いたもので、Python 3.12が必要です。Jupyterでは `%run scripts/01_build_dataset.py`、`%run scripts/02_analysis.py` で実行できます。

### 元統計表の記号の扱い

統計表の凡例に従い、「-」（0）は0%、「・」（算出できない）は欠測としました。空欄、エラー値、0～100%の範囲外の値も欠測としましたが、該当はありませんでした。「-」は11セル、「・」は163セルで、いずれも薬効分類別の表にあり（生薬・漢方関連の分類51・52・59の全50か月と、分類442の13か月が欠測。分類442の別の11か月が0%）、全国・年齢階級別・都道府県別の表にはありません。欠測値の補完は行っていません。抽出した7,050セルはすべて元のセルを読み直して照合し、不一致はありませんでした。

### 出典とライセンス

- コードはMITライセンスです（上記の「License」）。
- `data/processed/` のデータは、厚生労働省の統計を著者らが加工して作成したもので、厚生労働省の公式統計ではありません。利用する場合は、例えば「出典：「最近の調剤医療費（電算処理分）の動向」（厚生労働省）（https://www.mhlw.go.jp/bunya/iryouhoken/database/zenpan/cyouzai_doukou_itiran.html）を加工して作成」のように出典と加工の旨を記載してください。

### 生成AIの利用

Pythonコードの作成・修正にClaude（Anthropic）を、再解析の独立した確認にChatGPT（OpenAI）を用いました。解析内容は著者が指定し、すべてのコードを著者が確認・実行し、抽出値を元の統計表と照合しました。
