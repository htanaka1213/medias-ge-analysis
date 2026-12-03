# -*- coding: utf-8 -*-
# SPDX-License-Identifier: MIT (license text: README.md)
"""
02_analysis.py

01_build_dataset.py で作成した4つの月次CSV（data/processed）を読み込み、
論文の解析、表、図を作成する（元のExcelは読まない）。

    - 2024年9月→10月の変化（全国・年齢階級別・都道府県別・薬効分類別）
    - 全国のGE数量割合と都道府県間の標準偏差の分割時系列解析（ITS）：
      OLSによる分節回帰、暦月ダミー変数、Newey–West法のHAC標準誤差
    - 年齢階級別・都道府県別・薬効大分類別の探索的ITS（Benjamini–Hochberg法で調整）
    - 非GE割合（100−GE数量割合）の相対的な減少率
    - 表1、補足表S1～S10、図1～6、補足図S1、品質管理（QA）の記録

使い方（リポジトリのルートで実行）：
    python scripts/02_analysis.py
    python scripts/02_analysis.py --data-dir data/processed --output-dir results

Reproduces the analyses, Table 1, Tables S1-S10, Figs. 1-6, and Fig. S1 from
the processed monthly datasets. See README.md for details.
"""

import argparse
from pathlib import Path
import math
from datetime import datetime, timezone
import hashlib
import json
import platform
import re
import sys
import numpy as np
import pandas as pd
import matplotlib
import matplotlib.pyplot as plt
from matplotlib import dates as mdates
from matplotlib.ticker import FuncFormatter, MultipleLocator
import statsmodels.api as sm
from statsmodels.stats.diagnostic import acorr_ljungbox
from statsmodels.stats.multitest import multipletests

# ============== 設定（必要に応じて変更） ==============
# リポジトリのルート（このファイルは scripts/ にある）。Jupyterのセルに貼り付けた場合は作業フォルダ。
REPO_ROOT = Path(__file__).resolve().parents[1] if "__file__" in globals() else Path.cwd()
# 入力：01_build_dataset.py が作成した4つの月次CSV
DATA_DIR = REPO_ROOT / "data" / "processed"
# 出力：表・図・品質管理（QA）の記録
RESULT_DIR = REPO_ROOT / "results"
START = "2022-04"            # 観察期間の最初の月
END = "2026-05"              # 観察期間の最後の月
POLICY = "2024-10"           # 介入月（長期収載品の選定療養の導入月）
HAC_LAGS = 3                 # 主解析のNewey–West法の最大ラグ
STRICT = True                # True：監査で重大な不一致があれば停止
MAKE_FIGURES = True          # False にすると図を作らない

# ---- 図の設定 ----
FIG_FORMATS = ("png", "svg")  # 出力形式。投稿規定に合わせて "tiff" や "pdf" を追加できる
FIG_DPI = 600                 # PNG・TIFFの解像度（dpi）
FIG_WIDTH_IN = 7.1            # 図の幅（インチ）。7.1インチ≒18 cm（2段組の全幅）
FONT_TICK = 14                # 目盛りの文字の大きさ（pt）
FONT_LABEL = 16               # 軸ラベルの文字の大きさ（pt）
FONT_TITLE = 15               # 表題の文字の大きさ（pt、文字ありの図のみ）
FONT_ANNOT = 14               # 注釈の文字の大きさ（pt、文字ありの図のみ）
FONT_HEATMAP_Y = 12           # ヒートマップ・ドットプロットの都道府県名（47行あるため少し小さくする）
THERAPEUTIC_LABEL_WITH_CODE = True   # 図6の目盛りに薬効分類番号を付ける（例：13 感覚器官用薬）。False で分類名のみ

# Manuscript figure numbering and in-figure titles (captions remain separate).
FIG_NUMBER = {
    "national_trend": "Fig. 1", "pref_scatter": "Fig. 2",
    "pref_sep_oct": "Fig. 3", "pref_sd_trend": "Fig. 4",
    "age_change": "Fig. 5", "therapeutic_change": "Fig. 6",
    "pref_heatmap": "Fig. S1",
}
FIG_TITLE = {
    "national_trend": "National generic drug use proportion\n(April 2022–May 2026)",
    "pref_scatter": "Baseline proportion and change\nacross 47 prefectures",
    "pref_sep_oct": "Generic drug use proportion by prefecture\n(September vs. October 2024)",
    "pref_sd_trend": "Between-prefecture standard deviation\nof generic drug use proportion",
    "age_change": "Change in generic drug use proportion\nby age group",
    "therapeutic_change": "Change in generic drug use proportion\nby therapeutic category",
    "pref_heatmap": "Monthly generic drug use proportion\nby prefecture (April 2022–May 2026)",
}

# 散布図（図2）で名前を表示する都道府県（データ上の名前で指定）
SCATTER_LABEL_PREFS = ["東京", "奈良", "高知", "沖縄"]

# 表1の番号と題名
TABLE1_NUMBER = "Table 1"
TABLE1_TITLE = "Estimates from interrupted time-series analyses"

# ---- 補足表の設定 ----
# 3桁分類（薬効中分類）の補足表を作るか（作らない場合は False。方法2.2の該当箇所も削除する）
SUPP_INCLUDE_3DIGIT = True
# ================================================================

# 出力先のサブフォルダ
# Four distinct folders: same figure layout within each annotated/plain pair.
FIG_VARIANTS = ("color_annotated", "color_clean", "mono_annotated", "mono_clean")
FIG_DIRS = {v: RESULT_DIR / "figures" / v for v in FIG_VARIANTS}
CURRENT_MONO = False   # Selected by make_four() before calling a figure function.

# 入力する4つの月次CSV
INPUT_NAMES = {"national": "national_monthly.csv",
               "age": "age_monthly.csv",
               "prefecture": "prefecture_monthly.csv",
               "therapeutic": "therapeutic_monthly.csv"}
# 月ごとの区分数（全国1、年齢階級21、都道府県47、薬効分類72）
EXPECTED_GROUPS = {"national": 1, "age": 21, "prefecture": 47, "therapeutic": 72}
# 月×区分の一意キー
KEY_COLUMNS = {"national": ["month"], "age": ["month", "age_group"],
               "prefecture": ["month", "prefecture"],
               "therapeutic": ["month", "therapeutic_code"]}
# 抽出元の統計表
EXPECTED_TABLES = {"national": "Ⅴ-1", "age": "Ⅵ-3",
                   "prefecture": "Ⅷ-2", "therapeutic": "Ⅶ-3"}
# 介入月の日付と、本文で数値を示す3時点（導入前月・導入月・最終月）
POLICY_DATE = pd.Timestamp(POLICY + "-01")
HIGHLIGHT_MONTHS = ["2024-09", "2024-10", "2026-05"]
# 図の色
BLUE = "#146e8a"
ORANGE = "#c86d45"
GREEN = "#238c78"
COLOR_PALETTE = (BLUE, ORANGE, GREEN)
MONO_PALETTE = ("#171717", "#555555", "#171717")
# 図のファイル名（内容で命名。図番号を入れ替えてもファイル名は変わらない）
FIG_FILE_STEM = {
    "national_trend": "fig_national_trend",
    "pref_sd_trend": "fig_pref_sd_trend",
    "pref_scatter": "fig_pref_baseline_vs_change",
    "age_change": "fig_age_change",
    "therapeutic_change": "fig_therapeutic2_change",
    "pref_heatmap": "figS_pref_heatmap",
    "pref_sep_oct": "fig_pref_sep_oct_dotplot",
}
# 図の高さ（インチ）と、図の中の描画領域の位置（図全体を0～1とした割合）
# 文字あり・文字なしで同じ値を使うので、2種類の図は大きさも配置も同じになる
FIG_LAYOUT = {
    "national_trend":     dict(height=4.9, left=0.115, right=0.975, bottom=0.165, top=0.85),
    "pref_sd_trend":      dict(height=4.6, left=0.115, right=0.975, bottom=0.175, top=0.88),
    "pref_scatter":       dict(height=5.4, left=0.115, right=0.975, bottom=0.135, top=0.85),
    "age_change":         dict(height=5.2, left=0.115, right=0.985, bottom=0.215, top=0.89),
    # 図6（薬効分類）：目盛りに薬効分類番号と分類名を表示するため、左の余白を広くとる
    "therapeutic_change": dict(height=8.0, left=0.555, right=0.975, bottom=0.13, top=0.875),
    "pref_heatmap":       dict(height=11.5, left=0.19, right=0.855, bottom=0.075, top=0.885,
                               cbar=[0.875, 0.075, 0.028, 0.81]),
    "pref_sep_oct":       dict(height=9.6, left=0.205, right=0.975, bottom=0.085, top=0.89),
}
# 表1：行（表に表示する名前, ITSのモデル名）
TABLE1_ROWS = [
    ("National: primary analysis", "national_primary_monthFE_HAC3"),
    ("National: without month indicators", "national_no_monthFE_HAC3"),
    ("National: HAC lag 6", "national_monthFE_HAC6"),
    ("Between-prefecture SD: primary analysis", "prefecture_SD_monthFE_HAC3"),
    ("Between-prefecture SD: without month indicators", "prefecture_SD_no_monthFE_HAC3"),
]
TABLE1_COLUMNS = [
    ("time", "Pre-intervention slope (β₁)"),
    ("post", "Immediate level change (β₂)"),
    ("time_after", "Change in slope (β₃)"),
    ("post_slope", "Post-intervention slope (β₁ + β₃)"),
]

# 表1：小数点以下の桁数（結果の本文の桁数に合わせる。全国と都道府県間の標準偏差で変える）
TABLE1_DECIMALS = {
    "ge_share_percent": {"time": 3, "post": 3, "time_after": 4, "post_slope": 4},
    "sd": {"time": 4, "post": 3, "time_after": 4, "post_slope": 4},
}
# 表1の注（原稿の表の注と同じ文）
TABLE1_NOTE = (
    "Estimates are expressed in percentage points (slopes, percentage points per month); "
    "values in parentheses indicate 95% confidence intervals (CIs). "
    "The primary ordinary least-squares segmented regression included 11 calendar-month "
    "indicators (January reference). Heteroskedasticity- and autocorrelation-consistent "
    "(Newey–West) standard errors were calculated with a maximum lag of 3. "
    "The 50-month series comprised 30 pre-intervention and 20 post-intervention months. "
    "Because the analysis lacked a control series, these estimates do not establish causality."
)

# 補足表の出力先
SUPP_DIR = RESULT_DIR / "supplementary_tables"
# 補足表：結果の本文で引用する順（この順に補足表S1、S2、…と番号を付ける）
SUPP_ORDER = ["missing", "national_monthly", "its_diagnostics", "prefecture_change",
              "pref_dispersion", "age_change", "therapeutic2_change", "therapeutic3_change",
              "subgroup_its_age_pref", "subgroup_its_therapeutic2"]
# 補足表の表題
SUPP_TITLE = {
    "missing": "Missing values in therapeutic categories",
    "national_monthly": "National monthly generic drug use proportion and month-to-month change (April 2022–May 2026)",
    "its_diagnostics": "Residual diagnostics for interrupted time-series models",
    "prefecture_change": "Generic drug use proportion and relative reduction in the non-generic proportion by prefecture",
    "pref_dispersion": "Monthly between-prefecture SD, range, and IQR of the generic drug use proportion",
    "age_change": "Generic drug use proportion and relative reduction in the non-generic proportion by age group",
    "therapeutic2_change": "Generic drug use proportion and relative reduction in the non-generic proportion by two-digit therapeutic category",
    "therapeutic3_change": "Generic drug use proportion by three-digit therapeutic subcategory",
    "subgroup_its_age_pref": "Exploratory interrupted time-series estimates by age group and prefecture",
    "subgroup_its_therapeutic2": "Exploratory interrupted time-series estimates by two-digit therapeutic category",
}

# 補足表を引用する結果の節（索引に記録する）
SUPP_CITED_IN = {
    "missing": "3.1", "national_monthly": "3.1", "its_diagnostics": "3.2, 3.3",
    "prefecture_change": "3.3", "pref_dispersion": "3.3", "age_change": "3.4",
    "therapeutic2_change": "3.5", "therapeutic3_change": "3.5",
    "subgroup_its_age_pref": "3.6", "subgroup_its_therapeutic2": "3.6",
}
# 都道府県の並び順（全国地方公共団体コード順。データ上の名前＝「都・府・県」なし）
PREF_ORDER = ["北海道", "青森", "岩手", "宮城", "秋田", "山形", "福島", "茨城", "栃木", "群馬",
              "埼玉", "千葉", "東京", "神奈川", "新潟", "富山", "石川", "福井", "山梨", "長野",
              "岐阜", "静岡", "愛知", "三重", "滋賀", "京都", "大阪", "兵庫", "奈良", "和歌山",
              "鳥取", "島根", "岡山", "広島", "山口", "徳島", "香川", "愛媛", "高知", "福岡",
              "佐賀", "長崎", "熊本", "大分", "宮崎", "鹿児島", "沖縄"]
# English labels adapted from KEGG BRITE: Therapeutic Category of Drugs in Japan.
# The four labels 11, 12, 13, and 33 are consistent with manuscript Fig. 6.
# Retain the official Japanese category codes. These are labels, not an ATC conversion.
THERAPEUTIC_EN = {
    # Two-digit classes (including categories excluded due to missing data)
    "11": "Agents affecting the central nervous system", "12": "Agents affecting the peripheral nervous system",
    "13": "Agents affecting sensory organs", "21": "Cardiovascular agents",
    "22": "Respiratory agents", "23": "Digestive organ agents",
    "24": "Hormonal agents", "25": "Urogenital and anal organ agents",
    "26": "Dermatological agents", "27": "Dental and oral agents",
    "29": "Other organ-system agents", "31": "Vitamins", "32": "Nutrients and tonics",
    "33": "Agents affecting blood and body fluids", "34": "Dialysis agents",
    "39": "Other metabolic agents", "41": "Cellular function-activating agents",
    "42": "Antineoplastic agents", "43": "Radiopharmaceuticals",
    "44": "Antiallergic agents", "49": "Other agents affecting cellular function",
    "51": "Crude drugs", "52": "Kampo formulations", "59": "Other crude and Kampo preparations",
    "61": "Antibiotics", "62": "Chemotherapeutic agents",
    "63": "Biological preparations", "64": "Antiparasitic agents",
    "69": "Other antimicrobial and antiparasitic agents", "71": "Pharmaceutical excipients",
    "72": "Diagnostic agents", "73": "Public health agents", "74": "In vitro diagnostic agents",
    "79": "Other nontherapeutic preparations", "81": "Alkaloid narcotics",
    "82": "Nonalkaloid narcotics", "99": "Agents of unknown therapeutic category",
    # Three-digit categories in the MHLW / JSCC classification table
    "111": "General anesthetics", "112": "Sedatives, hypnotics, and anxiolytics",
    "113": "Antiepileptic agents", "114": "Antipyretic, analgesic, and anti-inflammatory agents",
    "115": "Stimulants", "116": "Antiparkinsonian agents", "117": "Psychotropic agents",
    "118": "Common cold preparations", "119": "Other central nervous system agents",
    "121": "Local anesthetics", "122": "Skeletal muscle relaxants", "123": "Autonomic nervous system agents",
    "124": "Antispasmodic agents", "125": "Perspiration agents and antiperspirants",
    "129": "Other peripheral nervous system agents",
    "131": "Ophthalmic agents", "132": "Otic and nasal agents", "133": "Antivertigo agents",
    "139": "Other sensory organ agents", "211": "Cardiac stimulants", "212": "Antiarrhythmic agents",
    "213": "Diuretics", "214": "Antihypertensive agents", "215": "Vascular protective agents",
    "216": "Vasoconstrictors", "217": "Vasodilators", "218": "Antihyperlipidemic agents",
    "219": "Other cardiovascular agents", "221": "Respiratory stimulants",
    "222": "Antitussives", "223": "Expectorants", "224": "Antitussives and expectorants",
    "225": "Bronchodilators", "226": "Gargles", "229": "Other respiratory agents",
    "231": "Antidiarrheals and intestinal regulators", "232": "Antiulcer agents",
    "233": "Stomachics and digestive agents", "234": "Antacids",
    "235": "Laxatives and enemas", "236": "Cholagogues",
    "237": "Compound gastrointestinal agents", "239": "Other digestive organ agents",
    "241": "Pituitary hormones", "242": "Salivary gland hormones",
    "243": "Thyroid and parathyroid hormones", "244": "Anabolic steroids",
    "245": "Adrenal corticosteroids", "246": "Androgen preparations",
    "247": "Estrogen and progestogen preparations", "248": "Mixed hormone preparations",
    "249": "Other hormonal agents, including antihormonal agents",
    "251": "Urinary tract agents", "252": "Reproductive organ agents",
    "253": "Uterotonics", "254": "Contraceptives", "255": "Antihemorrhoidal agents",
    "259": "Other urogenital and anal organ agents",
    "261": "Topical antiseptics and disinfectants", "262": "Wound-protective agents",
    "263": "Agents for pyogenic skin infections",
    "264": "Topical analgesic, antipruritic, astringent, and anti-inflammatory agents",
    "265": "Agents for parasitic skin diseases", "266": "Skin-softening agents",
    "267": "Hair preparations", "268": "Bath preparations", "269": "Other dermatological agents",
    "271": "Dental local anesthetics", "272": "Dental pulp devitalizing agents",
    "273": "Dental analgesic, sedative, and antiseptic agents",
    "274": "Dental pulp mummifying and root canal filling agents",
    "275": "Pulp-capping agents", "276": "Dental antibiotics", "279": "Other dental and oral agents",
    "290": "Other organ-system agents", "311": "Vitamin A and D preparations",
    "312": "Vitamin B1 preparations", "313": "Other vitamin B preparations",
    "314": "Vitamin C preparations", "315": "Vitamin E preparations",
    "316": "Vitamin K preparations", "317": "Multivitamin preparations",
    "319": "Other vitamin preparations", "321": "Calcium preparations",
    "322": "Mineral preparations", "323": "Carbohydrate preparations",
    "324": "Organic acid preparations", "325": "Protein and amino acid preparations",
    "326": "Organ preparations", "327": "Infant preparations",
    "329": "Other nutrient and tonic preparations", "331": "Plasma substitutes",
    "332": "Hemostatic agents", "333": "Anticoagulants",
    "339": "Other blood and body fluid agents", "341": "Hemodialysis agents",
    "342": "Peritoneal dialysis agents", "349": "Other dialysis agents",
    "391": "Agents for liver disease", "392": "Antidotes",
    "393": "Agents for substance dependence", "394": "Antigout agents",
    "395": "Enzyme preparations", "396": "Antidiabetic agents",
    "397": "Combination metabolic preparations", "399": "Other metabolic agents",
    "411": "Chlorophyll preparations", "412": "Dye preparations",
    "419": "Other cellular function-activating agents",
    "421": "Alkylating agents", "422": "Antimetabolites",
    "423": "Antineoplastic antibiotics", "424": "Plant-derived antineoplastic agents",
    "429": "Other antineoplastic agents", "430": "Radiopharmaceuticals",
    "441": "Antihistamines", "442": "Stimulation therapy agents",
    "443": "Nonspecific immunogens", "449": "Other antiallergic agents",
    "490": "Other agents affecting cellular function", "510": "Crude drugs",
    "520": "Kampo formulations", "590": "Other crude and Kampo preparations",
    "611": "Antibiotics primarily active against Gram-positive bacteria",
    "612": "Antibiotics primarily active against Gram-negative bacteria",
    "613": "Broad-spectrum antibiotics active against Gram-positive and Gram-negative bacteria",
    "614": "Antibiotics active against Gram-positive bacteria and mycoplasmas",
    "615": "Antibiotics active against Gram-positive and Gram-negative bacteria, rickettsiae, and chlamydiae",
    "616": "Antimycobacterial antibiotics", "617": "Antifungal antibiotics",
    "619": "Other antibiotic preparations", "621": "Sulfonamides",
    "622": "Antituberculosis agents", "623": "Agents for Hansen disease",
    "624": "Synthetic antibacterials", "625": "Antiviral agents",
    "629": "Other chemotherapeutic agents", "631": "Vaccines",
    "632": "Toxins and toxoids", "633": "Antitoxins and leptospira antisera",
    "634": "Blood products", "635": "Biological test preparations",
    "636": "Combination biological preparations", "639": "Other biological preparations",
    "641": "Antiprotozoals", "642": "Anthelmintics",
    "649": "Other antiparasitic agents", "690": "Other agents against pathogenic organisms",
    "711": "Excipients", "712": "Ointment bases", "713": "Solvents",
    "714": "Flavoring, odor-masking, and coloring agents", "715": "Emulsifiers",
    "719": "Other dispensing agents", "721": "X-ray contrast media",
    "722": "Functional diagnostic reagents", "729": "Other diagnostic agents",
    "731": "Preservatives", "732": "Public health disinfectants",
    "733": "Insect repellents", "734": "Insecticides", "735": "Rodenticides",
    "739": "Other public health agents", "741": "General laboratory reagents",
    "742": "Hematology reagents", "743": "Biochemical test reagents",
    "744": "Immunoserological test reagents", "745": "Bacteriological test reagents",
    "746": "Histopathology reagents", "747": "In vitro diagnostic radiopharmaceuticals",
    "749": "Other in vitro diagnostic agents", "791": "Adhesive plasters",
    "799": "Other nontherapeutic preparations", "811": "Opium alkaloid narcotics",
    "812": "Coca alkaloid preparations", "819": "Other alkaloid narcotics",
    "821": "Synthetic narcotics", "829": "Other nonalkaloid narcotics",
    "999": "Unknown therapeutic category",
}
PREF_EN = dict(zip(PREF_ORDER, [
    "Hokkaido", "Aomori", "Iwate", "Miyagi", "Akita", "Yamagata", "Fukushima", "Ibaraki",
    "Tochigi", "Gunma", "Saitama", "Chiba", "Tokyo", "Kanagawa", "Niigata", "Toyama",
    "Ishikawa", "Fukui", "Yamanashi", "Nagano", "Gifu", "Shizuoka", "Aichi", "Mie",
    "Shiga", "Kyoto", "Osaka", "Hyogo", "Nara", "Wakayama", "Tottori", "Shimane",
    "Okayama", "Hiroshima", "Yamaguchi", "Tokushima", "Kagawa", "Ehime", "Kochi",
    "Fukuoka", "Saga", "Nagasaki", "Kumamoto", "Oita", "Miyazaki", "Kagoshima", "Okinawa",
]))

def pref_english(name):
    base = pref_base(name)
    if base not in PREF_EN:
        raise ValueError(f"Unknown prefecture name: {name!r}")
    return PREF_EN[base]

def therapeutic_english(code, original_name=None):
    # Source numeric codes must be preserved. Refuse to silently output Japanese labels.
    c = str(code).strip().removesuffix(".0")
    if c not in THERAPEUTIC_EN:
        raise ValueError(f"Missing English therapeutic label for {c}: {original_name!r}")
    return THERAPEUTIC_EN[c]

def age_english(label):
    text = str(label).replace("～", "-").replace("–", "-")
    m = re.fullmatch(r"(\d+)-(\d+)歳", text)
    if m: return f"{m.group(1)}–{m.group(2)}"
    m = re.fullmatch(r"(\d+)歳以上", text)
    if m: return f"≥{m.group(1)}"
    m = re.fullmatch(r"(\d+)-(\d+)", text)
    if m: return f"{m.group(1)}–{m.group(2)}"
    return text

# ふりがな混入の疑い：分類名の末尾にカタカナが2文字以上続く（例：生薬ショウヤク）
FURIGANA_TAIL = re.compile(r"[ァ-ヶー]{2,}$")
# 文字ありの図に描いた注釈の一覧（PowerPointでの入力確認用にCSV出力する）
ANNOTATIONS = []


# =====================================================================
# 共通の関数
# =====================================================================

def report(title, df=None, n=6):
    """Jupyter出力へ各処理段階の集計表を表示する。省略した行はCSVにすべて保存する。"""
    print("\n" + "=" * 76)
    print(title)
    if df is not None:
        print(df.head(n).to_string(index=False))
        if len(df) > n:
            print(f"  ... 残り {len(df)-n} 行（CSVに全行を保存）")


def sha256_file(path):
    """同じ入力を使った解析か第三者が確認できるよう、ファイルのSHA-256を計算する。"""
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def save_csv(df, name):
    """監査や図の元データを、Excelで開けるCSV（UTF-8・BOM付き）で保存する。"""
    path = RESULT_DIR / name
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return path


def display_path(path):
    """リポジトリ内のパスは相対パスで表示・記録する（個人の環境のパスを記録に残さない）。"""
    path = Path(path).resolve()
    try:
        return path.relative_to(REPO_ROOT.resolve()).as_posix()
    except ValueError:
        return str(path)


# ---- 表示用の名前・数値の整形 ----

def pref_base(name):
    """都道府県名から「都・府・県」を除いた名前を返す（並び順の照合用）。"""
    s = str(name)
    if s == "北海道":
        return s
    if s.endswith("県"):
        return s[:-1]
    if s in ("東京都", "大阪府", "京都府"):
        return s[:-1]
    return s


def pref_display(name):
    """都道府県名を正式な表記にする（例：東京→東京都、沖縄→沖縄県）。"""
    b = pref_base(name)
    if b == "北海道":
        return b
    if b == "東京":
        return "東京都"
    if b in ("大阪", "京都"):
        return b + "府"
    return b + "県"


def pref_order_key(name):
    """都道府県を北海道から沖縄県の順に並べるための番号を返す。"""
    b = pref_base(name)
    return PREF_ORDER.index(b) if b in PREF_ORDER else 99


def age_display(label):
    return age_english(label)

def therapeutic_tick_label(code, name):
    label = therapeutic_english(code, name)
    # Long labels are broken only at a word boundary.
    import textwrap
    label = "\n".join(textwrap.wrap(label, width=58, break_long_words=False))
    return f"{code} {label}" if THERAPEUTIC_LABEL_WITH_CODE else label

def fmt_num(x, decimals):
    """数値を指定の桁数の文字にする。負の数は論文用のマイナス記号（−）を使う。"""
    s = f"{x:.{decimals}f}"
    if s.startswith("-"):
        # −0.000 のような表示を避け、それ以外は「−」（U+2212）に置き換える
        s = s[1:] if float(s[1:]) == 0 else "−" + s[1:]
    return s


def fmt_est_ci(est, lo, hi, decimals):
    """「推定値（下限～上限）」の形にする（例：3.80（3.64～3.96））。"""
    return f"{fmt_num(est, decimals)} ({fmt_num(lo, decimals)} to {fmt_num(hi, decimals)})"


# =====================================================================
# 入力データの検査
# =====================================================================

def enforce_contract(name, data, expected_months, qa_rows):
    """元CSVが論文で使う期間・分類・指標と一致することを確認する。"""
    key = KEY_COLUMNS[name]
    # 月×区分のキーが重複していないか
    if data.duplicated(key).any():
        raise ValueError(f"{name}: 月×分類キー重複\n{data.loc[data.duplicated(key, keep=False), key].head()}")
    # 50か月がちょうどそろっているか
    allmonths = sorted(data["month"].astype(str).unique())
    if allmonths != expected_months:
        raise ValueError(f"{name}: 月が不足/過剰。 expected={len(expected_months)}, actual={len(allmonths)}")
    # 月ごとの区分数がすべて同じで、期待どおりか
    if data.groupby("month").size().nunique() != 1:
        raise ValueError(f"{name}: 月により分類数が異なります")
    if data.groupby("month").size().iloc[0] != EXPECTED_GROUPS[name]:
        raise ValueError(f"{name}: カテゴリー数不一致")
    # 抽出元の統計表と指標が正しいか（旧指標・金額ベースの混在を防ぐ）
    if set(data["source_table"].astype(str)) != {EXPECTED_TABLES[name]}:
        raise ValueError(f"{name}: 抽出元統計表が異なります: {set(data['source_table'])}")
    if set(data["metric"].astype(str)) != {"GE数量割合_新指標"}:
        raise ValueError(f"{name}: 旧指標・金額ベースの混在を検知")
    # 出典を追跡するための列に欠落がないか
    for c in ["source_file", "source_sheet", "source_table", "source_cell", "report_month"]:
        if data[c].isna().any():
            raise ValueError(f"{name}: 出典追跡用列 {c} に欠落があります")
    # 割合が0～100%の範囲内か
    nonnull = data["ge_share_percent"].dropna()
    if ((nonnull < 0) | (nonnull > 100)).any():
        raise ValueError(f"{name}: GE割合が0～100を逸脱")
    qa_rows.append(dict(dataset=name, rows=len(data), months=len(allmonths),
        categories_per_month=EXPECTED_GROUPS[name], missing=int(data.ge_share_percent.isna().sum()),
        duplicate_keys=int(data.duplicated(key).sum()),
        first_month=allmonths[0], last_month=allmonths[-1], metric="数量ベース・新指標"))
    print(f"[OK] {name:12s} 行={len(data):4d}、月={len(allmonths):2d}、区分={EXPECTED_GROUPS[name]:2d}、欠測={data.ge_share_percent.isna().sum():3d}")


# ============================================================
# Source-table conventions and data normalization
# ============================================================

# 厚生労働省の統計表における表記規則：
# 「-」は0、「・」は算出不能を示す。
# 数値の0は有効値とし、欠測値とは区別する。

ZERO_SYMBOLS = frozenset(("-", "－"))
UNDEFINED_SYMBOLS = frozenset(("・",))


def raw_text(raw):
    """元データの記載を文字列として保持する。"""
    return "" if raw is None else str(raw)


def parse_percent(raw):
    """
    公表された百分率を数値化する。
    0を示す記号（「-」）は0.0とし、算出不能を示す記号（「・」）、空欄、
    エラー値、0～100の範囲外の値は欠測（None）とする。
    """
    s = raw_text(raw).strip()

    if s in ZERO_SYMBOLS:
        return 0.0

    if not s or s in UNDEFINED_SYMBOLS:
        return None

    try:
        v = float(s.replace(",", ""))
    except (ValueError, TypeError):
        return None

    if not math.isfinite(v):
        return None

    if not 0 <= v <= 100:
        return None

    return v


def source_value_kind(raw):
    """元データの記載を品質管理用に分類する。"""
    s = raw_text(raw).strip()

    if not s:
        return "blank_missing"

    if s in ZERO_SYMBOLS:
        return "symbol_zero"

    if s in UNDEFINED_SYMBOLS:
        return "undefined_missing"

    if s.startswith("#"):
        return "error_missing"

    try:
        v = float(s.replace(",", ""))
    except (ValueError, TypeError):
        return "other_invalid_missing"

    if not math.isfinite(v):
        return "nonfinite_missing"

    if not 0 <= v <= 100:
        return "out_of_range_missing"

    if v == 0:
        return "numeric_zero"

    return "numeric_nonzero"



def validate_raw_numbers(data, name):
    """
    元データの記載に対する数値変換規則を適用し、
    抽出済みCSVの値と一致することを確認する。
    """
    raw = data["raw_value"].map(
        parse_percent
    ).astype(float)

    value = pd.to_numeric(
        data["ge_share_percent"],
        errors="coerce"
    )

    discrepancy = (
        raw.notna()
        & value.notna()
        & ((raw - value).abs() > 1e-8)
    )

    mask_mismatch = raw.isna() != value.isna()

    n = int(
        discrepancy.sum() + mask_mismatch.sum()
    )

    if n:
        raise ValueError(
            f"{name}: 元データの記載と解析値の"
            f"不一致 {n}件"
        )

    return n


def check_therapeutic_names(th):
    """薬効分類名にふりがな（末尾のカタカナ読み）が混入していないか確認する。"""
    names = th[["therapeutic_code", "therapeutic_name"]].drop_duplicates().copy()
    names["furigana_suspected"] = names["therapeutic_name"].astype(str).apply(
        lambda s: bool(FURIGANA_TAIL.search(s)))
    save_csv(names, "QA_08_therapeutic_name_check.csv")
    bad = names[names["furigana_suspected"]]
    if len(bad) and STRICT:
        raise ValueError("薬効分類名にふりがなの混入が疑われます（例：" + "、".join(bad.therapeutic_name.head(3)) +
                         "）。01_build_dataset.py で作成したCSVを入力にしてください。")
    print(f"[OK] 薬効分類名のふりがな混入の疑い：{len(bad)}件")
    return len(bad)


def compare_two_months(data, column, name):
    """2024年9月と10月を区分キーで1対1に結合し、変化（ポイント）を算出する。"""
    before = data.loc[data.month == "2024-09", [column, "ge_share_percent"]].rename(columns={"ge_share_percent": "before_pct"})
    after = data.loc[data.month == "2024-10", [column, "ge_share_percent"]].rename(columns={"ge_share_percent": "after_pct"})
    # validate="one_to_one"：同じ区分が重複していれば停止する
    matched = before.merge(after, on=column, how="outer", validate="one_to_one", indicator=True)
    if not matched._merge.eq("both").all():
        raise ValueError(f"{name}: 比較対象の分類が前後で異なります。{matched._merge.value_counts()}")
    matched["difference_pp"] = matched.after_pct - matched.before_pct
    # 年齢階級と都道府県には欠測がないはず（薬効分類は欠測区分がある）
    if matched["difference_pp"].isna().any() and name != "therapeutic":
        raise ValueError(f"{name}: 介入直前と直後の値に欠測が存在")
    matched["before_month"] = "2024-09"
    matched["after_month"] = "2024-10"
    save_csv(matched, f"QA_pairwise_join_{name}_SepOct2024.csv")
    report(f"【結合監査】{name}：2024年9月と10月を {column} で1:1結合（{len(matched)}区分）", matched, 5)
    return matched


# =====================================================================
# 分割時系列解析（ITS）
# =====================================================================

def make_design(df, use_season=True):
    """回帰の説明変数（デザイン行列）を作る。同じ式を誰でも再構築できるよう出力もする。"""
    t = df.copy().sort_values("month").reset_index(drop=True)
    expected = list(pd.period_range(START, END, freq="M").astype(str))
    if t.month.tolist() != expected:
        raise ValueError("ITSの50か月配列が欠測/並び違い。月を0..49に割り当てられません")
    idx = expected.index(POLICY)                          # 介入月の番号（2024年10月＝30）
    t["time"] = np.arange(len(t), dtype=float)            # t：2022年4月を0とする通し番号
    t["post"] = (t.time >= idx).astype(float)             # Post：導入月以降を1
    t["time_after"] = np.maximum(t.time - idx, 0)         # TimeAfter：max(0, t−30)
    X = t[["time", "post", "time_after"]].copy()
    if use_season:
        # 暦月ダミー変数：12か月のうち1つ（基準月）を省いて11個にする（多重共線性を避ける）。
        # 月を文字として並べると "1","10","11","12","2",… の順になり、先頭の1月が基準になる。
        calmonth = pd.to_datetime(t.month).dt.month.astype(str)
        dummies = pd.get_dummies(calmonth, prefix="m", drop_first=True, dtype=float)
        X = pd.concat([X, dummies], axis=1)
    X = sm.add_constant(X, has_constant="add").astype(float)
    return t, X


def fit_its(monthly, outcome, label, use_season=True, maxlags=3):
    """OLS＋HAC標準誤差で分節回帰を推定する。post＝水準変化、time_after＝傾きの変化。"""
    monthly = monthly[["month", outcome]].rename(columns={outcome: "outcome"}).copy()
    t, X = make_design(monthly, use_season=use_season)
    if t.outcome.isna().any():
        raise ValueError(f"ITS {label}: 欠測月があります")
    # OLSで推定し、標準誤差はHAC（Newey–West法、Bartlettカーネル、小標本補正なし）
    fit = sm.OLS(t.outcome.astype(float), X).fit(cov_type="HAC", cov_kwds={"maxlags": maxlags})
    conf = fit.conf_int(alpha=.05)
    # 導入後の傾き（β1＋β3）とその95%CI：HAC共分散行列を用いた線形結合の検定
    ps = fit.t_test("time + time_after = 0")
    ps_est = float(np.asarray(ps.effect).ravel()[0])
    ps_se = float(np.asarray(ps.sd).ravel()[0])
    ps_p = float(np.asarray(ps.pvalue).ravel()[0])
    ps_low, ps_high = np.asarray(ps.conf_int(alpha=.05)).ravel()
    records = []
    for coefficient in ["time", "post", "time_after"]:
        records.append(dict(model=label, seasonal_month_FE=use_season, HAC_lags=maxlags,
            outcome=outcome, n_obs=int(fit.nobs), term=coefficient,
            estimate=fit.params[coefficient], se_HAC=fit.bse[coefficient],
            ci95_low=conf.loc[coefficient, 0], ci95_high=conf.loc[coefficient, 1],
            p_value=fit.pvalues[coefficient], r_squared=fit.rsquared,
            post_slope=ps_est, post_slope_se_HAC=ps_se,
            post_slope_ci95_low=ps_low, post_slope_ci95_high=ps_high,
            post_slope_p_value=ps_p))
    # 監査用：月ごとの説明変数・観測値・予測値・残差
    audit = X.copy()
    audit.insert(0, "month", t.month)
    audit["outcome"] = t.outcome.values
    audit["fitted"] = fit.fittedvalues.values
    audit["residual"] = fit.resid.values
    # 残差の自己相関の確認：Durbin–Watson統計量とLjung–Box検定（ラグ6）
    ljung = acorr_ljungbox(fit.resid, lags=[min(6, len(t) // 3)], return_df=True)
    diag = dict(model=label, use_season=use_season, HAC_lags=maxlags,
       n=int(fit.nobs), n_parameters=X.shape[1], r2=fit.rsquared,
       durbin_watson=sm.stats.stattools.durbin_watson(fit.resid),
       ljungbox_lag=int(ljung.index[0]), ljungbox_p=float(ljung.lb_pvalue.iloc[0]))
    return pd.DataFrame(records), audit, diag


# =====================================================================
# 表1
# =====================================================================

def make_table1(coef_all):
    """表1：ITSの推定値を「推定値（95%CI）」の形に整形し、表と元データを保存する。"""
    rows_formatted, rows_source = [], []
    for row_label, model in TABLE1_ROWS:
        sub = coef_all[coef_all.model == model]
        if len(sub) != 3:
            raise ValueError(f"表1：モデル {model} の推定値が見つかりません")
        outcome = sub.outcome.iloc[0]
        dec = TABLE1_DECIMALS[outcome]
        rec = {"Model": row_label}
        for term, col_label in TABLE1_COLUMNS:
            if term == "post_slope":
                # 導入後の傾き（β1＋β3）：3行とも同じ値が入っているので1行目を使う
                r = sub.iloc[0]
                est, lo, hi = r.post_slope, r.post_slope_ci95_low, r.post_slope_ci95_high
                se, p = r.post_slope_se_HAC, r.post_slope_p_value
            else:
                r = sub[sub.term == term].iloc[0]
                est, lo, hi, se, p = r.estimate, r.ci95_low, r.ci95_high, r.se_HAC, r.p_value
            text = fmt_est_ci(est, lo, hi, dec[term])
            rec[col_label] = text
            rows_source.append(dict(table_row=row_label, model=model, outcome=outcome,
                                    term=term, column=col_label, estimate=est, ci95_low=lo,
                                    ci95_high=hi, se_HAC=se, p_value=p,
                                    decimals=dec[term], formatted=text))
        rows_formatted.append(rec)
    table1 = pd.DataFrame(rows_formatted)
    source = pd.DataFrame(rows_source)
    # 1) そのまま表として使える形（CSV）
    save_csv(table1, "Table1_ITS_formatted.csv")
    # 2) 表の各セルの元の数値（推定値・信頼区間・標準誤差・p値・桁数）
    save_csv(source, "Table1_ITS_source_values.csv")
    # 3) 表題と注
    (RESULT_DIR / "Table1_title_and_note.txt").write_text(
        f"{TABLE1_NUMBER}. {TABLE1_TITLE}\n\n{TABLE1_NOTE}\n", encoding="utf-8")
    # 4) Excel workbook: one stand-alone Table 1 file, same formatted coefficients.
    export_formatted_xlsx(RESULT_DIR / "Table1_ITS_formatted.xlsx",
                          [("Table1", f"{TABLE1_NUMBER}. {TABLE1_TITLE}", table1, TABLE1_NOTE)])

    report(f"[Table 1] {TABLE1_NUMBER}. {TABLE1_TITLE}", table1, 10)
    return table1, source


# =====================================================================
# 追加の表・考察用の補足解析
# =====================================================================

def national_sepoct_by_year(nat):
    """全国：各年の9月→10月の変化（導入年2024年と、その他の年の比較用）。"""
    v = dict(zip(nat["month"], nat["ge_share_percent"]))
    rows = []
    for y in range(int(START[:4]), int(END[:4]) + 1):
        s, o = f"{y}-09", f"{y}-10"
        if s in v and o in v:
            rows.append(dict(year=y, sep_pct=v[s], oct_pct=v[o], difference_pp=v[o] - v[s],
                             policy_year=(o == POLICY)))
    return pd.DataFrame(rows)


def therapeutic_missing_list(th):
    """薬効分類の欠測区分の一覧（区分ごとの欠測月数・最初と最後の欠測月・元の記載）。"""
    miss = th[th["ge_share_percent"].isna()].copy()
    miss["raw_value"] = miss["raw_value"].fillna("（空欄）").astype(str).replace("", "（空欄）")
    out = (miss.groupby(["therapeutic_code", "therapeutic_name", "therapeutic_level"])
               .agg(n_missing_months=("month", "size"),
                    first_missing_month=("month", "min"),
                    last_missing_month=("month", "max"),
                    raw_values=("raw_value", lambda x: ",".join(sorted(set(x)))))
               .reset_index())
    return out


def nonge_reduction_tables(pref_pair, age_pair, th_pair):
    """考察用：非GE割合（100−GE数量割合）が2024年9月→10月に何%減ったかを算出する。
    都道府県・年齢階級・薬効2桁分類（両月に数値がある区分）について算出する。"""
    def add_cols(d):
        d = d.copy()
        d["nonGE_before_pct"] = 100 - d["before_pct"]      # 9月の非GE割合
        d["nonGE_after_pct"] = 100 - d["after_pct"]        # 10月の非GE割合
        # 減少率（%）＝（9月の非GE割合−10月の非GE割合）÷ 9月の非GE割合 × 100
        d["nonGE_relative_reduction_pct"] = (d["nonGE_before_pct"] - d["nonGE_after_pct"]) / d["nonGE_before_pct"] * 100
        return d

    def summarize(d, label_col, dataset):
        x = d["nonGE_relative_reduction_pct"]
        i_min, i_max = x.idxmin(), x.idxmax()
        return dict(dataset=dataset, n=len(d),
                    mean_relative_reduction_pct=x.mean(),
                    sd_relative_reduction_pct=x.std(ddof=1),
                    min_relative_reduction_pct=x[i_min], min_category=d.loc[i_min, label_col],
                    max_relative_reduction_pct=x[i_max], max_category=d.loc[i_max, label_col],
                    # 9月の値との相関：絶対変化（ポイント）と減少率（%）を比べる
                    r_baseline_vs_absolute_change=d["before_pct"].corr(d["difference_pp"]),
                    r_baseline_vs_relative_reduction=d["before_pct"].corr(x))

    # 都道府県（北海道から沖縄県の順）
    p = add_cols(pref_pair[["prefecture", "before_pct", "after_pct", "difference_pp"]])
    p.insert(1, "prefecture_display", p["prefecture"].map(pref_display))
    p["jis_order"] = p["prefecture"].map(pref_order_key)
    p = p.sort_values("jis_order").reset_index(drop=True)
    # 年齢階級（年齢順）と、0～19歳／20歳以上の区分
    a = add_cols(age_pair[["age_group", "age_lower", "before_pct", "after_pct", "difference_pp"]])
    a = a.sort_values("age_lower").reset_index(drop=True)
    a["age_band"] = np.where(a["age_lower"] < 20, "0-19歳", "20歳以上")
    # 薬効2桁分類：両月に数値がある区分のみ（生薬・漢方関連の3区分は欠測のため除く）。分類コード順
    t = th_pair.loc[th_pair["therapeutic_level"] == 2,
                    ["therapeutic_code", "therapeutic_name", "before_pct", "after_pct", "difference_pp"]]
    t = add_cols(t.dropna(subset=["before_pct", "after_pct"]))
    t = t.sort_values("therapeutic_code").reset_index(drop=True)
    if (t["nonGE_before_pct"] <= 0).any():
        raise ValueError("薬効2桁分類：9月の非GE割合が0の区分があり、減少率を計算できません")
    summary = pd.DataFrame([summarize(p, "prefecture_display", "prefecture"),
                            summarize(a, "age_group", "age"),
                            summarize(t, "therapeutic_name", "therapeutic2")])
    # 年齢の2区分ごとの要約（最小・最大・平均）
    rows = []
    for band, g in a.groupby("age_band", sort=False):
        x = g["nonGE_relative_reduction_pct"]
        rows.append(dict(age_band=band, n=len(g), mean_relative_reduction_pct=x.mean(),
                         min_relative_reduction_pct=x.min(), min_age_group=g.loc[x.idxmin(), "age_group"],
                         max_relative_reduction_pct=x.max(), max_age_group=g.loc[x.idxmax(), "age_group"]))
    band = pd.DataFrame(rows)
    save_csv(p, "table_prefecture_nonGE_reduction_SepOct2024.csv")
    save_csv(a, "table_age_nonGE_reduction_SepOct2024.csv")
    save_csv(t, "table_therapeutic2_nonGE_reduction_SepOct2024.csv")
    save_csv(summary, "table_nonGE_reduction_summary.csv")
    save_csv(band, "table_age_nonGE_reduction_by_band.csv")
    return p, a, t, summary, band


# Journal-facing column names used for Table S1–S10.
SUPP_EN_COLUMNS = {
    "分類コード": "Therapeutic category code", "分類名": "Therapeutic category",
    "薬効大分類": "Two-digit therapeutic category", "薬効中分類": "Three-digit therapeutic subcategory",
    "上位の薬効大分類": "Parent two-digit category", "階層": "Category level",
    "欠測セル数（月数）": "Missing monthly values, n", "欠測期間": "Period with missing values",
    "年月": "Month", "Generic drug use proportion (%)": "Generic drug use proportion (%)",
    "前月差（ポイント）": "Change from previous month (percentage points)",
    "2024年9月（%）": "September 2024 (%)", "2024年10月（%）": "October 2024 (%)",
    "変化量（ポイント）": "September-to-October change (percentage points)",
    "9月から10月への変化量（ポイント）": "September-to-October change (percentage points)",
    "非GE割合の減少率（%）": "Relative reduction in non-generic proportion (%)",
    "備考": "Notes", "モデル": "Model", "観測数（月）": "Months, n",
    "パラメータ数": "Parameters, n", "決定係数": "R-squared",
    "Durbin–Watson統計量": "Durbin–Watson statistic",
    "都道府県": "Prefecture", "年齢階級": "Age group (years)",
    "標準偏差（ポイント）": "Standard deviation (percentage points)",
    "範囲（ポイント）": "Range (percentage points)",
    "IQR（ポイント）": "Interquartile range (percentage points)",
    "区分": "Stratum", "名称": "Category",
    "水準変化（95%CI）": "Immediate level change (95% CI; percentage points)",
    "p値": "Unadjusted p-value", "調整後p値": "BH-adjusted p-value",
}

def englishize_formatted_table(key, df):
    out = df.copy()
    if "分類コード" in out.columns:
        code = out["分類コード"].astype(str)
        for col in ("分類名", "薬効大分類", "薬効中分類"):
            if col in out.columns:
                out[col] = ["" if c == "合計" else therapeutic_english(c, name)
                            for c, name in zip(code, out[col])]
        if "上位の薬効大分類" in out.columns:
            out["上位の薬効大分類"] = [f"{c[:2]} {therapeutic_english(c[:2])}"
                                          for c in code]
        out["分類コード"] = code.replace({"合計": "Total"})
    if "都道府県" in out.columns:
        out["都道府県"] = out["都道府県"].map(pref_english)
    if "年齢階級" in out.columns:
        out["年齢階級"] = out["年齢階級"].map(age_english)
    if "名称" in out.columns and "区分" in out.columns:
        out["名称"] = [age_english(n) if d == "年齢階級" else pref_english(n)
                       for d, n in zip(out["区分"], out["名称"])]
        out["区分"] = out["区分"].map({"年齢階級": "Age group", "都道府県": "Prefecture"})
    if "階層" in out.columns:
        out["階層"] = out["階層"].map({"2桁分類": "2-digit", "3桁分類": "3-digit", "": ""})
    if "年月" in out.columns:
        out["年月"] = out["年月"].astype(str).map(lambda x: re.sub(r"(\d{4})年(\d{1,2})月", lambda m: f"{m.group(1)}-{int(m.group(2)):02d}", x))
    if "欠測期間" in out.columns:
        out["欠測期間"] = out["欠測期間"].astype(str).str.replace("年", "-", regex=False).str.replace("月", "", regex=False).str.replace("～", " to ", regex=False)
    if "備考" in out.columns:
        out["備考"] = out["備考"].replace({"長期収載品の選定療養の導入月": "Intervention month"})
    if "Ljung–Box" in " ".join(out.columns):
        out.columns = [re.sub(r"Ljung–Box検定のp値（ラグ(\d+)）", r"Ljung–Box p-value (lag \1)", c) for c in out.columns]
    out = out.rename(columns=SUPP_EN_COLUMNS)
    unknown = [c for c in out.columns if re.search(r"[ぁ-んァ-ヶ一-龯]", c)]
    if unknown: raise ValueError(f"Untranslated table column names in {key}: {unknown}")
    # Protect English-only submission tables against untranslated row labels.
    source_cells = out.astype(str).to_numpy().ravel()
    non_english = [v for v in source_cells if re.search(r"[ぁ-んァ-ヶ一-龯]", v)]
    if non_english:
        raise ValueError(f"Untranslated table cells in {key}: {non_english[:5]}")
    return out

def english_supp_note(key, d, inputs, red_summary, red_band, th_pair):
    notes = {
      "missing": ("Monthly values were screened for missing entries in each source table. "
                  f"Missing/total cells: national {inputs['national'].ge_share_percent.isna().sum()}/{len(inputs['national'])}; "
                  f"age {inputs['age'].ge_share_percent.isna().sum()}/{len(inputs['age'])}; "
                  f"prefecture {inputs['prefecture'].ge_share_percent.isna().sum()}/{len(inputs['prefecture'])}; "
                  f"therapeutic category {inputs['therapeutic'].ge_share_percent.isna().sum()}/{len(inputs['therapeutic'])}. "
                  "Source-table dashes indicating zero "
                  "were interpreted as 0%. "
                  "Undefined entries, blank cells, errors "
                  "and invalid percentages were treated "
                  "as missing. "
                  "Missing periods indicate the first and "
                  "last months with missing values and "
                  "need not be contiguous."),
      "national_monthly": "Monthly change was calculated as the current-month minus the previous-month proportion. The October change corresponds to the September-to-October difference.",
      "its_diagnostics": "The number of parameters includes the intercept. Altering the HAC lag does not alter the fitted regression coefficients or ordinary residuals; national primary and lag-6 models therefore share residual diagnostics.",
      "pref_dispersion": "Calculated from 47 prefectures weighted equally. SD uses the sample standard deviation (n − 1); the range is maximum minus minimum and the IQR is Q3 minus Q1 (linear interpolation).",
      "therapeutic3_change": "Three-digit subcategories are nested within two-digit categories and were not combined with their parent categories. Change = October minus September 2024. A dash (—) denotes unavailable published values.",
      "subgroup_its_age_pref": ("Segmentation models included calendar-month indicators (January reference). CIs were based on Newey–West HAC standard errors (maximum lag 3). "
                                "Immediate level changes are in percentage points. Benjamini–Hochberg adjustment was performed separately for age groups and prefectures."),
      "subgroup_its_therapeutic2": ("ITS was restricted to therapeutic categories with values in all 50 months; a dash (—) denotes unavailable estimates. "
                                     "CIs are based on Newey–West HAC standard errors (maximum lag 3). Adjusted p-values use Benjamini–Hochberg correction within the analyzed categories."),
    }
    basic = ("Change = October minus September 2024 (percentage points). The non-generic proportion is 100 minus the generic proportion; "
             "relative reduction = 100 × (September non-generic proportion − October non-generic proportion) / September non-generic proportion.")
    if key == "prefecture_change":
        s = red_summary.set_index("dataset").loc["prefecture"]
        return (basic + f" Pearson correlation with the September baseline: absolute change, r = {fmt_num(s['r_baseline_vs_absolute_change'], 3)}; "
                f"relative reduction, r = {fmt_num(s['r_baseline_vs_relative_reduction'], 3)}. "
                f"Unweighted mean relative reduction = {fmt_num(s['mean_relative_reduction_pct'], 1)}%.")
    if key == "age_change":
        bands = "; ".join(
            f"{age_english(row.age_band)}: {int(row.n)} age groups, "
            f"{fmt_num(row.min_relative_reduction_pct, 1)}–{fmt_num(row.max_relative_reduction_pct, 1)}%"
            for row in red_band.itertuples()
        )
        return basic + " Age-group results are presented in ascending age order. " + bands + "."
    if key == "therapeutic2_change":
        s = red_summary.set_index("dataset").loc["therapeutic2"]
        return (basic + " A dash (—) denotes unavailable published values. "
                f"Pearson correlations among {int(s['n'])} evaluable categories: baseline versus absolute change, "
                f"r = {fmt_num(s['r_baseline_vs_absolute_change'], 3)}; baseline versus relative reduction, "
                f"r = {fmt_num(s['r_baseline_vs_relative_reduction'], 3)}.")
    return notes[key]


def export_formatted_xlsx(path, sheets):
    """Write one English table per Excel file; never alter analytical results.

    Row 1: English title and notes. Row 2: English column headers.
    Row 3 onward: unmodified manuscript-formatted values.
    No cell fills, colors, borders, or alternating-row shading are applied.
    """
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError(
            "Excel export requires openpyxl. "
            "Install with: conda install openpyxl / pip install openpyxl."
        ) from exc

    if len(sheets) != 1:
        raise ValueError("Each Excel file must contain exactly one table.")
    sheet_name, title, data, note = sheets[0]
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ncol, nrow = len(data.columns), len(data)
    if not ncol:
        raise ValueError(f"No columns in {sheet_name}")

    # Display the legend in the first row without fill or borders.
    legend = f"{title}\nNote: {note}" if note else str(title)
    ws.cell(row=1, column=1, value=legend)
    if ncol > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.row_dimensions[1].height = 110 if len(legend) > 250 else 76
    legend_cell = ws.cell(1, 1)
    legend_cell.font = Font(name="Aptos", size=11, bold=True)
    legend_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for j, column_name in enumerate(data.columns, 1):
        cell = ws.cell(row=2, column=j, value=str(column_name))
        cell.font = Font(name="Aptos", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 52

    for i, row in enumerate(data.itertuples(index=False, name=None), 3):
        for j, value in enumerate(row, 1):
            # Copy already formatted strings exactly; do not recalculate or round.
            if pd.isna(value):
                value = None
            elif isinstance(value, np.generic):
                value = value.item()
            cell = ws.cell(row=i, column=j, value=value)
            cell.font = Font(name="Aptos", size=10)
            cell.alignment = Alignment(horizontal="left" if j <= 2 else "center",
                                       vertical="center", wrap_text=True)
        ws.row_dimensions[i].height = 27

    for j, col in enumerate(data.columns, 1):
        samples = [str(x) for x in data.iloc[:300, j-1].dropna()]
        longest = max([len(str(col))] + [min(len(v), 45) for v in samples])
        width = min(47, max(16, longest + 3))
        if j == 1 and ncol >= 3:
            width = min(width, 37)
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = "A3"
    ws.sheet_view.showGridLines = False
    ws.print_options.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    wb.save(path)
    if not path.is_file() or path.stat().st_size == 0:
        raise RuntimeError(f"Excel export failed: {path}")
    print("Saved Excel table:", path)
    return True


# =====================================================================
# 補足表（結果の本文に記載した数値の一覧）
# =====================================================================

def ym_label(m):
    """「2024-10」を「2024年10月」にする。"""
    return f"{int(m[:4])}年{int(m[5:7])}月"


def age_label_text(label):
    """年齢階級名を本文と同じ表記にする（例：10-14歳→10～14歳）。"""
    return re.sub(r"^(\d+)-(\d+)歳$", r"\1～\2歳", str(label))


def fmt_cell(x, decimals):
    """表のセル：数値を指定の桁数で表示し、欠測は「—」にする。"""
    return "—" if pd.isna(x) else fmt_num(float(x), decimals)


def fmt_p(p):
    """p値：0.001未満は「<0.001」、それ以外は小数点以下3桁で表示する。欠測は「—」。"""
    if pd.isna(p):
        return "—"
    return "<0.001" if p < 0.001 else f"{p:.3f}"


def supp_missing(inputs, miss):
    """薬効分類の欠測区分（全国・年齢階級・都道府県の欠測の有無は注に記載）。"""
    m = miss.sort_values(["therapeutic_level", "therapeutic_code"]).reset_index(drop=True)
    rows = [{"分類コード": r.therapeutic_code, "分類名": r.therapeutic_name,
             "階層": f"{int(r.therapeutic_level)}桁分類",
             "欠測セル数（月数）": int(r.n_missing_months),
             "欠測期間": f"{ym_label(r.first_missing_month)}～{ym_label(r.last_missing_month)}"}
            for r in m.itertuples()]
    # 最終行に合計（欠測セル数を照合するため）
    rows.append({"分類コード": "合計", "分類名": "", "階層": "",
                 "欠測セル数（月数）": int(m["n_missing_months"].sum()), "欠測期間": ""})
    # 注：4つのデータセットそれぞれの欠測セル数／全セル数（データから算出）
    n_months = inputs["national"]["month"].nunique()
    cells = {k: len(v) for k, v in inputs.items()}
    misses = {k: int(v["ge_share_percent"].isna().sum()) for k, v in inputs.items()}
    raws = sorted({s for v in m["raw_values"] for s in str(v).split(",")})
    note = (f"注：観察期間は{n_months}か月。欠測セル数／全セル数は、全国{misses['national']}／{cells['national']}、"
            f"年齢階級{misses['age']}／{cells['age']}、都道府県{misses['prefecture']}／{cells['prefecture']}、"
            f"薬効分類{misses['therapeutic']}／{cells['therapeutic']}。"
            f"欠測は統計表に数値の記載がなかったセル（元の記載：{'、'.join(raws)}）。")
    return pd.DataFrame(rows), m, note


def supp_national_monthly(nat):
    """全国のGE数量割合の月次値と前月差（各年10月の前月差＝9月から10月への変化量）。"""
    d = nat.sort_values("month")[["month", "ge_share_percent"]].reset_index(drop=True)
    d["diff_from_previous_month_pp"] = d["ge_share_percent"].diff()   # 前月差（ポイント）
    fmt = pd.DataFrame({
        "年月": d["month"].map(ym_label),
        "Generic drug use proportion (%)": d["ge_share_percent"].map(lambda x: fmt_cell(x, 2)),
        "前月差（ポイント）": d["diff_from_previous_month_pp"].map(lambda x: fmt_cell(x, 2)),
        "備考": np.where(d["month"] == POLICY, "長期収載品の選定療養の導入月", "")})
    note = "注：前月差は当月の値−前月の値。各年10月の前月差が、9月から10月への変化量にあたる。"
    return fmt, d, note


def supp_its_diagnostics(diag_df):
    """分割時系列解析の残差診断（表1と同じ5つのモデル）。"""
    row_label = {model: label for label, model in TABLE1_ROWS}
    d = diag_df[diag_df["model"].isin(row_label)].copy()
    d.insert(0, "table_row", d["model"].map(row_label))
    lag = int(d["ljungbox_lag"].iloc[0])
    fmt = pd.DataFrame({
        "モデル": d["table_row"],
        "観測数（月）": d["n"].astype(int),
        "パラメータ数": d["n_parameters"].astype(int),
        "決定係数": d["r2"].map(lambda x: fmt_cell(x, 3)),
        "Durbin–Watson統計量": d["durbin_watson"].map(lambda x: fmt_cell(x, 2)),
        f"Ljung–Box検定のp値（ラグ{lag}）": d["ljungbox_p"].map(lambda x: fmt_cell(x, 2))})
    note = ("注：パラメータ数は定数項を含む。HAC標準誤差の最大ラグは回帰係数と残差に影響しないため、"
            "全国の主解析と最大ラグ6のモデルの残差診断の値は同じである。")
    return fmt, d, note


def supp_prefecture_change(p_red, red_summary):
    """都道府県別の2024年9月・10月の値、変化量、非GE割合の減少率（北海道から沖縄県の順）。"""
    d = p_red.copy()
    fmt = pd.DataFrame({
        "都道府県": d["prefecture_display"],
        "2024年9月（%）": d["before_pct"].map(lambda x: fmt_cell(x, 2)),
        "2024年10月（%）": d["after_pct"].map(lambda x: fmt_cell(x, 2)),
        "変化量（ポイント）": d["difference_pp"].map(lambda x: fmt_cell(x, 2)),
        "非GE割合の減少率（%）": d["nonGE_relative_reduction_pct"].map(lambda x: fmt_cell(x, 1))})
    s = red_summary.set_index("dataset").loc["prefecture"]
    note = ("注：変化量＝2024年10月の値−2024年9月の値。非GE割合＝100−GE数量割合。"
            "非GE割合の減少率＝（9月の非GE割合−10月の非GE割合）÷9月の非GE割合×100。"
            f"2024年9月の値と変化量とのPearson相関係数は{fmt_num(s['r_baseline_vs_absolute_change'], 3)}、"
            f"2024年9月の値と非GE割合の減少率とのPearson相関係数は{fmt_num(s['r_baseline_vs_relative_reduction'], 3)}。"
            f"非GE割合の減少率の単純平均は{fmt_num(s['mean_relative_reduction_pct'], 1)}%。")
    return fmt, d, note


def supp_pref_dispersion(disp):
    """47都道府県のGE数量割合の標準偏差・範囲・IQRの月次値。"""
    d = disp[["month", "sd", "range", "iqr"]].copy()
    fmt = pd.DataFrame({
        "年月": d["month"].map(ym_label),
        "標準偏差（ポイント）": d["sd"].map(lambda x: fmt_cell(x, 2)),
        "範囲（ポイント）": d["range"].map(lambda x: fmt_cell(x, 2)),
        "IQR（ポイント）": d["iqr"].map(lambda x: fmt_cell(x, 2)),
        "備考": np.where(d["month"] == POLICY, "長期収載品の選定療養の導入月", "")})
    note = ("注：各月の47都道府県のGE数量割合から算出した（各都道府県に等しい重み）。"
            "標準偏差はn−1で除した値、範囲は最大値−最小値、IQRは第3四分位数−第1四分位数（線形補間法）。")
    return fmt, d, note


def supp_age_change(a_red, red_band):
    """年齢階級別の2024年9月・10月の値、変化量、非GE割合の減少率（年齢順）。"""
    d = a_red.copy()
    fmt = pd.DataFrame({
        "年齢階級": d["age_group"].map(age_label_text),
        "2024年9月（%）": d["before_pct"].map(lambda x: fmt_cell(x, 2)),
        "2024年10月（%）": d["after_pct"].map(lambda x: fmt_cell(x, 2)),
        "変化量（ポイント）": d["difference_pp"].map(lambda x: fmt_cell(x, 2)),
        "非GE割合の減少率（%）": d["nonGE_relative_reduction_pct"].map(lambda x: fmt_cell(x, 1))})
    bands = "、".join(f"{age_label_text(r.age_band.replace('-', '～'))}の{int(r.n)}階級で"
                      f"{fmt_num(r.min_relative_reduction_pct, 1)}～{fmt_num(r.max_relative_reduction_pct, 1)}%"
                      for r in red_band.itertuples())
    note = ("注：変化量＝2024年10月の値−2024年9月の値。非GE割合＝100−GE数量割合。"
            "非GE割合の減少率＝（9月の非GE割合−10月の非GE割合）÷9月の非GE割合×100。"
            f"非GE割合の減少率は、{bands}であった。")
    return fmt, d, note


def supp_therapeutic2(th_pair, t_red, red_summary):
    """薬効大分類（2桁分類）別の2024年9月・10月の値、変化量、非GE割合の減少率（分類コード順）。"""
    d = th_pair[th_pair["therapeutic_level"] == 2].sort_values("therapeutic_code").copy()
    # 減少率は数値がある区分（17区分）だけにあり、欠測の区分（生薬・漢方関連）は空欄→「—」になる
    d = d.merge(t_red[["therapeutic_code", "nonGE_relative_reduction_pct"]], on="therapeutic_code",
                how="left", validate="one_to_one")
    fmt = pd.DataFrame({
        "分類コード": d["therapeutic_code"],
        "薬効大分類": d["therapeutic_name"],
        "2024年9月（%）": d["before_pct"].map(lambda x: fmt_cell(x, 2)),
        "2024年10月（%）": d["after_pct"].map(lambda x: fmt_cell(x, 2)),
        "変化量（ポイント）": d["difference_pp"].map(lambda x: fmt_cell(x, 2)),
        "非GE割合の減少率（%）": d["nonGE_relative_reduction_pct"].map(lambda x: fmt_cell(x, 1))})
    s = red_summary.set_index("dataset").loc["therapeutic2"]
    note = ("注：変化量＝2024年10月の値−2024年9月の値。非GE割合＝100−GE数量割合。"
            "非GE割合の減少率＝（9月の非GE割合−10月の非GE割合）÷9月の非GE割合×100。"
            "「—」は統計表に数値の記載がない区分（欠測）。"
            f"数値がある{int(s['n'])}区分における、2024年9月の値と変化量とのPearson相関係数は"
            f"{fmt_num(s['r_baseline_vs_absolute_change'], 3)}、2024年9月の値と非GE割合の減少率との"
            f"Pearson相関係数は{fmt_num(s['r_baseline_vs_relative_reduction'], 3)}。")
    return fmt, d, note


def supp_therapeutic3(th_pair):
    """薬効中分類（3桁分類）別の2024年9月・10月の値と変化量（分類コード順）。"""
    names2 = dict(zip(th_pair.loc[th_pair["therapeutic_level"] == 2, "therapeutic_code"],
                      th_pair.loc[th_pair["therapeutic_level"] == 2, "therapeutic_name"]))
    d = th_pair[th_pair["therapeutic_level"] == 3].sort_values("therapeutic_code").copy()
    fmt = pd.DataFrame({
        "分類コード": d["therapeutic_code"],
        "薬効中分類": d["therapeutic_name"],
        "上位の薬効大分類": [f"{c[:2]} {names2.get(c[:2], '')}" for c in d["therapeutic_code"]],
        "2024年9月（%）": d["before_pct"].map(lambda x: fmt_cell(x, 2)),
        "2024年10月（%）": d["after_pct"].map(lambda x: fmt_cell(x, 2)),
        "変化量（ポイント）": d["difference_pp"].map(lambda x: fmt_cell(x, 2))})
    note = ("注：3桁分類は統計表に掲載されている区分であり、2桁分類の内訳にあたるため、2桁分類とは合算していない。"
            "変化量＝2024年10月の値−2024年9月の値。「—」は統計表に数値の記載がない区分（欠測）。")
    return fmt, d, note


def supp_subgroup_age_pref(subgroup):
    """年齢階級別・都道府県別の探索的ITS：2024年10月の水準変化（β₂）。"""
    d = subgroup[subgroup["dataset"].isin(["age", "prefecture"])].copy()
    fmt = pd.DataFrame({
        "区分": d["dataset"].map({"age": "年齢階級", "prefecture": "都道府県"}),
        "名称": [age_label_text(c) if ds == "age" else lab
                 for ds, c, lab in zip(d["dataset"], d["category"], d["category_label"])],
        "水準変化（95%CI）": [fmt_est_ci(e, lo, hi, 2) for e, lo, hi in zip(d["level_pp"], d["ci95_low"], d["ci95_high"])],
        "p値": d["p_value"].map(fmt_p),
        "調整後p値": d["p_BH_within_dataset"].map(fmt_p)})
    note = ("注：区分ごとに、1月を基準とする暦月ダミー変数を含む分節回帰をOLSで推定し、"
            f"95%CIはHAC標準誤差（Newey–West法、最大ラグ{HAC_LAGS}）により算出した。"
            "水準変化（β₂）の単位はポイント。調整後p値は、年齢階級と都道府県のそれぞれで"
            "Benjamini–Hochberg法により調整した値。")
    return fmt, d, note


def supp_subgroup_therapeutic2(subgroup, th_pair):
    """薬効大分類別の探索的ITS（水準変化）と、9月から10月への変化量の比較。"""
    base = (th_pair[th_pair["therapeutic_level"] == 2][["therapeutic_code", "therapeutic_name", "difference_pp"]]
            .sort_values("therapeutic_code"))
    its = subgroup[subgroup["dataset"] == "therapeutic2"][["category", "level_pp", "ci95_low", "ci95_high",
                                                          "p_value", "p_BH_within_dataset"]]
    d = base.merge(its, left_on="therapeutic_code", right_on="category", how="left").drop(columns="category")
    fmt = pd.DataFrame({
        "分類コード": d["therapeutic_code"],
        "薬効大分類": d["therapeutic_name"],
        "9月から10月への変化量（ポイント）": d["difference_pp"].map(lambda x: fmt_cell(x, 2)),
        "水準変化（95%CI）": ["—" if pd.isna(e) else fmt_est_ci(e, lo, hi, 2)
                           for e, lo, hi in zip(d["level_pp"], d["ci95_low"], d["ci95_high"])],
        "p値": d["p_value"].map(fmt_p),
        "調整後p値": d["p_BH_within_dataset"].map(fmt_p)})
    n_its = int(d["level_pp"].notna().sum())
    note = ("注：ITSは50か月すべてに数値がある区分のみで実施した。「—」は欠測のため算出していない区分。"
            "推定方法は年齢階級別・都道府県別の補足表と同じ。"
            f"調整後p値は、ITSを実施した{n_its}区分でBenjamini–Hochberg法により調整した値。")
    return fmt, d, note


def make_supplementary_tables(inputs, pref_pair, age_pair, th_pair, disp, diag_df,
                              subgroup, miss, p_red, a_red, t_red, red_summary, red_band):
    """結果の補足表を作成し、CSVと1表1ファイルのExcelで保存する。"""
    SUPP_DIR.mkdir(parents=True, exist_ok=True)
    # 作成する補足表と番号（本文での引用順に S1、S2、… を自動で付ける）
    keys = [k for k in SUPP_ORDER if SUPP_INCLUDE_3DIGIT or k != "therapeutic3_change"]
    number = {k: f"Table S{i}" for i, k in enumerate(keys, 1)}
    builders = {
        "missing": lambda: supp_missing(inputs, miss),
        "national_monthly": lambda: supp_national_monthly(inputs["national"]),
        "its_diagnostics": lambda: supp_its_diagnostics(diag_df),
        "prefecture_change": lambda: supp_prefecture_change(p_red, red_summary),
        "pref_dispersion": lambda: supp_pref_dispersion(disp),
        "age_change": lambda: supp_age_change(a_red, red_band),
        "therapeutic2_change": lambda: supp_therapeutic2(th_pair, t_red, red_summary),
        "therapeutic3_change": lambda: supp_therapeutic3(th_pair),
        "subgroup_its_age_pref": lambda: supp_subgroup_age_pref(subgroup),
        "subgroup_its_therapeutic2": lambda: supp_subgroup_therapeutic2(subgroup, th_pair),
    }
    tables = []
    for k in keys:
        # 各関数は日本語の表と注を作る。出力では表の見出し・ラベルを英語にし、注は英語の注を使う。
        fmt, values, _note_ja = builders[k]()
        fmt = englishize_formatted_table(k, fmt)
        note = english_supp_note(k, values, inputs, red_summary, red_band, th_pair)
        # 1) 表として使う形（文字に整形済み）と、2) 元の数値（丸める前）を別々のCSVで保存
        fmt.to_csv(SUPP_DIR / f"supp_{k}.csv", index=False, encoding="utf-8-sig")
        values.to_csv(SUPP_DIR / f"supp_{k}_values.csv", index=False, encoding="utf-8-sig")
        tables.append(dict(number=number[k], key=k, title=SUPP_TITLE[k], note=note,
                           cited_in=SUPP_CITED_IN[k], formatted=fmt, n_rows=len(fmt)))
    # 索引（番号・表題・引用箇所・ファイル名）
    index = pd.DataFrame([dict(number=t["number"], key=t["key"], title=t["title"],
                               cited_in_results=t["cited_in"], n_rows=t["n_rows"],
                               formatted_csv=f"supp_{t['key']}.csv",
                               values_csv=f"supp_{t['key']}_values.csv") for t in tables])
    index.to_csv(SUPP_DIR / "Supplementary_tables_index.csv", index=False, encoding="utf-8-sig")
    # 表題と注の一覧（原稿の補足資料に貼り付ける用）
    (SUPP_DIR / "Supplementary_tables_titles_and_notes.txt").write_text(
        "\n\n".join(f"{t['number']}. {t['title']}\n{t['note']}" for t in tables) + "\n", encoding="utf-8")
    # One supplementary table = one stand-alone .xlsx file, with no numerical changes.
    for t in tables:
        export_formatted_xlsx(
            SUPP_DIR / f"{t['number'].replace(' ', '_')}.xlsx",
            [(t['number'].replace('Table ', ''), t['number'] + ". " + t['title'],
              t['formatted'], t['note'])])


    report("【補足表】番号・表題・引用箇所", index[["number", "title", "cited_in_results", "n_rows"]], 12)
    return index, tables


# =====================================================================
# 図の作成
# =====================================================================

def set_plot_style():
    """論文用の図の書式（大きめの文字・太めの線）を設定する。"""
    plt.rcParams.update({
        # 図の文字はすべて英語のため、日本語フォントは使わない
        "font.family": ["DejaVu Sans"],
        "font.size": FONT_TICK,
        "axes.labelsize": FONT_LABEL,
        "axes.titlesize": FONT_TITLE,
        "xtick.labelsize": FONT_TICK,
        "ytick.labelsize": FONT_TICK,
        "legend.fontsize": FONT_TICK,
        "axes.spines.top": False,          # 上と右の枠線は描かない
        "axes.spines.right": False,
        "axes.linewidth": 1.2,             # 軸の線を太めにする
        "xtick.major.width": 1.2,
        "ytick.major.width": 1.2,
        "xtick.major.size": 5,
        "ytick.major.size": 5,
        "lines.linewidth": 2.5,
        "savefig.dpi": FIG_DPI,
        "svg.fonttype": "none",            # SVGの文字を図形にせず文字のまま保存（PowerPointで編集しやすい）
        "axes.unicode_minus": False,       # 目盛りのマイナス記号の文字化けを防ぐ
    })


def new_figure(key):
    """図の大きさと描画領域の位置を固定して作る（文字あり・文字なしで同じ配置にするため）。"""
    lay = FIG_LAYOUT[key]
    fig = plt.figure(figsize=(9.5 if key == "therapeutic_change" else FIG_WIDTH_IN, lay["height"]))
    ax = fig.add_axes([lay["left"], lay["bottom"],
                       lay["right"] - lay["left"], lay["top"] - lay["bottom"]])
    return fig, ax


def add_title(fig, key):
    """文字ありの図の上部に、原稿と同じ表題（図番号つき）を描く。"""
    fig.text(0.012, 0.988, f"{FIG_NUMBER[key]}. {FIG_TITLE[key]}", ha="left", va="top",
             fontsize=FONT_TITLE, linespacing=1.35)


def put_text(ax, fig_key, text, xy, offset=(0, 0), coords="data", note="", **kw):
    """文字ありの図に注釈を描き、同じ文字を一覧（ANNOTATIONS）に記録する。"""
    kw.setdefault("fontsize", FONT_ANNOT)
    # xy：注釈の基準点、offset：基準点からのずれ（ポイント単位）
    ax.annotate(text, xy=xy, xycoords=coords, xytext=offset, textcoords="offset points", **kw)
    x, y = xy
    ANNOTATIONS.append(dict(figure_number=FIG_NUMBER[fig_key], figure_key=fig_key,
                            text=text.replace("\n", " / "), position=f"{coords}; offset={offset}",
                            variant="mono_annotated" if CURRENT_MONO else "color_annotated",
                            x=(x.strftime("%Y-%m") if isinstance(x, pd.Timestamp) else x), y=y))


def month_label(x, pos=None):
    """横軸の目盛りを「2022年」「4月」の2段で表示する。"""
    d = mdates.num2date(x)
    return f"{d.year}\n{d.month:02d}"


def format_month_axis(ax):
    """横軸（月）：4月と10月に目盛りを置き、観察期間の前後に少し余白をとる。"""
    ax.xaxis.set_major_locator(mdates.MonthLocator(bymonth=[4, 10]))
    ax.xaxis.set_major_formatter(FuncFormatter(month_label))
    ax.set_xlim((pd.Timestamp(START + "-01") - pd.Timedelta(days=45)).to_pydatetime(),
                (pd.Timestamp(END + "-01") + pd.Timedelta(days=50)).to_pydatetime())


def save_figure(fig, key, variant):
    """Save a figure at the same dimensions in each palette/annotation variant."""
    folder = FIG_DIRS[variant]
    folder.mkdir(parents=True, exist_ok=True)
    names = []
    for ext in FIG_FORMATS:
        fn = f"{FIG_FILE_STEM[key]}_{variant}.{ext}"
        fig.savefig(folder / fn, dpi=FIG_DPI)
        names.append(f"figures/{variant}/{fn}")
    plt.close(fig)
    return names

def draw_national_trend(nat, labeled):
    """全国のGE数量割合の月次推移（原稿の図1）。"""
    key = "national_trend"
    d = nat.sort_values("month").copy()
    d["date"] = pd.to_datetime(d["month"])
    val = dict(zip(d["month"], d["ge_share_percent"]))
    fig, ax = new_figure(key)
    # 折れ線：全国のGE数量割合（50か月）
    ax.plot(d["date"], d["ge_share_percent"], color=BLUE, lw=2.5, marker="o", ms=4.5, zorder=3)
    # 破線：選定療養の導入月（2024年10月）
    ax.axvline(POLICY_DATE, color=ORANGE, ls="--", lw=2, zorder=2)
    # 強調点：本文で数値を示す3時点（導入前月・導入月・最終月）
    hl = d[d["month"].isin(HIGHLIGHT_MONTHS)]
    ax.scatter(hl["date"], hl["ge_share_percent"], s=80, color=ORANGE,
               marker="D" if CURRENT_MONO else "o", zorder=4)
    # 軸
    ax.set_ylabel("Generic drug use proportion (%)")
    ax.set_ylim(80, 95)
    format_month_axis(ax)
    ax.grid(axis="y", alpha=.3)
    if labeled:
        add_title(fig, key)
        # 導入時期の説明（破線の右上）
        put_text(ax, key, "October 2024\nPolicy introduction", (POLICY_DATE, 94.7), (8, 0),
                 ha="left", va="top", color=ORANGE, note="破線の右上")
        # 3時点の数値（位置：基準点からのずれ、文字の揃え方）
        pos = {"2024-09": ((-10, 6), "right", "bottom", "2024年9月の点の左上"),
               "2024-10": ((-10, 8), "right", "bottom", "2024年10月の点の左上"),
               "2026-05": ((0, 12), "right", "bottom", "2026年5月の点の左上")}
        for m in HIGHLIGHT_MONTHS:
            off, ha, va, note = pos[m]
            put_text(ax, key, f"{fmt_num(val[m], 2)}%", (pd.Timestamp(m + "-01"), val[m]), off,
                     ha=ha, va=va, note=note)
    return fig


def draw_pref_sd_trend(disp, labeled):
    """47都道府県のGE数量割合の標準偏差の月次推移（原稿の図4）。"""
    key = "pref_sd_trend"
    d = disp.copy()
    d["date"] = pd.to_datetime(d["month"])
    val = dict(zip(d["month"], d["sd"]))
    fig, ax = new_figure(key)
    # 折れ線：都道府県間の標準偏差（50か月）
    ax.plot(d["date"], d["sd"], color=GREEN, lw=2.5, marker="o", ms=4.5, zorder=3)
    # 破線：選定療養の導入月
    ax.axvline(POLICY_DATE, color=ORANGE, ls="--", lw=2, zorder=2)
    # 強調点：本文で数値を示す3時点
    hl = d[d["month"].isin(HIGHLIGHT_MONTHS)]
    ax.scatter(hl["date"], hl["sd"], s=80, color=ORANGE,
               marker="D" if CURRENT_MONO else "o", zorder=4)
    # 軸（縦軸は0から。上端はデータの最大値に余白を加え、0.5刻みで切り上げ）
    ymax = float(np.ceil((d["sd"].max() + 0.25) * 2) / 2)
    ax.set_ylabel("Between-prefecture SD (percentage points)")
    ax.set_ylim(0, ymax)
    format_month_axis(ax)
    ax.grid(axis="y", alpha=.3)
    if labeled:
        add_title(fig, key)
        put_text(ax, key, "October 2024\nPolicy introduction", (POLICY_DATE, ymax * 0.985), (8, 0),
                 ha="left", va="top", color=ORANGE, note="破線の右上")
        pos = {"2024-09": ((-8, 10), "right", "bottom", "2024年9月の点の左上"),
               "2024-10": ((-10, -8), "right", "top", "2024年10月の点の左下"),
               "2026-05": ((0, -12), "right", "top", "2026年5月の点の左下")}
        for m in HIGHLIGHT_MONTHS:
            off, ha, va, note = pos[m]
            put_text(ax, key, fmt_num(val[m], 2), (pd.Timestamp(m + "-01"), val[m]), off,
                     ha=ha, va=va, note=note)
    return fig


def draw_pref_scatter(pref_pair, labeled):
    """2024年9月のGE数量割合と9月から10月への変化（47都道府県、原稿の図2）。"""
    key = "pref_scatter"
    d = pref_pair.copy()
    fig, ax = new_figure(key)
    # 散布図：横軸＝2024年9月の値、縦軸＝9月から10月への変化
    ax.scatter(d["before_pct"], d["difference_pp"], s=60, color=GREEN, alpha=.85,
               edgecolor="white", linewidth=0.6, zorder=3)
    ax.set_xlabel("Generic drug use proportion in September 2024 (%)")
    ax.set_ylabel("Change (percentage points)")
    # 軸の範囲：データの範囲に余白を加える（左と上は都道府県名を描く分を広めにとる）
    xmin, xmax = d["before_pct"].min(), d["before_pct"].max()
    ymin, ymax = d["difference_pp"].min(), d["difference_pp"].max()
    ax.set_xlim(xmin - 0.10 * (xmax - xmin), xmax + 0.08 * (xmax - xmin))
    ax.set_ylim(ymin - 0.12 * (ymax - ymin), ymax + 0.18 * (ymax - ymin))
    ax.grid(alpha=.3)
    ax.set_axisbelow(True)
    if labeled:
        add_title(fig, key)
        # 相関係数（図の右上）
        r = d["before_pct"].corr(d["difference_pp"])
        put_text(ax, key, f"Pearson r = {fmt_num(r, 3)}", (0.98, 0.96), coords="axes fraction",
                 ha="right", va="top", note="図の右上")
        # 都道府県名：点が集まっている所では、引き出し線をつけて空いている場所に描く
        # （基準点からのずれ（ポイント）, 文字の横の揃え方, 縦の揃え方, 位置の説明）
        label_pos = {"東京": ((-12, -40), "center", "top", "点の左下（引き出し線つき）"),
                     "奈良": ((-10, 22), "center", "bottom", "点の上（引き出し線つき）"),
                     "高知": ((30, 22), "left", "bottom", "点の右上（引き出し線つき）"),
                     "沖縄": ((-16, 18), "right", "center", "点の左上（引き出し線つき）")}
        for p in SCATTER_LABEL_PREFS:
            sub = d[d["prefecture"].map(pref_base) == pref_base(p)]
            if sub.empty:
                continue
            x, y = float(sub["before_pct"].iloc[0]), float(sub["difference_pp"].iloc[0])
            off, ha, va, where = label_pos.get(pref_base(p), ((12, 12), "left", "bottom", "点の右上"))
            put_text(ax, key, pref_english(p), (x, y), off, ha=ha, va=va,
                     arrowprops=dict(arrowstyle="-", color="0.35", lw=0.9, shrinkA=0, shrinkB=4),
                     note=f"{pref_display(p)}の{where}")
    return fig


def draw_pref_sep_oct(pref_pair, labeled):
    """47都道府県の2024年9月と10月のGE数量割合（ドットプロット、原稿の図3）。
    都道府県は2024年9月の値が低い順に上から並べる（補足図1のヒートマップと同じ順）。
    9月と10月を線で結ぶので、9月の値が低い都道府県ほど線が長く（上昇幅が大きく）、
    10月の点の左右の広がり（都道府県間の幅）が9月より狭いことが見て分かる。"""
    key = "pref_sep_oct"
    d = pref_pair.sort_values("before_pct").reset_index(drop=True)   # 9月の値の低い順
    fig, ax = new_figure(key)
    y = np.arange(len(d))
    # 線：各都道府県の9月→10月（線の長さ＝上昇幅）
    ax.hlines(y, d["before_pct"], d["after_pct"], color="0.72", lw=1.6, zorder=2)
    # 点：9月＝白抜きの丸、10月＝塗りつぶしの丸。色だけでなく形でも区別できる（白黒印刷でも読める）
    ax.scatter(d["before_pct"], y, s=46, facecolor="white", edgecolor=BLUE, linewidth=1.6,
               zorder=3, label="September 2024")
    ax.scatter(d["after_pct"], y, s=58, color=ORANGE, edgecolor="white", linewidth=0.6,
               marker="s" if CURRENT_MONO else "o",
               zorder=4, label="October 2024")
    # 縦軸：都道府県名（正式な表記）。0番目（9月の値が最も低い都道府県）を一番上にする
    ax.set_yticks(y, [pref_english(p) for p in d["prefecture"]], fontsize=FONT_HEATMAP_Y)
    ax.set_ylim(len(d) - 0.4, -0.6)
    # 横軸：GE数量割合（%）。範囲はデータから決める（数値の決め打ちをしない）
    ax.set_xlim(float(np.floor(d["before_pct"].min() - 0.5)),
                float(np.ceil(d["after_pct"].max() + 0.5)))
    ax.xaxis.set_major_locator(MultipleLocator(2))
    ax.set_xlabel("Generic drug use proportion (%)")
    ax.grid(axis="x", alpha=.3)
    ax.grid(axis="y", alpha=.12)        # 都道府県名から点をたどるための薄い横線
    ax.set_axisbelow(True)
    # 凡例：9月と10月の区別は図を読むのに必要なので、文字なしの図にも描く
    # （右上は9月の値が低い都道府県の行で、点がない場所）
    ax.legend(loc="upper right", frameon=False, handletextpad=0.2, borderaxespad=0.5)
    if labeled:
        add_title(fig, key)
        # 都道府県間のばらつき（9月→10月）：標準偏差（n−1で除す）と範囲（最大値−最小値）
        sd0, sd1 = d["before_pct"].std(ddof=1), d["after_pct"].std(ddof=1)
        rg0 = d["before_pct"].max() - d["before_pct"].min()
        rg1 = d["after_pct"].max() - d["after_pct"].min()
        text = (f"Sep → Oct 2024 (percentage points)\n"
                f"SD: {fmt_num(sd0, 2)} → {fmt_num(sd1, 2)}\n"
                f"Range: {fmt_num(rg0, 2)} → {fmt_num(rg1, 2)}")
        # 左下は9月の値が高い都道府県の行で、点がない場所
        put_text(ax, key, text, (0.02, 0.02), coords="axes fraction", ha="left", va="bottom",
                 linespacing=1.4, note="図の左下")
    return fig


def draw_age_change(age_pair, labeled):
    """年齢階級別のGE数量割合の変化（2024年9月から10月、原稿の図5）。"""
    key = "age_change"
    d = age_pair.sort_values("age_lower").reset_index(drop=True)
    fig, ax = new_figure(key)
    x = np.arange(len(d))
    # 棒グラフ：年齢階級ごとの変化（ポイント）
    ax.bar(x, d["difference_pp"], color=BLUE, width=0.72,
           edgecolor="#141414" if CURRENT_MONO else BLUE, linewidth=0.5, zorder=3)
    ax.set_xticks(x, [age_display(a) for a in d["age_group"]],
                  rotation=60, ha="right", rotation_mode="anchor")
    ax.set_xlim(-0.7, len(d) - 0.3)
    ax.set_xlabel("Age group (years)")
    ax.set_ylabel("Change (percentage points)")
    # 縦軸の上端：棒の上に数値を縦書きで描けるよう余白をとる
    ax.set_ylim(0, float(np.ceil(d["difference_pp"].max() * 1.25)))
    ax.grid(axis="y", alpha=.3)
    ax.set_axisbelow(True)
    if labeled:
        add_title(fig, key)
        # 各棒の上に数値（21本あるので縦向きに描く）
        for xi, (g, v) in enumerate(zip(d["age_group"], d["difference_pp"])):
            put_text(ax, key, fmt_num(v, 2), (xi, v), (0, 4), ha="center", va="bottom",
                     rotation=90, fontsize=FONT_ANNOT - 1, note=f"{g}の棒の上")
    return fig


def draw_therapeutic_change(th_pair, labeled):
    """薬効2桁分類別のGE数量割合の変化（2024年9月から10月、原稿の図6）。"""
    key = "therapeutic_change"
    # 2桁分類のうち、両月に数値がある区分だけを、変化の小さい順に並べる（大きいものが上）
    d = (th_pair[th_pair["therapeutic_level"] == 2]
         .dropna(subset=["difference_pp"])
         .sort_values("difference_pp").reset_index(drop=True))
    fig, ax = new_figure(key)
    y = np.arange(len(d))
    # 横棒グラフ：薬効分類ごとの変化（ポイント）
    ax.barh(y, d["difference_pp"], color=GREEN, height=0.7,
            edgecolor="#141414" if CURRENT_MONO else GREEN, linewidth=0.5, zorder=3)
    # 目盛り：薬効分類番号＋分類名（例：13 感覚器官用薬）
    ax.set_yticks(y, [therapeutic_tick_label(c, n)
                      for c, n in zip(d["therapeutic_code"], d["therapeutic_name"])])
    ax.tick_params(axis="y", labelsize=12.5)
    ax.set_ylim(-0.6, len(d) - 0.4)
    ax.set_xlabel("Change (percentage points)")
    # 横軸の右端：棒の右に数値を描けるよう余白をとる
    ax.set_xlim(0, float(np.ceil(d["difference_pp"].max() * 1.2)))
    ax.grid(axis="x", alpha=.3)
    ax.set_axisbelow(True)
    if labeled:
        add_title(fig, key)
        # 各棒の右に数値
        for yi, (n, v) in enumerate(zip(d["therapeutic_name"], d["difference_pp"])):
            put_text(ax, key, fmt_num(v, 2), (v, yi), (5, 0), ha="left", va="center",
                     note=f"{n}の棒の右")
    return fig


def heatmap_matrix(pref):
    """ヒートマップ用の表（行：都道府県、列：月）。行は2024年9月の値が低い順。"""
    heat = pref.pivot(index="prefecture", columns="month", values="ge_share_percent").sort_index(axis=1)
    return heat.loc[heat["2024-09"].sort_values().index]


def draw_pref_heatmap(pref, labeled):
    """都道府県別のGE数量割合の月次推移（ヒートマップ、原稿の補足図1）。"""
    key = "pref_heatmap"
    heat = heatmap_matrix(pref)
    fig, ax = new_figure(key)
    cax = fig.add_axes(FIG_LAYOUT[key]["cbar"])     # カラーバーの位置も固定する
    # 色の範囲はデータの最小値・最大値から決める（数値の決め打ちをしない）
    vmin = float(np.floor(np.nanmin(heat.values)))
    vmax = float(np.ceil(np.nanmax(heat.values)))
    im = ax.imshow(heat.values, aspect="auto", interpolation="nearest", cmap="Greys" if CURRENT_MONO else "inferno",
                   vmin=vmin, vmax=vmax)
    # 縦軸：都道府県名（正式な表記）
    ax.set_yticks(np.arange(len(heat)), [pref_english(p) for p in heat.index], fontsize=FONT_HEATMAP_Y)
    # 横軸：各年の4月に目盛り（「2022年」「4月」の2段。幅が狭いので4月のみ）
    cols = list(heat.columns)
    tick_idx = [i for i, m in enumerate(cols) if m.endswith("-04")]
    ax.set_xticks(tick_idx, [f"{cols[i][:4]}\nApr" for i in tick_idx])
    # 破線：選定療養の導入月の左端
    # Use contrasting underlay so the boundary remains visible on both dark and light cells.
    ax.axvline(cols.index(POLICY) - 0.5, color="white", ls="--", lw=3, zorder=5)
    ax.axvline(cols.index(POLICY) - 0.5, color="#202020", ls="--", lw=1.5, zorder=6)
    cb = fig.colorbar(im, cax=cax)
    cb.set_label("Generic drug use proportion (%)")
    if labeled:
        add_title(fig, key)
        put_text(ax, key, "October 2024: policy introduction", (cols.index(POLICY) - 0.5, -0.5), (0, 6),
                 ha="center", va="bottom", color=ORANGE, annotation_clip=False,
                 note="破線の上（ヒートマップの上端）")
    return fig


def make_four(key, draw_func, *args):
    """Color/monochrome crossed with annotated/clean; the data are unchanged."""
    global BLUE, ORANGE, GREEN, CURRENT_MONO
    files = []
    for variant in FIG_VARIANTS:
        CURRENT_MONO = variant.startswith("mono_")
        BLUE, ORANGE, GREEN = MONO_PALETTE if CURRENT_MONO else COLOR_PALETTE
        labeled = variant.endswith("_annotated")
        fig = draw_func(*args, labeled=labeled)
        files += save_figure(fig, key, variant)
    BLUE, ORANGE, GREEN = COLOR_PALETTE
    CURRENT_MONO = False
    return files

def generate_figures(nat, disp, pref_pair, age_pair, th_pair, pref):
    """論文の全図を、文字あり・文字なしの2種類で作成する。数値はすべて月次CSVから算出する。"""
    set_plot_style()
    for folder in FIG_DIRS.values():
        folder.mkdir(parents=True, exist_ok=True)
    ANNOTATIONS.clear()
    figfiles = []
    # 図番号の順に作る（図1→図6→補足図1）
    figfiles += make_four("national_trend", draw_national_trend, nat)
    figfiles += make_four("pref_scatter", draw_pref_scatter, pref_pair)
    figfiles += make_four("pref_sep_oct", draw_pref_sep_oct, pref_pair)
    figfiles += make_four("pref_sd_trend", draw_pref_sd_trend, disp)
    figfiles += make_four("age_change", draw_age_change, age_pair)
    figfiles += make_four("therapeutic_change", draw_therapeutic_change, th_pair)
    figfiles += make_four("pref_heatmap", draw_pref_heatmap, pref)
    # PowerPointで入力する文字の一覧（文字ありの図に描いた注釈）
    save_csv(pd.DataFrame(ANNOTATIONS), "figure_annotation_texts.csv")
    # Annotation texts are embedded only in *_annotated variants.
    (RESULT_DIR / "FIGURE_VARIANTS_README.txt").write_text(
        "Four output variants per figure: color_annotated, color_clean, mono_annotated, mono_clean.\n"
        "Clean removes figure title and data-point annotations, while retaining essential English\n"
        "axis labels, ticks, prefecture/category names and legend (Fig. 3).\n"
        "Mono uses grayscale colors plus distinct marker shapes/line types where applicable.\n"
        "All variants use the same data and corresponding axes, with PNG (600 dpi) and editable SVG.\n"
        "English therapeutic names are adapted from KEGG BRITE br08301; categories 11, 12, 13, and 33 follow the manuscript wording.\n"
        "The Japanese source classification codes are unchanged.\n", encoding="utf-8")
    # 各図の元データ（図に描いた値そのもの）
    n = nat.sort_values("month")[["month", "ge_share_percent"]].copy()
    n["highlighted"] = n["month"].isin(HIGHLIGHT_MONTHS)
    save_csv(n, "figdata_national_trend.csv")
    save_csv(disp[["month", "sd"]], "figdata_pref_sd_trend.csv")
    # 図3（ドットプロット）：上からの行番号（1＝9月の値が最も低い都道府県）、9月・10月の値、変化
    so = pref_pair.sort_values("before_pct")[["prefecture", "before_pct", "after_pct", "difference_pp"]].copy()
    so.insert(0, "row_from_top", np.arange(1, len(so) + 1))
    so.insert(2, "prefecture_display", so["prefecture"].map(pref_english))
    save_csv(so, "figdata_pref_sep_oct_dotplot.csv")
    sc = pref_pair[["prefecture", "before_pct", "difference_pp"]].copy()
    sc.insert(1, "prefecture_display", sc["prefecture"].map(pref_english))
    sc["labeled_in_figure"] = sc["prefecture"].map(pref_base).isin([pref_base(p) for p in SCATTER_LABEL_PREFS])
    save_csv(sc, "figdata_pref_baseline_vs_change.csv")
    ag = age_pair.sort_values("age_lower")[["age_group", "age_lower", "before_pct", "after_pct", "difference_pp"]].copy()
    ag.insert(1, "label_in_figure", ag["age_group"].map(age_display))
    save_csv(ag, "figdata_age_change.csv")
    t2 = (th_pair[th_pair["therapeutic_level"] == 2].dropna(subset=["difference_pp"])
          .sort_values("difference_pp", ascending=False)
          [["therapeutic_code", "therapeutic_name", "before_pct", "after_pct", "difference_pp"]]).copy()
    # 図6の目盛りに表示した文字（改行は「／」で示す）
    t2.insert(2, "label_in_figure", [therapeutic_tick_label(c, n).replace("\n", " / ")
                                     for c, n in zip(t2["therapeutic_code"], t2["therapeutic_name"])])
    t2.insert(2, "therapeutic_name_en", [therapeutic_english(c, n) for c,n in zip(t2["therapeutic_code"],t2["therapeutic_name"])])
    save_csv(t2, "figdata_therapeutic2_change.csv")
    hm = heatmap_matrix(pref)
    hm.index = [pref_english(p) for p in hm.index]
    hm.index.name = "prefecture"
    save_csv(hm.reset_index(), "figdata_pref_heatmap.csv")
    print("\n[図の出力]", len(figfiles), "files (color/monochrome × annotated/clean)")
    for f in figfiles:
        print("  ", f)
    return figfiles


# =====================================================================
# 本体
# =====================================================================

def parse_args(argv=None):
    """コマンドラインの引数（入力・出力フォルダ）を読む。"""
    parser = argparse.ArgumentParser(
        description="Analyses, tables, and figures for the generic drug volume share study.")
    parser.add_argument("--data-dir", type=Path, default=DATA_DIR,
                        help="folder containing the four monthly CSV files (default: data/processed)")
    parser.add_argument("--output-dir", type=Path, default=RESULT_DIR,
                        help="folder for tables, figures, and QA records (default: results)")
    args, unknown = parser.parse_known_args(argv)
    # Jupyterのセルに貼り付けて実行した場合にカーネルが渡す引数（-f ...）は無視する
    if unknown and "ipykernel" not in sys.modules:
        parser.error("unrecognized arguments: " + " ".join(unknown))
    return args


def main(argv=None):
    global DATA_DIR, RESULT_DIR, FIG_DIRS, SUPP_DIR
    args = parse_args(argv)
    DATA_DIR = args.data_dir.resolve()
    RESULT_DIR = args.output_dir.resolve()
    FIG_DIRS = {v: RESULT_DIR / "figures" / v for v in FIG_VARIANTS}
    SUPP_DIR = RESULT_DIR / "supplementary_tables"
    print('GE数量割合の解析：分割時系列解析（ITS）、表、図の作成')
    print('使用Python:', platform.python_version(),
          '/ pandas:', pd.__version__, '/ numpy:', np.__version__,
          '/ statsmodels:', sm.__version__, '/ matplotlib:', matplotlib.__version__)
    print('入力（解析用CSV）:', display_path(DATA_DIR))
    print('出力（図表・監査表）:', display_path(RESULT_DIR))
    # 入力は 01_build_dataset.py が作成した4つのCSVだけ（元のExcelは読まない）
    if not DATA_DIR.is_dir():
        raise FileNotFoundError(f'解析用CSVのフォルダがありません: {DATA_DIR}\n'
                                '先に scripts/01_build_dataset.py を実行してください。')
    errors = []
    for dataset, fn in INPUT_NAMES.items():
        path = DATA_DIR / fn
        try:
            with path.open('rb') as stream:
                stream.read(4)
        except OSError as exc:
            errors.append(f'{fn}: {type(exc).__name__}: {exc}')
    if errors:
        raise PermissionError('解析用CSVの読込に失敗しました。\n' + '\n'.join(errors))
    print(f'[事前監査 PASS] 解析用CSV {len(INPUT_NAMES)}ファイルが読み込み可能です。')
    RESULT_DIR.mkdir(parents=True, exist_ok=True)
    expected = list(pd.period_range(START, END, freq='M').astype(str))

    # STEP1：入力ファイルの列構造、期間、区分数、指標、元の記載との一致を確認
    audit = []; inputs = {}; registry = []
    for name, fn in INPUT_NAMES.items():
        path = DATA_DIR / fn
        if not path.exists():
            raise FileNotFoundError(f'解析入力がありません: {path}')
        d = pd.read_csv(
            path,
            dtype={
                'month': str,
                'therapeutic_code': str
            },
            encoding='utf-8-sig'
        )

        # 元データの記載を加工せず保持する。
        raw_source = pd.read_csv(
            path,
            usecols=["raw_value"],
            dtype=str,
            keep_default_na=False,
            encoding="utf-8-sig"
        )

        if len(raw_source) != len(d):
            raise RuntimeError(
                f"{fn}: raw_valueの読込行数が一致しません"
            )

        d["raw_value"] = raw_source["raw_value"]
        needed = KEY_COLUMNS[name] + ['ge_share_percent', 'metric', 'raw_value', 'source_file',
                                      'source_table', 'source_sheet', 'source_cell', 'report_month']
        missing_cols = set(needed) - set(d.columns)
        if missing_cols:
            raise ValueError(f'{fn}の必須列がありません:{sorted(missing_cols)}')
        enforce_contract(name, d, expected, audit)
        validate_raw_numbers(d, name)
        inputs[name] = d
        registry.append(dict(dataset=name, file=fn, sha256=sha256_file(path), rows=len(d)))
    save_csv(pd.DataFrame(audit), 'QA_01_input_structure.csv')
    save_csv(pd.DataFrame(registry), 'QA_02_source_CSV_SHA256.csv')
    nat, age, pref, th = (inputs[k] for k in ['national', 'age', 'prefecture', 'therapeutic'])
    # 薬効分類名にふりがなが混入していないか確認
    n_furigana = check_therapeutic_names(th)
    report('STEP1／入力品質とデータの抽出元', pd.DataFrame(audit), 4)

    # STEP2：各月に4種類の表がそろっているか。割合を足したり平均して全国値にしない。
    countrows = []
    for m in expected:
        rec = {'month': m}
        for name, d in inputs.items():
            g = d.loc[d.month == m]
            rec[name + '_rows'] = len(g)
            rec[name + '_valid'] = int(g.ge_share_percent.notna().sum())
            rec[name + '_missing'] = int(g.ge_share_percent.isna().sum())
            rec[name + '_report_files'] = ';'.join(sorted(g.source_file.unique()))
        countrows.append(rec)
    monthlyjoin = pd.DataFrame(countrows)
    if len(monthlyjoin) != len(expected) or monthlyjoin.month.duplicated().any():
        raise ValueError('月×4テーブルのキー結合に異常')
    save_csv(monthlyjoin, 'QA_03_monthly_4table_join.csv')
    report('STEP2／各月に4種類のテーブルが存在するか', monthlyjoin, 5)

    # STEP3：2024年9月と10月を同じ区分で結合し、変化（ポイント）を算出
    age_pair = compare_two_months(age, 'age_group', 'age')
    pref_pair = compare_two_months(pref, 'prefecture', 'prefecture')
    th_pair = compare_two_months(th, 'therapeutic_code', 'therapeutic')
    # 年齢階級：年齢の下限を付けて年齢順に並べる
    age_pair = (age_pair.merge(age[['age_group', 'age_lower']].drop_duplicates(), on='age_group', validate='one_to_one')
                .sort_values('age_lower').reset_index(drop=True))
    # 都道府県：正式な表記と並び順を付けて、北海道から沖縄県の順に並べる
    pref_pair.insert(1, 'prefecture_display', pref_pair['prefecture'].map(pref_display))
    pref_pair['jis_order'] = pref_pair['prefecture'].map(pref_order_key)
    pref_pair = pref_pair.sort_values('jis_order').reset_index(drop=True)
    # 薬効分類：分類名と階層（2桁／3桁）を付ける
    th_pair = (th_pair.merge(th[['therapeutic_code', 'therapeutic_name', 'therapeutic_level']].drop_duplicates('therapeutic_code'),
                             on='therapeutic_code', validate='one_to_one')
               .sort_values('therapeutic_code').reset_index(drop=True))
    # 前月値・当月値・変化幅の表を保存（図の元データにもなる）
    for name, p in [('age', age_pair), ('prefecture', pref_pair), ('therapeutic', th_pair)]:
        save_csv(p, f'table_{name}_2024_09_vs_10.csv')
    selected = nat.loc[nat.month.isin(HIGHLIGHT_MONTHS), ['month', 'ge_share_percent']]
    report('STEP3／全国・制度導入前後および最終月', selected, 5)
    psep = nat.loc[nat.month == '2024-09', 'ge_share_percent'].iloc[0]
    poct = nat.loc[nat.month == '2024-10', 'ge_share_percent'].iloc[0]
    print(f'全国の単純前月差: {poct-psep:+.6f} pt')
    for typ, p in [('年齢階級', age_pair), ('都道府県', pref_pair)]:
        print(f' {typ}：対象={len(p)}、上昇={(p.difference_pp>0).sum()}、横ばい={(p.difference_pp==0).sum()}、低下={(p.difference_pp<0).sum()}')
    # 全国の年別9月→10月の変化（結果3.1）
    sepoct = national_sepoct_by_year(nat)
    save_csv(sepoct, 'table_national_SepOct_by_year.csv')
    report('STEP3／全国の9月→10月の変化（年別）', sepoct, 6)
    # 都道府県：2024年9月の値と9月→10月の変化のPearson相関（結果3.3・図3）
    r_abs = pref_pair['before_pct'].corr(pref_pair['difference_pp'])
    save_csv(pd.DataFrame([dict(n=len(pref_pair), pearson_r_baseline_vs_change=r_abs)]),
             'table_prefecture_baseline_change_corr.csv')
    print(f'都道府県：2024年9月の値と9→10月の変化のPearson r = {r_abs:.3f}')
    # 薬効分類の欠測区分の一覧（結果3.1）
    miss = therapeutic_missing_list(th)
    save_csv(miss, 'table_therapeutic_missing_categories.csv')
    report('STEP3／薬効分類の欠測区分', miss, 10)

    # STEP4：47都道府県の標準偏差・範囲・IQRを月別に算出（各都道府県に等しい重み）
    wide = pref.pivot(index='month', columns='prefecture', values='ge_share_percent').reindex(expected)
    if wide.shape != (len(expected), 47) or wide.isna().any().any():
        raise ValueError('47県×50か月の広域表が完全ではありません')
    mean_pct = wide.mean(axis=1)                       # 47都道府県の単純平均（等しい重み）
    sd = wide.std(axis=1, ddof=1)                      # 標準偏差（n−1で除す）
    disp = pd.DataFrame({'month': wide.index,
        'sd': sd.values,
        'range': (wide.max(axis=1) - wide.min(axis=1)).values,
        # 四分位数は pandas の既定（線形補間）で算出
        'iqr': (wide.quantile(.75, axis=1) - wide.quantile(.25, axis=1)).values,
        'cv': (sd / mean_pct).values,
        # 考察用：非GE割合（100−GE数量割合）に対する相対的なばらつき
        'mean_pct': mean_pct.values,
        'nonGE_mean_pct': (100 - mean_pct).values,
        'cv_nonGE': (sd / (100 - mean_pct)).values})
    save_csv(disp, 'table_prefecture_dispersion_50m.csv')
    report('STEP4／都道府県間の格差指標（SD: ddof=1）',
           disp.loc[disp.month.isin(['2022-04'] + HIGHLIGHT_MONTHS)], 5)

    # STEP5：ITS（回帰式・設計行列・推定係数・診断を保存）と表1
    coef_list = []; model_diag = []
    for label, y, variable, season, lag in [
        ('national_primary_monthFE_HAC3', nat, 'ge_share_percent', True, HAC_LAGS),
        ('national_no_monthFE_HAC3', nat, 'ge_share_percent', False, HAC_LAGS),
        ('national_monthFE_HAC6', nat, 'ge_share_percent', True, 6),
        ('prefecture_SD_monthFE_HAC3', disp, 'sd', True, HAC_LAGS),
        ('prefecture_SD_no_monthFE_HAC3', disp, 'sd', False, HAC_LAGS)]:
        coef, design, diag = fit_its(y, variable, label, season, lag)
        coef_list.append(coef); model_diag.append(diag)
        save_csv(design, f'QA_04_ITS_design_{label}.csv')
        report(f'STEP5／ITS係数 {label}',
               coef[['term', 'estimate', 'ci95_low', 'ci95_high', 'p_value', 'post_slope',
                     'post_slope_ci95_low', 'post_slope_ci95_high']], 5)
    coef_all = pd.concat(coef_list, ignore_index=True)
    save_csv(coef_all, 'table_ITS_national_and_dispersion.csv')
    save_csv(pd.DataFrame(model_diag), 'QA_05_ITS_residual_diagnostics.csv')
    table1, table1_source = make_table1(coef_all)

    # STEP6：層別の探索的ITS（50か月すべてに数値がある区分のみ）
    # 区分間で独立な検定ではないため、BH法で調整したp値は補助情報と位置づける。
    strata = []; excluded = []
    th_names = dict(zip(th['therapeutic_code'], th['therapeutic_name']))
    for name, data, key in [('age', age, 'age_group'), ('prefecture', pref, 'prefecture'),
                            ('therapeutic2', th.loc[th.therapeutic_level == 2], 'therapeutic_code')]:
        for group, g in data.groupby(key):
            # 月数の不足や欠測がある区分は除外し、理由を記録する
            reason = []
            if g.month.nunique() != len(expected):
                reason.append('月数不足')
            if g.ge_share_percent.isna().any():
                reason.append('欠測')
            if reason:
                excluded.append(dict(dataset=name, category=group, reason=';'.join(reason)))
                continue
            co, _, _ = fit_its(g, 'ge_share_percent', f'{name}:{group}', True, HAC_LAGS)
            row = co.loc[co.term == 'post'].iloc[0]
            # 表示用の名前と並び順
            if name == 'age':
                label, order = group, int(g['age_lower'].iloc[0])
            elif name == 'prefecture':
                label, order = pref_display(group), pref_order_key(group)
            else:
                label, order = th_names.get(group, ''), int(group)
            strata.append(dict(dataset=name, category=group, category_label=label, sort_order=order,
                n_obs=int(row.n_obs), level_pp=row.estimate, ci95_low=row.ci95_low,
                ci95_high=row.ci95_high, p_value=row.p_value))
    subgroup = pd.DataFrame(strata)
    if not subgroup.empty:
        # データセット（年齢階級・都道府県・薬効分類）ごとにBH法でp値を調整
        subgroup['p_BH_within_dataset'] = np.nan
        for _, index in subgroup.groupby('dataset').groups.items():
            subgroup.loc[list(index), 'p_BH_within_dataset'] = multipletests(subgroup.loc[list(index), 'p_value'], method='fdr_bh')[1]
        dataset_order = {'age': 0, 'prefecture': 1, 'therapeutic2': 2}
        subgroup = (subgroup.assign(_d=subgroup['dataset'].map(dataset_order))
                    .sort_values(['_d', 'sort_order']).drop(columns='_d').reset_index(drop=True))
    save_csv(subgroup, 'table_subgroup_exploratory_ITS.csv')
    save_csv(pd.DataFrame(excluded, columns=['dataset', 'category', 'reason']), 'QA_06_subgroup_ITS_exclusions.csv')
    report('STEP6／群別ITSの実行件数', subgroup.groupby('dataset', as_index=False).agg(
        n=('category', 'size'),
        positive_levels=('level_pp', lambda x: int((x > 0).sum())),
        ci_above_zero=('ci95_low', lambda x: int((x > 0).sum()))), 5)

    # STEP7：考察用の補足解析（非GE割合の減少率）
    # 要約表は都道府県・年齢階級・薬効2桁分類（数値がある17区分）の3行
    p_red, a_red, t_red, red_summary, red_band = nonge_reduction_tables(pref_pair, age_pair, th_pair)
    report('STEP7／非GE割合の減少率（要約）', red_summary, 5)
    report('STEP7／非GE割合の減少率（年齢の2区分）', red_band, 5)
    report('STEP7／非GE割合の減少率（薬効2桁分類、分類コード順）',
           t_red[["therapeutic_code", "therapeutic_name", "before_pct", "after_pct",
                  "difference_pp", "nonGE_relative_reduction_pct"]], 20)

    # STEP8：結果の本文に記載した数値の補足表（S1～）
    supp_index, supp_tables = make_supplementary_tables(
        inputs, pref_pair, age_pair, th_pair, disp, pd.DataFrame(model_diag),
        subgroup, miss, p_red, a_red, t_red, red_summary, red_band)

    # STEP9：図（文字あり・文字なし）をCSVの値から作成
    figfiles = generate_figures(nat, disp, pref_pair, age_pair, th_pair, pref) if MAKE_FIGURES else []

    # STEP10：論文の記述との照合（外部文献との因果的整合は自動検査できない）
    # 補足表の行数（期待値）：月次の表は50行、都道府県は47行、年齢階級は21行 など
    supp_rows = dict(zip(supp_index["key"], supp_index["n_rows"]))
    supp_expected = {"national_monthly": len(expected), "its_diagnostics": len(TABLE1_ROWS),
                     "prefecture_change": 47, "pref_dispersion": len(expected), "age_change": 21,
                     "therapeutic2_change": 20, "therapeutic3_change": 52,
                     "subgroup_its_age_pref": 21 + 47, "subgroup_its_therapeutic2": 20}
    supp_checks = [dict(check=f'補足表の行数：{k}', value=supp_rows[k], expected=v, pass_check=supp_rows[k] == v)
                   for k, v in supp_expected.items() if k in supp_rows]
    # 欠測の補足表の「合計」行が、薬効分類の欠測セル数と一致するか
    missing_table = next(t for t in supp_tables if t["key"] == "missing")
    missing_total = int(missing_table["formatted"].iloc[-1]["Missing monthly values, n"])
    # 補足表S7の「非GE割合の減少率（%）」の列に、減少率を算出した区分の数だけ値があるか
    s7 = next(t for t in supp_tables if t["key"] == "therapeutic2_change")["formatted"]
    s7_col = "Relative reduction in non-generic proportion (%)"
    n_s7_values = int((s7[s7_col] != "—").sum()) if s7_col in s7.columns else 0
    checks = [
       dict(check='50か月分', value=len(nat), expected=50, pass_check=len(nat) == 50),
       dict(check='年齢階級数', value=age.age_group.nunique(), expected=21, pass_check=age.age_group.nunique() == 21),
       dict(check='都道府県数', value=pref.prefecture.nunique(), expected=47, pass_check=pref.prefecture.nunique() == 47),
       dict(check='薬効区分数', value=th.therapeutic_code.nunique(), expected=72, pass_check=th.therapeutic_code.nunique() == 72),
       dict(check='2024年9-10月に全47県で上昇', value=int((pref_pair.difference_pp > 0).sum()), expected=47, pass_check=bool((pref_pair.difference_pp > 0).all())),
       dict(check='2024年9-10月に全年齢で上昇', value=int((age_pair.difference_pp > 0).sum()), expected=21, pass_check=bool((age_pair.difference_pp > 0).all())),
       dict(check='年齢・県の欠測セル', value=int(age.ge_share_percent.isna().sum() + pref.ge_share_percent.isna().sum()), expected=0,
           pass_check=bool(age.ge_share_percent.notna().all() and pref.ge_share_percent.notna().all())),
       dict(
           check='薬効の欠測セル',
           value=int(
               th.ge_share_percent.isna().sum()
           ),
           expected=int(
               th["raw_value"]
               .map(parse_percent).isna().sum()
           ),
           pass_check=bool(
               th.ge_share_percent.isna().sum()
               == th["raw_value"]
               .map(parse_percent).isna().sum()
           )
       ),
       dict(check='薬効分類名のふりがな混入', value=n_furigana, expected=0, pass_check=n_furigana == 0),
       dict(check='表1の行数', value=len(table1), expected=len(TABLE1_ROWS), pass_check=len(table1) == len(TABLE1_ROWS)),
       dict(check='補足表：欠測セル数の合計', value=missing_total, expected=int(th.ge_share_percent.isna().sum()),
            pass_check=missing_total == int(th.ge_share_percent.isna().sum())),
       dict(check='薬効2桁分類：減少率を算出した区分数', value=len(t_red), expected=17, pass_check=len(t_red) == 17),
       dict(check='補足表S7：非GE割合の減少率の値の数', value=n_s7_values, expected=len(t_red),
            pass_check=n_s7_values == len(t_red)),
    ] + supp_checks
    ch = pd.DataFrame(checks)
    save_csv(ch, 'QA_07_manuscript_consistency_checks.csv')
    if STRICT and not ch.pass_check.all():
        raise RuntimeError('論文草稿の検証で不一致がありました: ' + str(ch[~ch.pass_check]))
    # 実行記録（入力のハッシュ値、設定、ライブラリのバージョン、出力した図）
    manifest = dict(date_utc=datetime.now(timezone.utc).isoformat(),
         script='02_analysis.py',
         input_dir=display_path(DATA_DIR), output_dir=display_path(RESULT_DIR),
         input_sha256=registry, period=[START, END],
         policy=POLICY, HAC_lags=HAC_LAGS,
         figure_formats=list(FIG_FORMATS), figure_dpi=FIG_DPI,
         figure_numbers=FIG_NUMBER, figure_variants=list(FIG_VARIANTS),
         therapeutic_label_source="KEGG BRITE br08301 (JSCC therapeutic classification)",
         n_figure_files=len(figfiles), figure_files=figfiles,
         supplementary_tables=supp_index[["number", "key", "title", "cited_in_results"]].to_dict("records"),
         python=platform.python_version(), pandas=pd.__version__,
         numpy=np.__version__, statsmodels=sm.__version__,
         matplotlib=matplotlib.__version__,
         note='対照系列のない分割時系列解析であり、推定値は因果効果を示さない。GE数量割合の分母には選定療養の対象外の医薬品も含まれる。')
    manifest['source_value_policy'] = 'Source-table dashes indicating zero were converted to 0%. Undefined entries, blank cells, error values, nonfinite values and percentages outside 0–100% were treated as missing.'
    (RESULT_DIR / 'analysis_manifest.json').write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding='utf-8')
    report('【監査完了】最終チェックリスト', ch, 20)
    print('\n[PASS] CSV読込、結合監査、ITS、表1、補足解析、補足表、図の作成まで完了')
    print('出力先:', display_path(RESULT_DIR))
    return dict(input_checks=ch, its=coef_all, table1=table1, supplementary=supp_index, figures=figfiles)


# 【実行入口】コマンドライン、Jupyterの %run、セルへの全文貼り付けのいずれでも実行される。
if __name__ == "__main__":
    RESULTS = main()
