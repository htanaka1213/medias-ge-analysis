# -*- coding: utf-8 -*-
# SPDX-License-Identifier: MIT (license text: README.md)
"""
01_build_dataset.py

厚生労働省「最近の調剤医療費（電算処理分）の動向」の統計表（後半、YYYYMM-2.xlsx）から、
後発医薬品（GE）の使用割合（数量ベース・新指標）の月次データを作成する。

    全国          表Ⅴ-1（シート1）
    年齢階級別    表Ⅵ-3（シート3）
    薬効分類別    表Ⅶ-3（シート5）
    都道府県別    表Ⅷ-2（シート11）

観察期間：2022年4月～2026年5月（50か月）。各診療月は、初めて掲載された号の値を1回だけ採用する。
統計表の記号は凡例に従い、「-」（0）は0%、「・」（算出不能）は欠測とする。
空欄、エラー値、0～100%の範囲外の値も欠測とし、補完は行わない。
元のExcelは読み込むだけで、変更しない。

使い方（リポジトリのルートで実行）：
    python scripts/01_build_dataset.py
    python scripts/01_build_dataset.py --input-dir data/raw --output-dir data/processed

Builds the monthly generic drug volume share datasets (national, age group,
prefecture, and therapeutic category) from the MHLW detailed statistical tables.
See README.md for details.
"""
import argparse
from pathlib import Path
from datetime import datetime, timezone
from collections import Counter, defaultdict
import csv
import hashlib
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

# ========= 設定（必要に応じて変更） =========
# リポジトリのルート（このファイルは scripts/ にある）。Jupyterのセルに貼り付けた場合は作業フォルダ。
REPO_ROOT = Path(__file__).resolve().parents[1] if "__file__" in globals() else Path.cwd()
# 入力：元のExcel（YYYYMM-2.xlsx）を置くフォルダ。読み込みのみで、書き込みは行わない。
INPUT_DIR = REPO_ROOT / "data" / "raw"
# 出力：4つの月次CSVを保存するフォルダ。品質管理（QA）の記録はその中の qa/ に保存する。
OUTPUT_DIR = REPO_ROOT / "data" / "processed"
QA_DIR = OUTPUT_DIR / "qa"
START_MONTH = "2022-04"     # 観察期間の最初の月
END_MONTH = "2026-05"       # 観察期間の最後の月
STRICT = True               # True：不足月、照合不一致、重要な形式変更があれば最後に停止
QA_TOLERANCE_PP = 0.005     # 表間の総数照合の許容差（パーセントポイント）
# セル抜取検査の対象号。全国表・年齢・薬効・都道府県から2セルずつ再読込する。
SPOTCHECK_REPORTS = ("202207-2.xlsx", "202409-2.xlsx",
                     "202410-2.xlsx", "202605-2.xlsx")
# ===========================================

# Excel（xlsx）の内部XMLで使われる名前空間。タグ名の照合に使う。
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
TAG = lambda name: "{" + NS + "}" + name
# 「令和○年度」「平成○年度」の見出しを読み取るための正規表現
YEAR_MARK = re.compile(r"(?:令和\s*([元一二三四五六七八九]|\d+)年度|平成\s*(\d+)年度)")
# 「4月」「10月」などの月見出しを読み取るための正規表現
RE_MONTH = re.compile(r"\s*(\d{1,2})月")
# 対象ファイル名（例：202410-2.xlsx）の形式
RE_REPORT = re.compile(r"^(20\d{2})(0[1-9]|1[0-2])-2\.xlsx$")
# ふりがな混入の疑い：分類名の末尾にカタカナが2文字以上続く（例：生薬ショウヤク）
# ※ 薬効分類・都道府県・年齢階級の正式名称は、カタカナ2文字以上では終わらない
FURIGANA_TAIL = re.compile(r"[ァ-ヶー]{2,}$")
# 各データセットの（シート番号, 表番号）
TABLES = {
    "national": (1, "Ⅴ-1"),
    "age": (3, "Ⅵ-3"),
    "prefecture": (11, "Ⅷ-2"),
    "therapeutic": (5, "Ⅶ-3"),
}
# 出力する4つの月次CSVのファイル名
OUTPUT_NAMES = {
    "national": "national_monthly.csv",
    "age": "age_monthly.csv",
    "prefecture": "prefecture_monthly.csv",
    "therapeutic": "therapeutic_monthly.csv",
}


# 【処理の目的】パスを表示・記録する際、リポジトリ内のパスは相対パスにする。
def display_path(path):
    """リポジトリ内のパスは相対パスで表示・記録する（個人の環境のパスを記録に残さない）。"""
    path = Path(path).resolve()
    try:
        return path.relative_to(REPO_ROOT.resolve()).as_posix()
    except ValueError:
        return str(path)


# 【処理の目的】出力先が原本（元Excel）のフォルダでないことを、書き込み前に確認する。
def check_output_dir_safe():
    out = OUTPUT_DIR.resolve()
    src = INPUT_DIR.resolve()
    # 出力先が原本フォルダそのもの、または原本フォルダの中なら停止
    if out == src or src in out.parents:
        raise RuntimeError(f"出力先が原本のフォルダです（上書き防止のため停止）：{out}")
    print("[出力先の確認 PASS] 原本のフォルダとは別のフォルダです：", display_path(out))


# 【処理の目的】Excel列記号(A, Z, AA...)を列番号に変換し、年度見出しの境界を比較する。
def col_number(name):
    v = 0
    for c in name:
        v = v * 26 + ord(c) - ord("A") + 1
    return v


# 【処理の目的】開始月から終了月までの年月を列挙する。途中の年月欠損の発見に使用。
def iter_months(start, end):
    y, m = map(int, start.split("-"))
    ey, em = map(int, end.split("-"))
    while (y, m) <= (ey, em):
        yield f"{y:04d}-{m:02d}"
        m += 1
        if m > 12:
            m = 1
            y += 1


# 【処理の目的】令和/平成の年度見出しを西暦の年度開始年に変換する（例：令和6年度→2024）。
def year_from_header(s):
    s = str(s or "").replace(" ", "").replace("　", "")
    m = YEAR_MARK.search(s)
    if not m:
        return None
    if m.group(1):
        # 令和：漢数字（元・一～九）または算用数字に対応
        jp = {"元": 1, "一": 1, "二": 2, "三": 3, "四": 4,
              "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
        n = jp.get(m.group(1), None)
        n = n if n is not None else int(m.group(1))
        return 2018 + n
    # 平成
    return 1988 + int(m.group(2))


# 【処理の目的】原Excelに変更がないか再現性を確認するためSHA-256を計算する。
def sha256_file(path):
    dig = hashlib.sha256()
    with path.open("rb") as f:
        # 大きなファイルでもメモリを使いすぎないよう、1MBずつ読む
        for part in iter(lambda: f.read(1024 * 1024), b""):
            dig.update(part)
    return dig.hexdigest()


# 【処理の目的】xlsx内の文字列辞書を読む。ふりがな（rPh）は除外する。元のExcelは編集しない。
def shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    with z.open("xl/sharedStrings.xml") as f:
        root = ET.parse(f).getroot()
    out = []
    # 文字列1つ（<si>）ごとに、本文の文字だけをつなげる
    for si in root.iter(TAG("si")):
        parts = []
        t = si.find(TAG("t"))                 # 書式なしの文字列（<si>の直下の<t>）
        if t is not None:
            parts.append(t.text or "")
        for r in si.findall(TAG("r")):        # 書式付きの文字列（<r>の中の<t>）
            rt = r.find(TAG("t"))
            if rt is not None:
                parts.append(rt.text or "")
        # ※ ふりがなは<rPh>の中の<t>に入っているため、ここでは読まない
        out.append("".join(parts))
    return out


# 【処理の目的】元ExcelのワークシートXMLを読み、値を元の行・列に紐づけて返す。
def read_sheet_rows(z, sheet_no, sstrings, max_row):
    """XLSX内のXMLを直接読む。巨大な過去年度列を含むため行番号で打ち切る。"""
    path = f"xl/worksheets/sheet{sheet_no}.xml"
    if path not in z.namelist():
        raise ValueError(f"必要なworksheetがありません：{path}")
    rows = {}
    with z.open(path) as stream:
        # 1行ずつ読み、必要な行（max_rowまで）を超えたら打ち切る
        for _, el in ET.iterparse(stream, events=("end",)):
            if el.tag != TAG("row"):
                continue
            row_num = int(el.attrib.get("r", "0"))
            if row_num > max_row:
                el.clear()
                break
            row = {}
            for cell in el.findall(TAG("c")):
                # セル番地（例：G8）から列記号（G）を取り出す
                addr = cell.attrib.get("r", "")
                m = re.match(r"([A-Z]+)", addr)
                if not m:
                    continue
                col = m.group(1)
                val = cell.find(TAG("v"))
                celltype = cell.attrib.get("t", "")
                if val is not None and val.text is not None:
                    # t="s" は文字列辞書の番号なので、辞書から文字列を取り出す
                    if celltype == "s":
                        value = sstrings[int(val.text)]
                    else:
                        value = val.text
                else:
                    # セル内に直接書かれた文字列（inlineStr）
                    inline = cell.find(TAG("is"))
                    if inline is None:
                        continue
                    value = "".join(t.text or "" for t in inline.iter(TAG("t")))
                if value != "":
                    row[col] = str(value)
            if row:
                rows[row_num] = row
            el.clear()
    return rows


# 【処理の目的】年度見出しと「4月～3月」の月列を組み合わせ、診療月→Excel列の対応を得る。
def get_fiscal_month_columns(rows, report_yyyymm, header_row=5, month_row=7):
    """年月は表の「年度」見出しと「4月～3月」の列から復元する。"""
    year = int(report_yyyymm[:4]); month = int(report_yyyymm[4:])
    # 号の年月から年度を求める（1～3月は前年度）
    fy = year if month >= 4 else year - 1
    # 最新年度の見出し列を探す（1つだけ見つかることを確認）
    heads = [(col_number(col), col) for col, text in rows[header_row].items()
             if year_from_header(text) == fy]
    if len(heads) != 1:
        raise ValueError(f"{report_yyyymm}: 最新年度（FY{fy}）の見出しが一意でない: {heads}")
    fy_anchor = heads[0][0]
    # 次の年度見出しの列（あれば）までを、最新年度の範囲とする
    next_fy_anchors = [col_number(col) for col, text in rows[header_row].items()
                       if year_from_header(text) is not None and col_number(col) > fy_anchor]
    limit = min(next_fy_anchors) if next_fy_anchors else 99999
    result = {}
    for col, text in rows[month_row].items():
        no = col_number(col)
        if no <= fy_anchor or no >= limit:
            continue
        m = RE_MONTH.match(text)
        if not m:
            continue
        mo = int(m.group(1))
        if not 1 <= mo <= 12:
            continue
        # 4～12月は年度開始年、1～3月は翌年
        yy = fy if mo >= 4 else fy + 1
        date = f"{yy:04d}-{mo:02d}"
        # 号の年月以前で、観察期間内の月だけを採用する
        if date <= f"{year:04d}-{month:02d}" and date >= START_MONTH and date <= END_MONTH:
            if date in result:
                raise ValueError(f"月列が重複: {date}")
            result[date] = col
    if not result:
        raise ValueError(f"{report_yyyymm}: 月次データ列を特定できません")
    return result


# 【処理の目的】同じシートの複数統計表から「新指標・数量ベース」の表の開始行を特定する。
def table_start(rows, table_no):
    """同じシート下段にある数量ベース表を、表番号で同定する。"""
    expr = "【表" + table_no + "】"
    found = [num for num, row in rows.items()
             if expr in "".join(row.get(c, "") for c in ("D", "E", "F", "G"))]
    if not found:
        raise ValueError(f"{table_no} の見出しが存在しません")
    # 注記内に表番号が再掲される場合もあるため、最初の表題を採用
    title = "".join(rows[found[0]].values())
    # 表題に「数量ベース」（Ⅴ-1以外は「新指標」も）が含まれることを確認
    if "数量ベース" not in title or (table_no != "Ⅴ-1" and "新指標" not in title):
        raise ValueError(f"{table_no} の見出しが数量ベース・新指標でない: {title[:100]}")
    return found[0]


# ============================================================
# 元統計表の表記規則と数値化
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


# 【処理の目的】都道府県や年齢ラベルの空白（全角・半角）を取り除いて標準化する。
def clean(s):
    return re.sub(r"[\s\u3000]+", "", str(s or ""))


# 【処理の目的】年齢区分名（例：5歳以上10歳未満）を下限・上限と表示名（5-9歳）に分解する。
def age_range(label):
    s = clean(label)
    m = re.match(r"(\d+)歳以上(?:([0-9]+)歳未満)?", s)
    if not m:
        return None
    lower = int(m.group(1))
    upper = int(m.group(2)) if m.group(2) else None
    return lower, upper, (f"{lower}-{upper-1}歳" if upper else f"{lower}歳以上")


# 【処理の目的】ふりがな混入が疑われる分類名かどうかを判定する（末尾にカタカナの読み）。
def looks_like_furigana(label):
    return bool(FURIGANA_TAIL.search(str(label or "")))


# 【処理の目的】数値と同時に元Excel、表、シート、セル番地を記録した1行を作る。
def month_row(date, val, report_yyyymm, input_path, sheetno, source_row, source_col, table_no):
    return dict(month=date, ge_share_percent=val,
                metric="GE数量割合_新指標", unit="percent",
                source_file=input_path.name, source_sheet=f"sheet{sheetno}",
                source_table=table_no, source_cell=f"{source_col}{source_row}",
                report_month=f"{report_yyyymm[:4]}-{report_yyyymm[4:]}")


# 【処理の目的】1つの号（Excel）から4表を抽出する。各表の総数は同じ号の全国表と照合する。
def extract_one_file(path, eligible_months, cross_total_audit=None):
    report = path.name[:6]
    allrecords = {key: [] for key in OUTPUT_NAMES}
    totals = defaultdict(dict)
    with zipfile.ZipFile(path) as z:
        # 文字列辞書（ふりがな除外済み）と、必要な4シートを読む
        strings = shared_strings(z)
        sheets = {
            1: read_sheet_rows(z, 1, strings, 20),
            3: read_sheet_rows(z, 3, strings, 65),
            5: read_sheet_rows(z, 5, strings, 175),
            11: read_sheet_rows(z, 11, strings, 65),
        }
        for sh, table, key in [(1, "Ⅴ-1", "national"), (3, "Ⅵ-3", "age"),
                               (5, "Ⅶ-3", "therapeutic"), (11, "Ⅷ-2", "prefecture")]:
            rows = sheets[sh]
            # 表の開始行を表番号と表題で特定
            first = table_start(rows, table)
            # 月見出しの行：全国表・都道府県表は7行目、年齢・薬効は表の開始行の4行下
            hdr7 = 7 if sh in (1, 11) else (first + 4)
            monthcols = get_fiscal_month_columns(rows, report, header_row=5, month_row=hdr7)
            # まだ採用していない月（この号で新しく採用する月）だけに絞る
            monthcols = {date: col for date, col in monthcols.items() if date in eligible_months}
            if not monthcols:
                raise ValueError(f"{path.name}: 新規公開月のデータ列がありません。{eligible_months}")
            ndata = 0
            for ri in sorted(rows):
                # 表の開始行から5行目以降がデータ行（その前は見出し）
                if ri < first + 5:
                    continue
                row = rows[ri]
                # 次の表や脚注に達したら停止
                if "【表" in "".join(row.get(c, "") for c in ("D", "E", "F")):
                    break
                if str(row.get("E", "")).lstrip().startswith(("注", "※")):
                    break
                if sh == 1:
                    # 全国表は8行目（新指標・数量ベース）だけを使う
                    if ri != 8:
                        continue
                    if "新指標" not in row.get("G", "") or "数量ベース" not in row.get("G", ""):
                        raise ValueError(f"{path.name}: 表Ⅴ-1 の8行目が新指標数量でない")
                    category = "national"
                elif sh == 3:
                    if ri == first + 5:  # 総数の行（全国表との照合に使う）
                        category = "total"
                    else:
                        ag = age_range(row.get("G", ""))
                        if ag is None:
                            continue
                        category = "age"
                elif sh == 5:
                    if ri == first + 5:  # 総数の行（全国表との照合に使う）
                        category = "total"
                    else:
                        # 2桁コードはG列、3桁コードはH列にある
                        code = row.get("G", "") if re.fullmatch(r"\d{2}", row.get("G", "")) else row.get("H", "")
                        if not re.fullmatch(r"\d{2,3}", str(code)):
                            continue
                        category = "therapeutic"
                else:
                    # 都道府県表：F列が都道府県名。「全国」の行は総数として照合に使う
                    if not row.get("F"):
                        continue
                    pref = clean(row["F"])
                    category = "total" if pref == "全国" else "prefecture"
                for date, col in monthcols.items():
                    val = parse_percent(row.get(col))
                    if val is None:
                        if category not in ("total", "national"):
                            # 欠測もCSVに残して監査できるようにする（値は空欄、元の記載はraw_value）
                            base = month_row(date, "", report, path, sh, ri, col, table)
                            base["raw_value"] = row.get(col, "")
                            if category == "age":
                                base.update(age_group=ag[2], age_lower=ag[0],
                                            age_upper_exclusive=ag[1] if ag[1] is not None else "")
                            elif category == "prefecture":
                                base["prefecture"] = pref
                            elif category == "therapeutic":
                                base.update(therapeutic_code=str(code),
                                            therapeutic_name=row.get("H", "") if len(str(code)) == 2 else row.get("I", ""),
                                            therapeutic_level=len(str(code)))
                            allrecords[key].append(base)
                        continue
                    if category == "total":
                        # 総数は出力せず、全国表との照合用に保持する
                        totals[key][date] = val
                        continue
                    rec = month_row(date, val, report, path, sh, ri, col, table)
                    rec["raw_value"] = row.get(col, "")
                    if category == "age":
                        rec.update(age_group=ag[2], age_lower=ag[0],
                                   age_upper_exclusive=ag[1] if ag[1] is not None else "")
                    elif category == "prefecture":
                        rec["prefecture"] = pref
                    elif category == "therapeutic":
                        # 分類名：2桁分類はH列、3桁分類はI列
                        rec.update(therapeutic_code=str(code),
                                   therapeutic_name=row.get("H", "") if len(str(code)) == 2 else row.get("I", ""),
                                   therapeutic_level=len(str(code)))
                    allrecords[key].append(rec)
                    ndata += 1
            # 全国値は、採用する月の数と同じ数だけ抽出されているはず
            if key == "national" and ndata != len(monthcols):
                raise ValueError(f"{path.name}: 全国値が月次列数と不一致: {ndata}/{len(monthcols)}")
            print(f"   {table} ({key}) | 月={len(monthcols):2d} | 有効データセル={ndata:4d}")
        # 同じ号の中で、年齢・都道府県・薬効の各表の総数と全国表の値を照合する
        by_date = {r["month"]: r["ge_share_percent"] for r in allrecords["national"]}
        for key in ("age", "prefecture", "therapeutic"):
            for date, national_val in by_date.items():
                v = totals[key].get(date)
                if cross_total_audit is not None:
                    cross_total_audit.append(dict(source_file=path.name, month=date,
                        compared_table=key, national_percent=national_val,
                        table_total_percent=v if v is not None else "",
                        difference_pp=(v - national_val) if v is not None else "",
                        within_tolerance=(v is not None and abs(v - national_val) <= QA_TOLERANCE_PP),
                        allowable_difference_pp=QA_TOLERANCE_PP))
                if v is None or abs(v - national_val) > QA_TOLERANCE_PP:
                    raise ValueError(f"{path.name} {date}: {key}表の総数 {v} != 全国 {national_val}")
    return allrecords


# 【処理の目的】月×分類の一意キーを定義する。重複・誤結合を検出する。
def record_key(rec, category):
    if category == "national":
        return (rec["month"],)
    if category == "age":
        return rec["month"], rec["age_lower"]
    if category == "prefecture":
        return rec["month"], rec["prefecture"]
    return rec["month"], rec["therapeutic_code"]


# 【処理の目的】Excelで開けるUTF-8(BOM付き)CSVに出力する。
def write_csv(path, rows, columns):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


# 【処理の目的】元の記載（数値・記号・空欄）を分類・集計し、元Excelのセルを全件読み直して照合する。
def source_value_audit(combined, issues):
    """
    全データセットについて元データの表記、欠測、
    ゼロ値、分類別・月別の完全性および出典を検証する。
    """
    qa_dir = QA_DIR
    qa_dir.mkdir(parents=True, exist_ok=True)

    details = []
    by_source = defaultdict(list)

    for dataset, records in combined.items():
        for r in records.values():

            key = record_key(r, dataset)

            category = (
                str(key[1])
                if len(key) > 1
                else "Total"
            )

            label = r.get(
                "therapeutic_name",
                r.get(
                    "age_group",
                    r.get("prefecture", "Total")
                )
            )

            raw = raw_text(r.get("raw_value"))
            normalized = parse_percent(raw)

            item = dict(
                dataset=dataset,
                month=r["month"],
                category_code=category,
                category_label=label,
                category_level=r.get("therapeutic_level", ""),
                raw_value=raw,
                source_value_type=source_value_kind(raw),
                ge_share_percent=r["ge_share_percent"],
                expected_percent=(
                    "" if normalized is None else normalized
                ),
                source_file=r["source_file"],
                source_sheet=r["source_sheet"],
                source_table=r["source_table"],
                source_cell=r["source_cell"],
                report_month=r["report_month"]
            )

            details.append(item)

            by_source[
                (r["source_file"], r["source_sheet"])
            ].append(item)

    details.sort(
        key=lambda r: (
            r["dataset"],
            r["category_code"],
            r["month"]
        )
    )

    def summarize(rows):
        c = Counter(
            r["source_value_type"] for r in rows
        )

        n_missing = sum(
            r["ge_share_percent"] == ""
            for r in rows
        )

        return dict(
            n_total=len(rows),
            n_valid=len(rows) - n_missing,
            n_missing=n_missing,
            n_zero=c["symbol_zero"] + c["numeric_zero"],
            n_symbol_zero=c["symbol_zero"],
            n_numeric_zero=c["numeric_zero"],
            n_numeric_nonzero=c["numeric_nonzero"],
            n_undefined_missing=c["undefined_missing"],
            n_blank_missing=c["blank_missing"],
            n_error_missing=c["error_missing"],
            n_nonfinite_missing=c["nonfinite_missing"],
            n_out_of_range_missing=c["out_of_range_missing"],
            n_other_invalid_missing=c["other_invalid_missing"]
        )

    def export(filename, rows, columns=None):
        if columns is None:
            if not rows:
                raise RuntimeError(
                    f"監査データが空です: {filename}"
                )
            columns = list(rows[0])

        write_csv(
            qa_dir / filename,
            rows,
            columns
        )

    # --------------------------------------------------------
    # (1) データセット別の記号・欠測・ゼロ値集計
    # --------------------------------------------------------

    summary = []

    for name in combined:
        rows = [
            r for r in details
            if r["dataset"] == name
        ]

        summary.append(
            dict(dataset=name, **summarize(rows))
        )

    summary.append(
        dict(dataset="ALL", **summarize(details))
    )

    export(
        "QA_07_source_value_summary.csv",
        summary
    )

    # --------------------------------------------------------
    # (2) 全セルの元データと変換後の数値
    # --------------------------------------------------------

    export(
        "QA_08_source_value_details.csv",
        details
    )

    # --------------------------------------------------------
    # (3) 分類別データ完全性
    # --------------------------------------------------------

    grouped = defaultdict(list)

    for r in details:
        grouped[
            (r["dataset"], r["category_code"])
        ].append(r)

    categories = []

    for (dataset, code), rows in sorted(grouped.items()):

        categories.append(dict(
            dataset=dataset,
            category_code=code,
            category_label=rows[0]["category_label"],
            category_level=rows[0]["category_level"],
            **summarize(rows),
            missing_months=";".join(
                r["month"] for r in rows
                if r["ge_share_percent"] == ""
            ),
            symbol_zero_months=";".join(
                r["month"] for r in rows
                if r["source_value_type"] == "symbol_zero"
            )
        ))

    export(
        "QA_09_category_data_completeness.csv",
        categories
    )

    # --------------------------------------------------------
    # (4) 月別データ完全性
    # --------------------------------------------------------

    monthly_groups = defaultdict(list)

    for r in details:
        monthly_groups[
            (r["dataset"], r["month"])
        ].append(r)

    monthly = [
        dict(
            dataset=key[0],
            month=key[1],
            **summarize(rows)
        )
        for key, rows in sorted(monthly_groups.items())
    ]

    export(
        "QA_10_monthly_data_completeness.csv",
        monthly
    )

    # --------------------------------------------------------
    # (5) 制度導入前後の全分類の元データ
    # --------------------------------------------------------

    intervention = [
        r for r in details
        if r["month"] in ("2024-09", "2024-10")
    ]

    export(
        "QA_11_intervention_month_values.csv",
        intervention
    )

    # --------------------------------------------------------
    # (6) 元Excelセルの全件再読込・照合
    # --------------------------------------------------------

    verification = []

    for (filename, sheet), rows in sorted(by_source.items()):

        sheet_no = int(sheet.removeprefix("sheet"))

        addresses = []

        for r in rows:
            match = re.fullmatch(
                r"([A-Z]+)([0-9]+)",
                r["source_cell"]
            )

            if match is None:
                raise ValueError(
                    f"不正なセル番地: {r['source_cell']}"
                )

            addresses.append(
                (match.group(1), int(match.group(2)))
            )

        with zipfile.ZipFile(INPUT_DIR / filename) as z:

            strings = shared_strings(z)

            source_rows = read_sheet_rows(
                z,
                sheet_no,
                strings,
                max(row for col, row in addresses)
            )

        for r, (col, row) in zip(rows, addresses):

            actual_raw = raw_text(
                source_rows.get(row, {}).get(col, "")
            )

            expected = parse_percent(actual_raw)

            observed = (
                None
                if r["ge_share_percent"] == ""
                else float(r["ge_share_percent"])
            )

            raw_match = actual_raw == r["raw_value"]

            numeric_match = (
                expected is None and observed is None
            ) or (
                expected is not None
                and observed is not None
                and math.isclose(
                    expected,
                    observed,
                    rel_tol=0,
                    abs_tol=1e-9
                )
            )

            verification.append(dict(
                dataset=r["dataset"],
                month=r["month"],
                category_code=r["category_code"],
                category_label=r["category_label"],
                source_file=filename,
                source_sheet=sheet,
                source_table=r["source_table"],
                source_cell=r["source_cell"],
                source_raw_value=actual_raw,
                recorded_raw_value=r["raw_value"],
                expected_percent=(
                    "" if expected is None else expected
                ),
                recorded_percent=r["ge_share_percent"],
                exact_raw_match=raw_match,
                normalized_value_match=numeric_match,
                pass_check=raw_match and numeric_match
            ))

    export(
        "QA_12_source_cell_verification.csv",
        verification
    )

    failures = sum(
        not r["pass_check"]
        for r in verification
    )

    if failures:
        issues.append(
            f"元Excelセルの全件照合不一致: {failures}件"
        )

    if len(verification) != len(details):
        issues.append(
            "元Excelセルの照合件数が一致しません。"
        )

    # --------------------------------------------------------
    # (7) 元の記号・文字列ごとの件数
    # --------------------------------------------------------

    raw_counts = Counter()

    for r in details:
        kind = r["source_value_type"]

        if kind not in ("numeric_zero", "numeric_nonzero"):
            raw_counts[
                (
                    r["dataset"],
                    kind,
                    r["raw_value"]
                )
            ] += 1

    raw_frequency = [
        dict(
            dataset=dataset,
            source_value_type=kind,
            raw_value=raw,
            count=count
        )
        for (dataset, kind, raw), count
        in sorted(raw_counts.items())
    ]

    export(
        "QA_13_source_symbol_frequency.csv",
        raw_frequency,
        [
            "dataset",
            "source_value_type",
            "raw_value",
            "count"
        ]
    )

    # --------------------------------------------------------
    # (8) 品質管理結果の要約
    # --------------------------------------------------------

    print("\n" + "=" * 75)
    print("【元データの表記および欠測値に関する品質管理】")
    print("=" * 75)

    for r in summary:
        print(
            f"{r['dataset']:12s}",
            f"全セル={r['n_total']:5d}",
            f"有効値={r['n_valid']:5d}",
            f"記号による0={r['n_symbol_zero']:4d}",
            f"欠測={r['n_missing']:4d}"
        )

    print(
        "元Excelセル照合:",
        len(verification),
        "件／不一致:",
        failures,
        "件"
    )

    print("監査出力先:", display_path(qa_dir))

    return dict(
        n_source_cells=len(verification),
        n_failures=failures,
        source_value_summary=summary
    )


# 【処理の目的】コマンドラインの引数（入力・出力フォルダ）を読む。
def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Build monthly generic drug volume share datasets from the MHLW Excel tables.")
    parser.add_argument("--input-dir", type=Path, default=INPUT_DIR,
                        help="folder containing the source files YYYYMM-2.xlsx (default: data/raw)")
    parser.add_argument("--output-dir", type=Path, default=OUTPUT_DIR,
                        help="folder for the four monthly CSV files (default: data/processed)")
    args, unknown = parser.parse_known_args(argv)
    # Jupyterのセルに貼り付けて実行した場合にカーネルが渡す引数（-f ...）は無視する
    if unknown and "ipykernel" not in sys.modules:
        parser.error("unrecognized arguments: " + " ".join(unknown))
    return args


# 【処理の目的】全ファイル→4表を統合し、欠測・重複・総数一致を点検して保存する。
def main(argv=None):
    global INPUT_DIR, OUTPUT_DIR, QA_DIR
    args = parse_args(argv)
    INPUT_DIR = args.input_dir.resolve()
    OUTPUT_DIR = args.output_dir.resolve()
    QA_DIR = OUTPUT_DIR / "qa"
    print("=" * 74)
    print("後発医薬品（GE）数量割合の月次データの作成（全国・年齢階級別・都道府県別・薬効分類別）")
    print("Python:", sys.version.split()[0])
    print("入力:", display_path(INPUT_DIR))
    print("出力:", display_path(OUTPUT_DIR))
    # 【安全装置】書き込みの前に、出力先が原本のフォルダでないことを確認
    check_output_dir_safe()
    if not INPUT_DIR.is_dir():
        raise FileNotFoundError(f"入力フォルダがありません: {INPUT_DIR}\n"
                                "data/raw/README.md の手順で元のExcelを配置してください。")
    # 対象ファイル（例：202207-2.xlsx）を名前順に並べる
    # 例：202207号には2022年4～7月が含まれる。ファイル名の年月＝データ月ではない。
    files = sorted(f for f in INPUT_DIR.glob("*-2.xlsx") if RE_REPORT.fullmatch(f.name))
    print(f"Excel検出：{len(files)} ファイル")
    print("範囲：", START_MONTH, "～", END_MONTH)
    if not files:
        raise FileNotFoundError(f"{INPUT_DIR} に *-2.xlsx が見つかりません。"
                                "data/raw/README.md の手順で元のExcelを配置してください。")
    # 【監査】Excel原本の読込可否を本処理前に全件確認する。
    # ファイルの権限、クラウド同期（オンライン専用ファイル）、他のアプリによるロックなどで
    # 読めない場合は、該当する元ファイルだけを表示して停止する。
    print("\n[事前監査] 元Excelの読込権限とZIP形式を検査します")
    failed = []
    for src in files:
        try:
            with src.open("rb") as fh:
                magic = fh.read(4)
            # xlsxはZIP形式なので、先頭4バイトが PK\x03\x04 のはず
            if magic != b"PK\x03\x04":
                failed.append(f"{src.name}: XLSXのZIPヘッダが不正")
        except OSError as exc:
            failed.append(f"{src}: {type(exc).__name__}: {exc}")
    print(f"[事前監査] 検査={len(files)}、読込不可/形式不正={len(failed)}")
    if failed:
        for item in failed:
            print("  [NG]", item)
        raise PermissionError("原本を読めません。ファイルの権限、クラウド同期の状態（端末に保存済みか）、\n"
                              "Excelなど他のアプリによるロックを確認してください。")
    print("[事前監査 PASS] 全ExcelをPythonからバイナリとして開けます")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    QA_DIR.mkdir(parents=True, exist_ok=True)
    combined = {name: {} for name in OUTPUT_NAMES}   # 4表それぞれの「キー→1行」
    input_registry = []                               # 入力ファイルのハッシュ値
    duplicate_conflicts = []                          # 同じキーで値が異なった記録（安全確認用）
    processed_months = set()                          # すでに採用した診療月
    # 監査ログ：Excel→月次レコード→4表の作成・結合過程を追跡する。
    qa_source_tables = []
    qa_month_sources = []
    qa_total_check = []
    qa_raw_mismatch = []
    for n, path in enumerate(files, 1):
        report_month = path.name[:4] + "-" + path.name[4:6]
        # 二重採用の防止：既に別の号から採用した月は対象外とする。
        # 各号には当該年度の既公表月も再掲されるが、各診療月は「初めて掲載された号」の値を1回だけ採用する。
        eligible = {m for m in iter_months(START_MONTH, END_MONTH)
                    if m <= report_month and m not in processed_months}
        if not eligible:
            print(f"\n[{n:02d}/{len(files):02d}] {path.name}: 新規対象月なし、スキップ")
            continue
        print(f"\n[{n:02d}/{len(files):02d}] {path.name}: 新規月 = {sorted(eligible)}")
        # 4表を同じ月集合で抽出し、各表の総数と全国値を同一号内で照合する。
        recordsets = extract_one_file(path, eligible, cross_total_audit=qa_total_check)
        actual_new_months = {r["month"] for r in recordsets["national"]}
        if not actual_new_months:
            raise RuntimeError(f"{path.name}: 全国値が抽出されませんでした")
        # ファイル名から推測した月ではなく、実際に抽出できた月を「採用済み」に登録する。
        processed_months.update(actual_new_months)
        print("  [JOIN確認] 実際の採用月:", ", ".join(sorted(actual_new_months)))
        for dataset, rr in recordsets.items():
            # 同じ号の中で、月×分類のキーが重複していないか確認
            seenkeys = [record_key(r, dataset) for r in rr]
            if len(seenkeys) != len(set(seenkeys)):
                raise RuntimeError(f"{path.name} {dataset}: 同一号内の月×分類キーが重複しています")
            # 月ごとの採用元（どの号から何区分採用したか）を記録
            for mo in sorted(actual_new_months):
                rows_here = [r for r in rr if r["month"] == mo]
                missing = sum(r["ge_share_percent"] == "" for r in rows_here)
                qa_month_sources.append(dict(month=mo, dataset=dataset,
                   source_file=path.name, source_table=TABLES[dataset][1],
                   n_categories=len(rows_here), n_missing=missing,
                   n_valid=len(rows_here) - missing,
                   n_unique_keys=len({record_key(r, dataset) for r in rows_here})))
            qa_source_tables.append(dict(source_file=path.name, dataset=dataset,
                n_extracted_rows=len(rr), n_months=len({r['month'] for r in rr}),
                n_valid=sum(r['ge_share_percent'] != '' for r in rr),
                n_missing=sum(r['ge_share_percent'] == '' for r in rr),
                n_unique_keys=len(set(seenkeys))))
            # 抽出した数値と、元セルの記載（raw_value）を再数値化した値が一致するか確認
            for r in rr:
                raw = parse_percent(r.get('raw_value'))
                numeric = r['ge_share_percent']
                if ((numeric == '') != (raw is None)) or (numeric != '' and raw is not None and abs(raw - float(numeric)) > 1e-9):
                    qa_raw_mismatch.append(dict(dataset=dataset, month=r['month'],
                        source_file=path.name, source_cell=r['source_cell'],
                        csv_value=numeric, raw_value=r.get('raw_value', '')))
            print(f"  [JOIN {dataset:11s}] レコード={len(rr):5d}、一意キー={len(set(seenkeys)):5d}、欠測={sum(r['ge_share_percent']=='' for r in rr):4d}")
        # 入力ファイルのハッシュ値を記録（同じ原本を使ったことを後で確認できる）
        input_registry.append(dict(filename=path.name, sha256=sha256_file(path),
                                   size_bytes=path.stat().st_size))
        # 4表の統合
        for name, records in recordsets.items():
            for rec in records:
                key = record_key(rec, name)
                if key in combined[name]:
                    # 【安全確認】採用済みの月は eligible から除いているため、通常ここには来ない。
                    # もし来た場合は値の不一致を記録する（最後に「要確認」として停止）。
                    before = combined[name][key]
                    if before["ge_share_percent"] != rec["ge_share_percent"]:
                        duplicate_conflicts.append({"file": path.name, "dataset": name, "key": str(key),
                          "old": before["ge_share_percent"], "new": rec["ge_share_percent"]})
                combined[name][key] = rec
    # ここでは全国や分類の値を足し合わせない。「割合」の足し算・単純平均は誤り。
    order = ["national", "age", "prefecture", "therapeutic"]
    columns = {
        "national": ["month", "ge_share_percent", "metric", "unit", "raw_value", "source_file", "source_sheet", "source_table", "source_cell", "report_month"],
        "age": ["month", "age_group", "age_lower", "age_upper_exclusive", "ge_share_percent", "metric", "unit", "raw_value", "source_file", "source_sheet", "source_table", "source_cell", "report_month"],
        "prefecture": ["month", "prefecture", "ge_share_percent", "metric", "unit", "raw_value", "source_file", "source_sheet", "source_table", "source_cell", "report_month"],
        "therapeutic": ["month", "therapeutic_code", "therapeutic_name", "therapeutic_level", "ge_share_percent", "metric", "unit", "raw_value", "source_file", "source_sheet", "source_table", "source_cell", "report_month"],
    }
    expected = list(iter_months(START_MONTH, END_MONTH))
    issues = []
    qa = []
    print("\n" + "=" * 74)
    print("【最終確認】")
    for key in order:
        rs = sorted(combined[key].values(), key=lambda r: record_key(r, key))
        # 欠測でない値が1つ以上ある月を数え、50か月そろっているか確認
        monthset = {r["month"] for r in rs if r["ge_share_percent"] != ""}
        missing = [mo for mo in expected if mo not in monthset]
        # 月ごとの区分数（全国1、年齢21、都道府県47、薬効72）を確認
        counts_by_month = Counter(r["month"] for r in rs)
        per_month_expected = {"national": 1, "age": 21, "prefecture": 47, "therapeutic": 72}[key]
        bad_months = [(mo, counts_by_month[mo]) for mo in expected if counts_by_month[mo] != per_month_expected]
        if bad_months:
            issues.append(f"{key}: 月別カテゴリ数不一致 = {bad_months[:8]}")
        empty_n = sum(r["ge_share_percent"] == "" for r in rs)
        codes = len(set(record_key(r, key)[1] for r in rs)) if key != "national" else 1
        print(f"{OUTPUT_NAMES[key]:28s} 行数={len(rs):5d}, 月数={len(monthset):2d}/{len(expected)}, ",
              f"区分数={codes:3d}, 欠測セル={empty_n:4d}, 月別区分数={per_month_expected}")
        if missing:
            issues.append(f"{key}: 欠損月= {', '.join(missing)}")
        # 4つの月次CSVを保存
        write_csv(OUTPUT_DIR / OUTPUT_NAMES[key], rs, columns[key])
        qa.append({"dataset": key, "rows": len(rs), "n_months": len(monthset),
                   "expected_months": len(expected), "n_categories": codes,
                   "missing_cells": empty_n, "missing_months": ";".join(missing)})
    print("重複キーで異なる割合が出た件数：", len(duplicate_conflicts))
    if qa_raw_mismatch:
        issues.append(f"原ExcelセルとCSV値が異なる行数={len(qa_raw_mismatch)}")
    # 監査用CSVの出力（月ごとの4表の出典・区分数・照合結果）
    write_csv(QA_DIR / 'QA_01_extract_file_table.csv', qa_source_tables,
      ['source_file', 'dataset', 'n_extracted_rows', 'n_months', 'n_valid', 'n_missing', 'n_unique_keys'])
    write_csv(QA_DIR / 'QA_02_month_source_join.csv', qa_month_sources,
      ['month', 'dataset', 'source_file', 'source_table', 'n_categories', 'n_missing', 'n_valid', 'n_unique_keys'])
    write_csv(QA_DIR / 'QA_03_within_excel_total_checks.csv', qa_total_check,
      ['source_file', 'month', 'compared_table', 'national_percent', 'table_total_percent', 'difference_pp', 'within_tolerance', 'allowable_difference_pp'])
    write_csv(QA_DIR / 'QA_04_raw_numeric_mismatches.csv', qa_raw_mismatch,
      ['dataset', 'month', 'source_file', 'source_cell', 'csv_value', 'raw_value'])
    print('【中間表検査】Excel×表の抽出記録:', len(qa_source_tables), '、月×表の結合記録:', len(qa_month_sources))
    print('【中間表検査】原Excel内の全国総数対照:', len(qa_total_check), '、値の不一致:', len(qa_raw_mismatch))
    if duplicate_conflicts:
        issues.append(f"重複不一致 {len(duplicate_conflicts)} 件")
    write_csv(QA_DIR / "QA_summary.csv", qa,
              ["dataset", "rows", "n_months", "expected_months", "n_categories", "missing_cells", "missing_months"])
    write_csv(QA_DIR / "source_registry.csv", input_registry, ["filename", "sha256", "size_bytes"])
    write_csv(QA_DIR / "duplicate_conflicts.csv", duplicate_conflicts, ["file", "dataset", "key", "old", "new"])
    # 1か月につき全国・年齢別・県別・薬効別それぞれ1つの出典だけを採用したか照合
    month_source_counts = Counter((r['month'], r['dataset']) for r in qa_month_sources)
    duplicate_sources = [k for k, v in month_source_counts.items() if v != 1]
    if duplicate_sources:
        issues.append(f"月×表の出典が一意でない={len(duplicate_sources)}")
    if len(month_source_counts) != len(expected) * 4:
        issues.append(f"月×表の結合記録不足={len(month_source_counts)}/{len(expected)*4}")
    bad_totals = [r for r in qa_total_check if not r['within_tolerance']]
    if bad_totals:
        issues.append(f"同一Excelで全国値と各表の総数が不一致={len(bad_totals)}")
    # 実行記録（manifest）の保存（最後に検査結果を追記して上書き保存する）
    manifest = {"created_utc": datetime.now(timezone.utc).isoformat(),
                "script": "01_build_dataset.py", "source_count": len(files),
                "output_dir": display_path(OUTPUT_DIR),
                "expected_period": [START_MONTH, END_MONTH], "expected_months": len(expected),
                "metric": "新指標による後発医薬品割合（数量ベース）", "extraction": {
                    "national": "Ⅴ-1", "age": "Ⅵ-3", "prefecture": "Ⅷ-2", "therapeutic": "Ⅶ-3"},
                "qa": qa, "warnings": issues, "input_registry": input_registry}
    (QA_DIR / "build_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    if issues:
        print("\n【要確認】", *issues, sep="\n・")
    # 論文用の追跡可能なカテゴリー辞書（区分コードと名称の一覧）を保存
    qa_category = []
    for dataset in ('age', 'prefecture', 'therapeutic'):
        seen = {}
        for r in combined[dataset].values():
            code = (r['age_lower'] if dataset == 'age' else r['prefecture'] if dataset == 'prefecture' else r['therapeutic_code'])
            if code not in seen:
                label = r.get('age_group', r.get('prefecture', r.get('therapeutic_name', '')))
                seen[code] = dict(dataset=dataset, category_code=code, category_label=label,
                                  level=r.get('therapeutic_level', ''))
        qa_category.extend(seen.values())
    write_csv(QA_DIR / 'QA_05_category_dictionary.csv', qa_category,
      ['dataset', 'category_code', 'category_label', 'level'])
    # 【検査】分類名にふりがな（末尾のカタカナ読み）が混入していないか確認する
    label_rows = [dict(c, furigana_suspected=looks_like_furigana(c['category_label'])) for c in qa_category]
    write_csv(QA_DIR / 'QA_build_label_check.csv', label_rows,
      ['dataset', 'category_code', 'category_label', 'level', 'furigana_suspected'])
    n_furigana = sum(r['furigana_suspected'] for r in label_rows)
    print('【分類名の検査】ふりがな混入の疑い:', n_furigana, '件')
    if n_furigana:
        issues.append(f"分類名にふりがなの混入が疑われる={n_furigana}件（QA_build_label_check.csv）")
    # 元セル抜取照合：CSVの出典記録を使い、原Excel XMLをもう一度読み直して独立確認
    qa_spot = []
    for report_file in SPOTCHECK_REPORTS:
        path = INPUT_DIR / report_file
        if not path.exists():
            continue
        with zipfile.ZipFile(path) as z:
            ss = shared_strings(z)
            for dataset in order:
                # この号から採用した値のうち、早い月から2つを再読込する
                examples = [r for r in combined[dataset].values() if r['source_file'] == report_file]
                for r in sorted(examples, key=lambda r: r['month'])[:2]:
                    addr = r['source_cell']
                    match = re.fullmatch(r'([A-Z]+)([0-9]+)', addr)
                    sh = TABLES[dataset][0]
                    col, ri = match.group(1), int(match.group(2))
                    source_rows = read_sheet_rows(z, sh, ss, ri)
                    raw_again = source_rows.get(ri, {}).get(col, '')
                    raw_from_csv = r.get('raw_value', '')
                    ok = (str(raw_again) == str(raw_from_csv))
                    qa_spot.append(dict(source_file=report_file, dataset=dataset,
                       month=r['month'], source_table=TABLES[dataset][1],
                       source_cell=addr, source_raw_value=raw_again,
                       csv_raw_value=raw_from_csv, exact_raw_match=ok))
                    if not ok:
                        issues.append(f"原Excelの抜取再読込に失敗: {report_file} {dataset} {addr}")
    write_csv(QA_DIR / 'QA_06_spotcheck_source_cells.csv', qa_spot,
      ['source_file', 'dataset', 'month', 'source_table', 'source_cell', 'source_raw_value', 'csv_raw_value', 'exact_raw_match'])
    print('【抜取検証】独立して再読込した元Excelのセル:', len(qa_spot),
          '、不一致:', sum(not x['exact_raw_match'] for x in qa_spot))
    # 全国値の冒頭と直近を表示（目視確認用）
    national = sorted(combined["national"].values(), key=lambda r: r["month"])
    print("\n全国月次の冒頭と直近：")
    for r in (national[:3] + national[-5:]):
        print(f"  {r['month']} : {r['ge_share_percent']:.3f}%（{r['source_file']} {r['source_cell']}）")
    print("\n出力先:", display_path(OUTPUT_DIR))
    print("品質管理の記録（QA_*.csv、source_registry.csv、duplicate_conflicts.csv、build_manifest.json）の保存先:",
          display_path(QA_DIR))
    # build_manifestに最終の検査結果を追記して保存する
    manifest['source_value_qa'] = source_value_audit(combined, issues)
    manifest['source_value_policy'] = 'Source-table dashes indicating zero were converted to 0%. Undefined entries, blank cells, error values, nonfinite values and percentages outside 0–100% were treated as missing.'
    manifest['enhanced_qa'] = {
      'n_extract_file_table': len(qa_source_tables),
      'n_month_source_join': len(qa_month_sources),
      'n_within_excel_total_checks': len(qa_total_check),
      'n_raw_numeric_mismatches': len(qa_raw_mismatch),
      'n_independent_spotcheck': len(qa_spot),
      'n_spotcheck_failures': sum(not r['exact_raw_match'] for r in qa_spot),
      'n_label_furigana_suspected': n_furigana,
      'warnings': issues}
    (QA_DIR / 'build_manifest.json').write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding='utf-8')
    if issues and STRICT:
        print("\n【要確認（最終）】", *issues, sep="\n・")
        raise RuntimeError("要確認事項が残っています。CSVは保存しましたが、QA確認前に論文解析へ使用しないでください。")
    print("\n【PASS】元セル抜取・中間表・結合キー・総数・月次カバレッジ・分類名の確認を終えました。")
    return qa


# 【実行入口】コマンドライン、Jupyterの %run、セルへの全文貼り付けのいずれでも実行される。
if __name__ == "__main__":
    RESULTS = main()
