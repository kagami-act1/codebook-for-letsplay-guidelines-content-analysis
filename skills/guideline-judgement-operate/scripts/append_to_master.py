#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
append_to_master.py  —  配信ガイドライン判定マスターExcelへの1行追記

役割:
  判定済みの1行分（A〜Q列）を、マスターExcelの末尾に追記する。
  既存のヘッダー・既存行・列幅・条件付き書式・プルダウン・オートフィルタ・枠固定を
  保持したまま append する。マスターが無ければルールブック §2 の体裁で新規作成する。

使い方:
  python append_to_master.py --master master.xlsx --row row.json
  python append_to_master.py --master master.xlsx --row row.json --print-only  # 追記せず検証だけ

row.json の形式（例は末尾の build_sample_row 参照）:
  {
    "A": "ペルソナ3 リロード", "B": "ぺるそな...", ... "Q": "☑",
    "yellow": ["G", "L"],                 # 黄(FFF2CC)で直接塗りするセルの列記号（任意）
    "F_richtext": [                        # F列を部分太字にする場合（任意。無ければ "F" の文字列をそのまま入れる）
      {"t": "対価型=可　投げ銭=言及なし\n", "b": true},
      {"t": "判定の要点……\n", "b": false},
      {"t": "ネタバレ配慮=要請", "b": false}
    ]
  }

依存: openpyxl
"""

import argparse
import json
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.datavalidation import DataValidation, DataValidationList
from openpyxl.worksheet.filters import FilterColumn
from openpyxl.utils import get_column_letter

try:
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    RICH_TEXT_OK = True
except Exception:  # 古いopenpyxl
    RICH_TEXT_OK = False

# ----------------------------------------------------------------------
# ルールブック §2 の体裁仕様
# ----------------------------------------------------------------------
COLS = list("ABCDEFGHIJKLMNOPQ")  # 17列

HEADERS = {
    "A": "対象名", "B": "よみ仮名", "C": "発売元", "D": "適用範囲",
    "E": "ガイドライン全文", "F": "備考", "G": "地域", "H": "収益化レベル",
    "I": "利用者区分", "J": "ネタバレ配慮", "K": "配信可能範囲", "L": "制定日",
    "M": "最終改定日", "N": "確認日", "O": "URL", "P": "掲載形式", "Q": "確認",
}

WIDTHS = {
    "A": 27.86, "B": 29.72, "C": 26.43, "D": 21.15, "E": 50, "F": 50,
    "G": 8.24, "H": 10, "I": 14, "J": 12, "K": 16.3, "L": 13.73,
    "M": 13.73, "N": 13.73, "O": 7.72, "P": 9.15, "Q": 7.29,
}

# 中央=上下左右中央 / 左上=左寄せ上詰め
CENTER_COLS = set("DGHIJKLMNPQ")
LEFTTOP_COLS = set("ABCEFO")

# プルダウン（データの入力規則）を設定する列と選択肢
DROPDOWNS = {
    "D": ["特定", "全体", "全体（例外あり）"],
    "G": ["日本", "海外", "不明"],
    "H": ["配信不可", "1", "2", "3", "4", "不明"],
    "I": ["個人", "個人・法人", "記載なし", "不明"],
    "J": ["有", "無"],
    "K": ["制限あり", "特記事項なし"],
    "Q": ["☑", "☐"],
}

# 色（ルールブック §2-2）。塗り色は必ず不透明（アルファFF）＝8桁ARGBで指定する。
# ※6桁だとopenpyxlがアルファ00（透明）を補い、Excelで色が表示されないことがある。
C_HDR_BG = "FF1F3864"
C_HDR_FG = "FFFFFFFF"
C_BORDER = "FFB0B0B0"
C_BLUE = "FFDDEBF7"   # レベル2/3/4
C_RED = "FFF8D7DA"    # レベル1
C_NG = "FFC00000"     # 配信不可
C_YELLOW = "FFFFF2CC" # 未確認・導出値

HEADER_ROW = 1
HEADER_HEIGHT = 30
DATA_HEIGHT = 71

thin = Side(style="thin", color=C_BORDER)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def _align(col):
    if col in CENTER_COLS:
        return Alignment(horizontal="center", vertical="center", wrap_text=True)
    return Alignment(horizontal="left", vertical="top", wrap_text=True)


def _apply_dropdowns(ws, last_row):
    """各行のプルダウンを設定（ヘッダー行は除く）。"""
    for col, choices in DROPDOWNS.items():
        formula = '"%s"' % ",".join(choices)
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        dv.add("%s2:%s%d" % (col, col, max(last_row, 2)))
        ws.add_data_validation(dv)


def _apply_conditional_formatting(ws, last_row):
    """H列の条件付き書式。
    値が文字列("3")でも数値(3、手入力時)でも一致するよう、($H2&"")で強制的に
    文字列化してから比較するFormulaRuleを使う（cellIsの文字列比較だと手入力の数値に
    一致せず薄青が付かないバグの対策）。PatternFillはstart/end両方に同色を指定。"""
    last = max(last_row, 2)
    rng = "H2:H%d" % last
    white_bold = Font(color="FFFFFFFF", bold=True)
    bold = Font(bold=True)
    rules = [
        ("配信不可", C_NG, white_bold),
        ("1", C_RED, bold),
        ("2", C_BLUE, bold),
        ("3", C_BLUE, bold),
        ("4", C_BLUE, bold),
    ]
    for val, color, font in rules:
        fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        ws.conditional_formatting.add(
            rng,
            # 範囲先頭は行2。$H2&"" で数値も文字列も "3" 等に揃えて比較。
            FormulaRule(formula=['($H2&"")="%s"' % val], fill=fill, font=font),
        )


def _init_header(ws):
    """空シートにルールブック §2 のヘッダー・列幅・枠固定を敷く。"""
    hdr_fill = PatternFill(start_color=C_HDR_BG, end_color=C_HDR_BG, fill_type="solid")
    hdr_font = Font(color=C_HDR_FG, bold=True)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in COLS:
        c = ws["%s1" % col]
        c.value = HEADERS[col]
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = hdr_align
        c.border = BORDER
        ws.column_dimensions[col].width = WIDTHS[col]
    ws.row_dimensions[1].height = HEADER_HEIGHT
    ws.freeze_panes = "B2"


def _build_master(path):
    """新規マスターをルールブック §2 の体裁で作成。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "master"

    hdr_fill = PatternFill(start_color=C_HDR_BG, end_color=C_HDR_BG, fill_type="solid")
    hdr_font = Font(color=C_HDR_FG, bold=True)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col in COLS:
        c = ws["%s1" % col]
        c.value = HEADERS[col]
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = hdr_align
        c.border = BORDER
        ws.column_dimensions[col].width = WIDTHS[col]

    ws.row_dimensions[1].height = HEADER_HEIGHT
    ws.freeze_panes = "B2"  # ヘッダー行 + A列を固定
    _finalize(ws, last_row=1)
    wb.save(path)
    return wb


def _finalize(ws, last_row):
    """オートフィルタ・プルダウン・条件付き書式を（再）設定。"""
    ref = "A1:%s%d" % ("Q", max(last_row, 1))
    ws.auto_filter.ref = ref
    # F列(0始まりで5)のフィルタボタンを非表示
    ws.auto_filter.filterColumn = [FilterColumn(colId=5, hiddenButton=True)]
    # 既存のプルダウン・条件付き書式をクリアしてから再設定（重複蓄積を防ぐ）
    ws.data_validations = DataValidationList()
    ws.conditional_formatting = ConditionalFormattingList()
    _apply_dropdowns(ws, last_row)
    _apply_conditional_formatting(ws, last_row)


def _write_f_cell(cell, row):
    """F列。F_richtext があればリッチテキスト（部分太字）で書く。"""
    segs = row.get("F_richtext")
    if segs and RICH_TEXT_OK:
        blocks = []
        for s in segs:
            # 全区間に InlineFont を明示（通常側も b=False）。改行は各区間の t 先頭に含める運用。
            font = InlineFont(b=bool(s.get("b", False)))
            blocks.append(TextBlock(font, s.get("t", "")))
        cell.value = CellRichText(*blocks)
    else:
        cell.value = row.get("F", "")


DUP_SHEET = "既判定タイトル"


def _norm(v):
    """対象名・発売元の照合用に空白除去＋小文字化。"""
    return "".join(str(v or "").split()).lower()


def _dup_in_main(ws, row):
    """本シート(master)に、対象名(A)＋発売元(C)が一致する既判定行があれば行番号を返す（第二キー照合）。"""
    a = _norm(row.get("A"))
    c = _norm(row.get("C"))
    if not a:
        return None
    for r in range(2, (ws.max_row or 1) + 1):
        if _norm(ws.cell(r, 1).value) == a and _norm(ws.cell(r, 3).value) == c:
            return r
    return None


def _ensure_dup_sheet(wb):
    """別シート「既判定タイトル」を本シートと同体裁で用意（無ければ作成）。
    既存シートでもヘッダー行が空なら敷き直す（過去にヘッダー無しで作られた分を自己修復）。"""
    if DUP_SHEET in wb.sheetnames:
        ws = wb[DUP_SHEET]
        if all(ws["%s1" % c].value in (None, "") for c in COLS):
            _init_header(ws)
        return ws
    ws = wb.create_sheet(title=DUP_SHEET)
    _init_header(ws)
    _finalize(ws, last_row=1)
    return ws


def append_row(master_path, row, print_only=False):
    import os

    if os.path.exists(master_path):
        wb = load_workbook(master_path, rich_text=True)
        # 本シート＝「既判定タイトル」以外の先頭シート（アクティブが別シートでも壊れない）
        main = next((wb[s] for s in wb.sheetnames if s != DUP_SHEET), wb.active)
        # 既存ファイルでもヘッダーが無ければ体裁を敷く（空マスター対応）
        if all(main["%s1" % c].value in (None, "") for c in COLS):
            _init_header(main)
    else:
        wb = _build_master(master_path)
        main = wb.active

    # 第二キー（対象名A＋発売元C）で既判定を検出。被りは本シートに追記せず、
    # 別シート「既判定タイトル」へ同体裁で退避する（人間が後で差し替え判断）。
    dup_row = _dup_in_main(main, row)
    ws = _ensure_dup_sheet(wb) if dup_row else main

    # 末尾の次の行（ヘッダー行の下に空行があれば詰める）
    target = (ws.max_row or 1) + 1
    header_only = all(ws.cell(2, i).value in (None, "") for i in range(1, 18))
    if ws.max_row <= 2 and header_only:
        target = 2

    yellow_cols = set(row.get("yellow", []))
    yfill = PatternFill(start_color=C_YELLOW, end_color=C_YELLOW, fill_type="solid")

    for col in COLS:
        cell = ws["%s%d" % (col, target)]
        if col == "E":
            cell.value = ""  # ガイドライン全文は常に空欄
        elif col == "F":
            _write_f_cell(cell, row)
        else:
            cell.value = row.get(col, "")
        cell.alignment = _align(col)
        cell.border = BORDER
        if col == "H":
            cell.font = Font(bold=True)  # H列は太字（色は条件付き書式）
        if col in yellow_cols:
            cell.fill = yfill

    ws.row_dimensions[target].height = DATA_HEIGHT
    _finalize(ws, last_row=target)

    if not print_only:
        wb.save(master_path)
    return (ws.title, target, dup_row)


def reformat(master_path):
    """既存マスターの色を不透明(FF)に統一し、ヘッダー書式と条件付き書式を再適用する。
    既存の黄セル（旧アルファ00で保存されたもの含む）は黄のまま不透明色に置換する。"""
    wb = load_workbook(master_path, rich_text=True)
    ws = wb.active
    hdr_fill = PatternFill(start_color=C_HDR_BG, end_color=C_HDR_BG, fill_type="solid")
    hdr_font = Font(color=C_HDR_FG, bold=True)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    yfill = PatternFill(start_color=C_YELLOW, end_color=C_YELLOW, fill_type="solid")

    # ヘッダー行
    for col in COLS:
        c = ws["%s1" % col]
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = hdr_align
        c.border = BORDER
    ws.row_dimensions[1].height = HEADER_HEIGHT

    # データ行：既存の黄セルを不透明黄に、罫線・配置・行高を再適用
    for r in range(2, ws.max_row + 1):
        for col in COLS:
            cell = ws["%s%d" % (col, r)]
            fg = cell.fill.fgColor.rgb if (cell.fill and cell.fill.fgColor) else None
            if cell.fill and cell.fill.fill_type == "solid" and isinstance(fg, str) and fg[-6:].upper() == "FFF2CC":
                cell.fill = yfill  # 黄を不透明で塗り直し
            cell.alignment = _align(col)
            cell.border = BORDER
            if col == "H":
                cell.font = Font(bold=True)
        ws.row_dimensions[r].height = DATA_HEIGHT

    _finalize(ws, last_row=ws.max_row)
    wb.save(master_path)
    return ws.max_row


def build_sample_row():
    return {
        "A": "ペルソナ3 リロード", "B": "ぺるそなすりー りろーど", "C": "アトラス",
        "D": "特定", "E": "", "G": "日本", "H": "3", "I": "記載なし",
        "J": "有", "K": "特記事項なし", "L": "2024/02/02", "M": "不明",
        "N": "2026/07/26", "O": "https://example.com/guideline", "P": "", "Q": "☑",
        "yellow": ["M"],
        "F_richtext": [
            {"t": "対価型=言及なし　投げ銭=言及なし\n", "b": True},
            {"t": "配信先の指定あり・収益化可。プラットフォーム指定ありで対価型/投げ銭ともに言及なし→3。\n", "b": False},
            {"t": "ネタバレ配慮=要請", "b": False},
        ],
    }


def main():
    ap = argparse.ArgumentParser(description="配信ガイドライン判定マスターへ1行追記")
    ap.add_argument("--master", required=True, help="マスターExcelのパス（無ければ新規作成）")
    ap.add_argument("--row", help="追記する行のJSONファイル。省略時はサンプル行を使用")
    ap.add_argument("--print-only", action="store_true", help="保存せず検証のみ")
    ap.add_argument("--reformat", action="store_true", help="既存マスターの色を不透明に統一し書式を再適用（追記しない）")
    args = ap.parse_args()

    if args.reformat:
        n = reformat(args.master)
        print("reformatted rows: 1-%d (%s)" % (n, args.master))
        return

    if args.row:
        with open(args.row, encoding="utf-8") as f:
            data = json.load(f)
    else:
        data = build_sample_row()

    # 単一行(dict)でも複数行(list)でも受け付ける
    rows = data if isinstance(data, list) else [data]
    appended = []
    for row in rows:
        appended.append(append_row(args.master, row, print_only=args.print_only))

    def _fmt(res):
        sheet, target, dup = res
        if sheet == DUP_SHEET:
            return "既判定タイトル!%d（既判定：master行%s と重複）" % (target, dup)
        return "master!%d" % target
    print(" / ".join(_fmt(r) for r in appended))


if __name__ == "__main__":
    main()
