#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
reapply_f_bold.py — 備考(F列)の部分太字を §3-F テンプレート規則で再生成する。

背景:
  F列の太字は openpyxl の CellRichText(インラインrun)で保持しているが、
  master を rich_text=True 無しで load_workbook して保存すると run が平坦化し太字が失われる。
  太字はテンプレートで機械的に決まる(下記)ため、平文からいつでも再生成できる。

太字にする行(§3-F):
  - 先頭の「対価型=… 投げ銭=…」行
  - 「共同発行=…」で始まる行
  - 「【除外タイトル】」見出し行
  それ以外(判定の要点・除外タイトルの列挙・ネタバレ配慮)は通常。

使い方:
  python reapply_f_bold.py --master "配信ガイドライン判定表.xlsx"
  （master を編集するスクリプトを rich_text=True 無しで走らせてしまった後などに実行）

依存: openpyxl
"""
import argparse
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

SHEETS = ["ガイドライン判定", "既判定タイトル"]
F_COL = 6


def is_bold_line(line: str) -> bool:
    s = line.strip()
    return s.startswith("対価型=") or s.startswith("共同発行=") or s == "【除外タイトル】"


def rebuild(text: str) -> CellRichText:
    lines = text.split("\n")
    blocks = []
    for i, ln in enumerate(lines):
        # 改行は直後の区間の先頭に含める(§2-3)。全区間に書式を明示。
        t = ("" if i == 0 else "\n") + ln
        blocks.append(TextBlock(InlineFont(b=is_bold_line(ln)), t))
    return CellRichText(*blocks)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", required=True)
    args = ap.parse_args()

    wb = load_workbook(args.master, rich_text=True)
    changed = 0
    for sh in SHEETS:
        if sh not in wb.sheetnames:
            continue
        ws = wb[sh]
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, F_COL).value
            if v is None:
                continue
            s = "".join(b.text for b in v) if isinstance(v, CellRichText) else str(v)
            ws.cell(r, F_COL).value = rebuild(s)
            changed += 1
    wb.save(args.master)
    print(f"reapplied F bold: {changed} cells")


if __name__ == "__main__":
    main()
