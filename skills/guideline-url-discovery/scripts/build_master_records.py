#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
マスターExcel「配信ガイドライン判定表.xlsx」の「ガイドライン判定」シートを
検索用の master_records.jsonl に変換する。

- Excelを正本とし、これは重複判定用の索引（＝収集済みガイドライン台帳）。
- Excel更新時に再生成する。
"""
import argparse, json, re, sys, unicodedata
import openpyxl

SHEET = "ガイドライン判定"

# 会社共通/複数タイトル型を示す見出し語（A列 or D列で判定）
MULTI_MARKERS = ["全タイトル", "配信許諾タイトル", "公開許諾タイトル", "許諾タイトル",
                 "パブリッシングタイトル", "許諾リスト", "全作品", "動画配信許諾"]

def normalize_title(s: str) -> str:
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", str(s))
    s = s.lower()
    # 記号・空白を全部落として突き合わせ用キーにする
    s = re.sub(r"[\s\u3000・:：;；,，、。\.\-_—–―~〜\"'“”‘’()\[\]（）【】<>《》!！?？/／\\|]+", "", s)
    return s

def normalize_url(u: str):
    """正規化URL文字列と steam_app_id を返す。"""
    if not u:
        return "", None
    u = str(u).strip()
    m = re.search(r"store\.steampowered\.com/app/(\d+)", u)
    if m:
        return "steam:" + m.group(1), m.group(1)
    v = u
    v = re.sub(r"^https?://", "", v, flags=re.I)
    v = re.sub(r"^www\.", "", v, flags=re.I)
    v = v.split("#", 1)[0]
    v = v.split("?", 1)[0]
    v = v.rstrip("/")
    v = v.lower()
    return "https://" + v, None

def is_multi(title: str, scope: str) -> bool:
    t = title or ""
    if any(k in t for k in MULTI_MARKERS):
        return True
    if scope in ("全体", "全体（例外あり）"):
        return True
    return False

def scope_type(title: str, scope: str) -> str:
    if scope in ("全体", "全体（例外あり）"):
        return "company_all"        # 会社共通（全タイトル）
    if is_multi(title, scope):
        return "multi_title"        # 許諾リスト等（特定だが複数作品）
    return "single"                 # 単一タイトル

def extract_covered_titles(remarks: str):
    """
    F列(備考)の自然文から対象作品を best-effort で抽出する。
    確実でないため needs_review 判定にも使う。名前が列挙されていない
    （例:「対象14タイトル」だけ）場合は空配列＋named=False。
    """
    if not remarks:
        return [], False
    titles = []
    # 「対象:...」「対象は...」の後ろの列挙を拾う
    for m in re.finditer(r"対象(?:は|:|：)?\s*([^\n。]+)", remarks):
        seg = m.group(1)
        # 「◯タイトル」「一覧」等の数え語だけなら列挙なしと見なす
        parts = re.split(r"[、,／/]", seg)
        for p in parts:
            p = p.strip().strip("等。 　")
            prev = None
            while p != prev:
                prev = p
                p = re.sub(r"(の許諾リスト|の許諾|一覧|が対象|対象|タイトル|作品|本)$", "", p).strip()
            # 「14タイトル」等の数え上げ表現は対象名ではない
            if p and not re.fullmatch(r"[0-9０-９]+", p) and len(p) <= 60:
                titles.append(p)
    # 重複除去
    seen = set(); out = []
    for t in titles:
        k = normalize_title(t)
        if k and k not in seen:
            seen.add(k); out.append(t)
    named = len(out) > 0
    return out, named

def extract_aliases(title: str):
    """A列の括弧・スラッシュから別名候補を拾う。"""
    aliases = []
    for m in re.finditer(r"[（(]([^）)]+)[）)]", title or ""):
        aliases.append(m.group(1).strip())
    return aliases

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.master, read_only=True, data_only=True)
    ws = wb[SHEET]
    rows = list(ws.iter_rows(values_only=True))
    header = rows[0]

    records = []
    for i, r in enumerate(rows[1:], start=2):
        title = (r[0] or "")
        title = str(title).strip()
        if not title:
            continue
        publisher = str(r[2] or "").strip()
        scope = r[3]
        url = str(r[14] or "").strip()
        remarks = r[5] or ""
        st = scope_type(title, scope)
        nurl, steam = normalize_url(url)
        covered, named = extract_covered_titles(remarks) if st in ("multi_title", "company_all") else ([], True)
        # 会社共通/複数タイトル行で、対象作品が本文に名指しされていない可能性が
        # あるものは要確認（前回リトルノア/Cygamesの失敗ポイント）。
        needs_review = st in ("multi_title", "company_all")
        rec = {
            "record_id": f"{SHEET}:{i}",
            "source_row": i,
            "title": title,
            "normalized_title": normalize_title(title),
            "publisher": publisher,
            "normalized_publisher": normalize_title(publisher),
            "scope": scope,
            "scope_type": st,
            "url": url,
            "normalized_url": nurl,
            "steam_app_id": steam,
            "covered_titles": covered,
            "covered_titles_named": named,   # Falseなら本文に対象名が全ては載っていない疑い
            "aliases": extract_aliases(title),
            "remarks_full": str(remarks),    # 全文保持→探索時に部分一致検索できる
            "needs_review": needs_review,
        }
        records.append(rec)

    meta = {
        "_meta": {
            "schema_version": 1,
            "source": args.master.split("\\")[-1].split("/")[-1],
            "source_sheet": SHEET,
            "record_count": len(records),
            "purpose": "Excelを正本とした収集済み配信ガイドライン台帳。重複判定の唯一の索引。",
            "note": "company_all/multi_title 行は covered_titles_named=false の場合、対象作品が本文に名指しされていない可能性がある。該当社の新規候補は『未収録』断定せず『保留』にする。",
        }
    }
    with open(args.out, "w", encoding="utf-8") as f:
        f.write(json.dumps(meta, ensure_ascii=False) + "\n")
        for rec in records:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    print(f"wrote {len(records)} records -> {args.out}")

if __name__ == "__main__":
    main()
