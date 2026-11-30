#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
候補URL/作品名を台帳(master_records.jsonl / discovery_ledger.jsonl)と突き合わせて
重複判定する。引継ぎメモ §7 の9段階に沿う。

判定方針（両方向の取りこぼしを防ぐ）:
- 「重複」は強い一致のみ（URL/Steam ID/作品名・別名の完全一致、共通GL本文への明示記載）。
- 少しでも怪しい（同一発売元の共通GL・同一ドメイン・部分一致）は捨てずに「保留」。
- どこにも一致しなければ「未収録」。
URL正規化だけで「未収録」と確定しない。判断できないものは件数に入れず保留。

入力 candidates.json: [{"title","url","publisher"(任意),"found_at"(任意)}]
"""
import argparse, json, re, sys, unicodedata

def normalize_title(s):
    if not s: return ""
    s = unicodedata.normalize("NFKC", str(s)).lower()
    return re.sub(r"[\s　・:：;；,，、。\.\-_—–―~〜\"'“”‘’()\[\]（）【】<>《》!！?？/／\\|]+","",s)

def normalize_url(u):
    if not u: return "", None
    u=str(u).strip()
    m=re.search(r"store\.steampowered\.com/app/(\d+)",u)
    if m: return "steam:"+m.group(1), m.group(1)
    v=re.sub(r"^https?://","",u,flags=re.I); v=re.sub(r"^www\.","",v,flags=re.I)
    v=v.split("#",1)[0].split("?",1)[0].rstrip("/").lower()
    return "https://"+v, None

# 共有プラットフォーム＝ドメイン一致が「同一発行元」を意味しないので照合対象外
SHARED_DOMAINS = ("steampowered.com","steamcommunity.com","note.com","itch.io",
                  "x.com","twitter.com","wixsite.com","fanbox.cc","fc2.com",
                  "hatenablog.com","hatenablog.jp","booth.pm","ci-en.net","ci-en.dlsite.com",
                  "youtube.com","youtu.be","google.com","docs.google.com","notion.site",
                  "ameblo.jp","blog.jp","livedoor.jp","github.io","medium.com","dlsite.com")

def domain_of(u):
    if not u: return ""
    v=re.sub(r"^https?://","",str(u).strip(),flags=re.I); v=re.sub(r"^www\.","",v,flags=re.I)
    v=v.split("/",1)[0].split("?",1)[0].lower()
    if any(v==d or v.endswith("."+d) or d in v for d in SHARED_DOMAINS): return ""
    return v

def load(path):
    recs=[json.loads(l) for l in open(path,encoding="utf-8")]
    return recs[1:] if recs and "_meta" in recs[0] else recs

def build_index(recs):
    idx={"nurl":{}, "steam":{}, "ntitle":{}, "alias":{}, "domain":{},
         "company":[], "pub_company":{}}
    for r in recs:
        # 正規化フィールドが無い台帳(discovery_ledger等)でも url/title から動的に導出
        nurl_r = r.get("normalized_url") or normalize_url(r.get("url",""))[0]
        steam_r = r.get("steam_app_id") or normalize_url(r.get("url",""))[1]
        ntitle_r = r.get("normalized_title") or normalize_title(r.get("title",""))
        if nurl_r:  idx["nurl"].setdefault(nurl_r, r)
        if steam_r: idx["steam"].setdefault(steam_r, r)
        if ntitle_r: idx["ntitle"].setdefault(ntitle_r, r)
        for a in r.get("aliases",[]) or []:
            k=normalize_title(a)
            if k: idx["alias"].setdefault(k, r)
        for c in r.get("covered_titles",[]) or []:
            k=normalize_title(c)
            if k: idx["alias"].setdefault(k, r)
        d=domain_of(r.get("url",""))
        if d: idx["domain"].setdefault(d, r)
        if r.get("scope_type") in ("company_all","multi_title"):
            idx["company"].append(r)
            npub=r.get("normalized_publisher") or normalize_title(r.get("publisher",""))
            if npub: idx["pub_company"].setdefault(npub, []).append(r)
    return idx

def judge(cand, recs, idx):
    title=cand.get("title","") ; url=cand.get("url","")
    nt=normalize_title(title); nurl,steam=normalize_url(url); dom=domain_of(url)
    npub=normalize_title(cand.get("publisher","")) if cand.get("publisher") else ""

    # ── 探索台帳(discovery_ledger)で一度見たURL/作品は再調査しない ──
    # ledger由来レコードは 'status' を持つ（未収録/保留/除外）。
    def src(r):
        s=r.get("status")
        return (f"既知[{s}]", f"探索台帳に記録済み[{s}]: {r.get('title','')} {r.get('url','')} — {r.get('note','')}") if s else None
    if nurl and nurl in idx["nurl"]:
        r=idx["nurl"][nurl]; k=src(r)
        return (*k, r) if k else ("重複", f"URL一致: {r['title']} (行{r.get('source_row','—')})", r)
    if steam and steam in idx["steam"]:
        r=idx["steam"][steam]; k=src(r)
        return (*k, r) if k else ("重複", f"Steam App ID一致: {r['title']} (行{r.get('source_row','—')})", r)
    if nt and nt in idx["ntitle"]:
        r=idx["ntitle"][nt]; k=src(r)
        return (*k, r) if k else ("重複", f"作品名一致: {r['title']} (行{r.get('source_row','—')}, 既存URL {r['url']})", r)
    if nt and nt in idx["alias"]:
        r=idx["alias"][nt]; return "重複", f"別名/対象作品名一致: {r['title']} (行{r.get('source_row','—')})", r
    # 共通GL本文に作品名が明示的に記載 → 重複
    if nt and len(nt) >= 3:
        for r in idx["company"]:
            if r.get("status"): continue
            if nt in normalize_title(r.get("remarks_full","")):
                return "重複", f"共通GL本文に作品名記載: {r['title']} (行{r.get('source_row','—')})", r

    # ── 怪しい（捨てずに保留） ───────────────────────
    # 同一発売元の会社共通/複数タイトル行があり、対象名を確認しきれない
    if npub and npub in idx["pub_company"]:
        r=idx["pub_company"][npub][0]
        return "保留", f"発売元 {r['publisher']} の共通/複数タイトルGL(行{r.get('source_row','—')})の対象範囲に含まれる可能性。本文で対象名を確認できず→人が確認", r
    # 同一ドメインの登録済みガイドラインがある（別作品の同一サイト＝同じGLの別URL疑い）
    if dom and dom in idx["domain"]:
        r=idx["domain"][dom]
        return "保留", f"同一ドメイン({dom})の登録あり: {r['title']} (行{r.get('source_row','—')})。同一GLの別URL/対象作品の可能性→人が確認", r
    # 作品名の部分一致（サブタイトル差・シリーズ名差の疑い）
    # 短い名前が無関係な長い名前の内部に紛れ込む誤検出を避けるため、
    # 「含まれる側（短い方）の長さが6文字以上」のときだけ部分一致を採用する。
    # 例: Elin(4) が Cats And The Timeline の"timELINe"に一致する誤検出を防ぐ。
    if nt and len(nt) >= 6:
        for r in recs:
            if r.get("status"): continue
            rt=r.get("normalized_title","")
            if not rt: continue
            shorter = nt if len(nt)<=len(rt) else rt
            if len(shorter) >= 6 and (nt in rt or rt in nt):
                return "保留", f"作品名の部分一致: {r['title']} (行{r.get('source_row','—')})。同一/関連作の疑い→人が確認", r

    return "未収録", "台帳に一致なし（URL/Steam/作品名/別名/共通GL本文/同一ドメイン/部分一致いずれも不一致）", None

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("--master",required=True,nargs="+",
                    help="1つ以上の台帳jsonl（master_records.jsonl と discovery_ledger.jsonl 等）")
    ap.add_argument("--candidates",required=True)
    ap.add_argument("--append-ledger",
                    help="指定すると verdict=未収録 の候補をこのjsonl台帳に追記する")
    args=ap.parse_args()
    recs=[]
    for p in args.master:
        recs+=load(p)
    idx=build_index(recs)
    cands=json.load(open(args.candidates,encoding="utf-8"))
    from collections import defaultdict
    new_finds=[]; counts=defaultdict(int)
    for c in cands:
        v,why,r=judge(c,recs,idx)
        counts[v]+=1
        print(f"[{v}] {c.get('title')}\n    {c.get('url')}\n    根拠: {why}\n")
        if v=="未収録":
            nurl,steam=normalize_url(c.get("url",""))
            new_finds.append({"title":c.get("title",""),"url":c.get("url",""),
                              "normalized_url":nurl,"steam_app_id":steam,
                              "normalized_title":normalize_title(c.get("title","")),
                              "publisher":c.get("publisher",""),"status":"未収録",
                              "found_at":c.get("found_at","")})
    summ=" / ".join(f"{k}{v}" for k,v in sorted(counts.items()))
    print(f"=== 集計: {summ} ===")
    if args.append_ledger and new_finds:
        with open(args.append_ledger,"a",encoding="utf-8") as f:
            for rec in new_finds:
                f.write(json.dumps(rec,ensure_ascii=False)+"\n")
        print(f"→ {len(new_finds)}件を {args.append_ledger} に追記")

if __name__=="__main__":
    main()
