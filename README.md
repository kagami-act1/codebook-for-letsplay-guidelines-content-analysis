# 配信ガイドライン内容分析のコードブック

Codebook for a Content Analysis of Streaming Guidelines for Let's Play

ゲーム実況の「配信ガイドライン」を収集し，明文化した基準でコーディングした研究で用いた指示一式です。大規模言語モデル（LLM）エージェントに与えた判定基準（コードブック）と，収集・判定の手順を，Agent Skills の形式で収めています。

> v1.0.0

## 関連する論文

近藤史・新城慶祐（2027）「ゲーム実況「配信ガイドライン」の標準化に向けて―大規模言語モデルを用いた1,861件の内容分析―」，日本デジタルゲーム学会 第17回年次大会 予稿集（掲載予定）.

Kondo, F., Araki, K. (2027) Toward the Standardization of Streaming Guidelines for Let's Play: A Content Analysis of 1,861 Guidelines Using Large Language Models, Proceedings of the 17th Annual Conference of DiGRA JAPAN (forthcoming).

論文は，このリポジトリの版 `e508c39`（2026年12月1日時点）を引用しています。この版にはタグ `digra2027-submission` を付けています。論文の2.1～2.5節が，このリポジトリの内容に対応します。

https://github.com/kagami-act1/codebook-for-letsplay-guidelines-content-analysis/tree/digra2027-submission

## 構成

| フォルダ | 役割 |
| --- | --- |
| `skills/guideline-judgement-rulebook/` | 判定基準の本体（コードブック）。各変数の定義，収益化レベルの判定表，判定例，原文を取得できない場合の扱いを定める |
| `skills/guideline-judgement-operate/` | 判定した結果を判定表（Excel）に追記する手順と，そのためのスクリプト |
| `skills/guideline-url-discovery/` | ガイドラインのURLを探索し，収録済みのものと重複を照合する手順と，そのためのスクリプト |
| `skills/guideline-discovery/` | ガイドラインのURLを探索する手順（無料配布ゲームの配布サイトを含む） |
| `skills/guideline-judgement-rulebook-codex/` | Codex で用いた判定基準。Claude 用との違いは下の表のとおり |
| `skills/guideline-judgement-operate-codex/` | Codex で用いた追記の手順 |

### 使用したモデルと時期

収集と判定は2026年7月から8月に行い，次の2つのLLMエージェントを用いました。両者に与えた判定基準の大部分は共通ですが（違いは下記），判定表の各行をどちらが判定したかは記録していません。

- Claude（Anthropic，Claude Opus 5）
- Codex（OpenAI，GPT-5.6 Sol）

各スキルを用いたエージェントは次のとおりです。

| スキル | 用いたエージェント |
| --- | --- |
| `guideline-judgement-rulebook` | Claude |
| `guideline-judgement-operate` | Claude |
| `guideline-url-discovery` | Claude |
| `guideline-discovery` | Claude，Codex |
| `guideline-judgement-rulebook-codex` | Codex |
| `guideline-judgement-operate-codex` | Codex |

### ClaudeとCodexで異なる点

用語の定義（§1）と，各列の判定基準（§3）・収益化レベルの判定（§4）の大部分は共通です。異なるのは次の点で，このうち判定の値に関わりうるのは，地域の所在国の確認（§3-G）と判定例（§4-4）の2点です。

| 箇所 | Claude 用 | Codex 用 |
| --- | --- | --- |
| 備考の「判定の要点」（§3-F） | 簡潔に書く | 判定の過程を追える密度で書く。収益化レベルの導出も書く |
| 地域の所在国の確認（§3-G） | ストア表記と検索も使い，特定できなければ「不明」とする | この項目がない |
| 判定例（§4-4） | 13件 | 12件 |
| ページの取得手順（§5） | 複数ページのまとめ取得と，サイト別の対処がある | ない |
| 書式（§2-3） | フォントの指定なし | Yu Gothic 11pt |

## 版について

このリポジトリのファイルは，判定に用いた最終版です。更新日は記録されていません。

公開にあたって，次の点だけを変更しました。判定の基準と手順には手を加えていません。

- 作業に用いたパソコン内のフォルダの場所を `<作業フォルダ>` に置き換えた。
- 追記スクリプトの置き場所の記述を，このリポジトリの構成に合わせた。
- Codex 用の2つのスキルは，Claude 用と区別するため，フォルダ名とスキル名（`name`）の末尾に `-codex` を付け，互いを参照する箇所の名前もそれに合わせた。

## 含まないもの

判定の結果を記録した判定表（1,883行）は含みません。研究目的での利用については，下記の連絡先までご相談ください。

## 使い方

各フォルダは Agent Skills の形式です。お使いのエージェントのスキル用フォルダに置くと，`SKILL.md` の指示が読み込まれます。

スクリプトの実行には Python 3 と openpyxl が必要です。

```
pip install openpyxl
python skills/guideline-judgement-operate/scripts/append_to_master.py --master 配信ガイドライン判定表.xlsx --row row.json
```

判定表がない場合は，ルールブックの§2に従った書式で新しく作られます。

## 引用

このリポジトリを引用する場合は，次の形式をお使いください。

> 近藤史・新城慶祐（2026）「配信ガイドライン内容分析のコードブック」（v1.0.0）, GitHub.
> https://github.com/kagami-act1/codebook-for-letsplay-guidelines-content-analysis

## ライセンス

文書（`README.md` と `skills/` 内の `SKILL.md` などの説明文書）はCC BY 4.0，スクリプト（`skills/*/scripts/` 内のファイル）はMIT Licenseで提供します。このライセンスは，タグ `digra2027-submission`（`e508c39`）を含む過去の版にも適用します。

- CC BY 4.0：`LICENSE-CC-BY-4.0`
- MIT License：`LICENSE`

## 連絡先

近藤史（学校法人安城学園）
fukondo@gakusen.ac.jp
