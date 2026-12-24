# LLM Wiki スキーマ（設計書版）

## 目的
パッケージ製品「住民記録システム」の設計書・仕様書から、仕様調査に答えられるwikiを作り保守する。
コードは存在しない。仕様の根拠は raw/ の文書だけ。

## 不変ルール
1. raw/ は読み取り専用。tests/ は読まない。
2. 事実の記述には必ず出典を付ける。形式:
   `[[sources/<slug>]]（<シート名> 行<n>〜<m>）` または `[[sources/<slug>]]（<章節番号>）`
   出典のない推論は「> [!note] 推論」ブロックに分ける。
3. 文書間で食い違う記述は統合しない。両方を出典付きで並べ、
   「> [!warning] 不一致」ブロックに入れる。どちらが正しいかは判断しない。
4. 版の違う文書の記述は版を明記する（例: 第6.0版→第6.1版で変更）。古い版の記述も消さない。
5. 日本語で書く。ファイル名は文書上のID（英小文字・数字・ハイフン）。

## ページ種別
- source: 文書の1単位（シートまたは章）。文書名、版、要点、登場するIDの一覧。
- function / screen / report / table / interface / flow: 1 ID = 1ページ。
  必須の節: 概要 / 項目（表） / 関連（つながる機能・画面・帳票・テーブル・IF） / 出典
  バッチ（BAT-nnnn）は function として扱い、機能ID（FNC-nnnn）とは別に1ページ作る。
- term: 用語・コード値。表記ゆれ（例: 届出年月日 / 届出日）は aliases にまとめ、
  どの文書がどの表記かを記録する。
- analysis: 仕様調査の回答のうち残す価値があるもの。
- overview: システム全体像と文書体系。ingestごとに見直す。

## 置き場所
リンクのパスは wiki/ を起点に書く（例: `[[screens/scr-0101]]`）。

| type | ディレクトリ |
| --- | --- |
| source | wiki/sources/ |
| function | wiki/functions/（バッチも含む。例: `functions/bat-0101.md`） |
| screen | wiki/screens/ |
| report | wiki/reports/ |
| table | wiki/data/ |
| interface | wiki/interfaces/ |
| flow | wiki/flows/ |
| term | wiki/glossary/ |
| analysis | wiki/analyses/ |
| overview | wiki/overview.md（1ファイルのみ） |

## frontmatter
```yaml
title: 日本語名
type: source | function | screen | report | table | interface | flow | term | analysis | overview
id: 文書上のID（例: SCR-0101）。source は slug（例: dd-001-02）とし、文書番号は本文の文書情報に書く
aliases: [表記ゆれ]
sources: [sources/<slug>, ...]
version: 文書の版（source のみ）
updated: YYYY-MM-DD
```

## 項目表の書式
| 項目名 | 型 | 桁 | 必須 | 出典 |
| --- | --- | --- | --- | --- |

同じ項目が複数の文書に出る場合は、文書ごとに1行ずつ書き、まとめない。

## index.md
種別ごとに `- [[path]] — ID 日本語名 — 1行要約`。ingestのたびに更新する。
queryでは必ず最初に読む。

## log.md
追記専用。既存行を編集しない。各エントリの先頭:
`## [YYYY-MM-DD] <ingest|query|lint> | <対象>`
その下に作成・更新したページと、見つけた不一致の一覧。

## リンク
Obsidian形式の `[[path/slug]]`。存在しないページへのリンクは作成予定を意味し、
lintで一覧化する。
