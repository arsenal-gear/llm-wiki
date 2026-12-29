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
- requirement: 標準仕様書の要件。1つの節 = 1ページ（下の「標準仕様書の扱い」に従う）。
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
| requirement | wiki/requirements/（例: `requirements/std-4-1-1-3`） |
| term | wiki/glossary/ |
| analysis | wiki/analyses/ |
| overview | wiki/overview.md（1ファイルのみ） |

## frontmatter
```yaml
title: 日本語名
type: source | function | screen | report | table | interface | flow | requirement | term | analysis | overview
id: 文書上のID（例: SCR-0101）。source は slug（例: dd-001-02）とし、文書番号は本文の文書情報に書く
aliases: [表記ゆれ]
sources: [sources/<slug>, ...]
version: 文書の版（source のみ）
updated: YYYY-MM-DD
```

## 標準仕様書の扱い
総務省「住民記録システム標準仕様書」（raw/md/std-juki-v6.0/ と raw/md/std-juki-v6.1/）は、
架空の設計書（raw/md/mock-design/）とは別の文書体系として扱う。

- **要件ページ**: 節ごとに作り、id は `STD-<節番号>`（例: STD-4.1.1.3）、7桁の機能IDは aliases に書く。
  必須の節: 概要 / 要件（表: 機能ID・要件の要点・実装区分・出典） / 版の違い / 関連 / 出典
- **source ページ**: 版と取り込み単位ごとに作る。slug は、Wordの節が `std60-4-1-1`、
  Excelのシートが `std61-x02`（x に続く数字は変換結果のファイル番号）。
  Excelは、取り込んだ行の範囲を本文に書き、行を追加したら同じページに追記する。
- **版の違い**: 第6.0版と第6.1版を同じページに載せ、「版の違い」の表に両方の記述、改定日、出典を並べる。
  版の違いは「不一致」に入れない。同じ版の本文（Word）と要件一覧（Excel）の食い違いは「不一致」に入れる。
  第6.1版の改定日は令和7年8月29日と令和8年3月25日の2つがあるので、改定履歴で確かめて区別する。
- **設計書との関係**: FNC-nnnn などとの対応は、文書に書かれていない限り「推論」とする。
  内容が標準仕様書と違っていても、設計書の誤りとは書かない。
- **引用**: 公開リポジトリなので長い転記はせず、要点を書く。語の違いを示すときは、必要な語句だけを引用する。
- **日付**: Excelの改定日・適合基準日の数値は日付に直し、元の値を添える。
  例: 令和8年4月1日（原文の値 46113）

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
