---
title: 宛名番号
type: term
id: atena-no
aliases: []
sources: [sources/bd-001-08, sources/bd-001-00, sources/dd-301-03, sources/dd-401-03, sources/dd-101-03, sources/dd-201-03, sources/dd-301-04, sources/dd-301-05, sources/dd-301-06]
updated: 2026-12-29
---

# 宛名番号

## 概要
- 庁内で個人を識別するために付ける番号。基本設計書（BD-001 第1.1版、[[sources/bd-001-00]]（前付））の定義。[[sources/bd-001-08]]（7.1 用語）
- TBL-0101 の主キーで、カラムは `ATENA_NO`。[[sources/dd-301-03]]（TBL-0101_住民基本台帳 行6）
- TBL-0102 と TBL-0104 にもカラム `ATENA_NO` があり、主キーではない。[[sources/dd-301-04]]（TBL-0102_異動履歴 行7）、[[sources/dd-301-06]]（TBL-0104_転出証明書情報 行7）
- SCR-0101 の項目定義と RPT-0101 の出力項目には現れない。[[sources/dd-101-03]]（項目定義 行4〜21）、[[sources/dd-201-03]]（出力項目 行4〜19）

## 項目
| 項目名 | 型 | 桁 | 必須 | 出典 |
| --- | --- | --- | --- | --- |
| 宛名番号 | CHAR | 15 | ○ | [[sources/dd-301-03]]（TBL-0101_住民基本台帳 行6） |
| 宛名番号 | CHAR | 15 | ○ | [[sources/dd-301-04]]（TBL-0102_異動履歴 行7） |
| 宛名番号 | CHAR | 15 | ○ | [[sources/dd-301-06]]（TBL-0104_転出証明書情報 行7） |
| 宛名番号 | CHAR | 15 | ○ | [[sources/dd-401-03]]（IF項目 行4） |

> [!note] 推論
> TBL-0103 の「世帯主宛名番号」（`NUSHI_ATENA_NO`、CHAR 15、[[sources/dd-301-05]]（TBL-0103_世帯 行7））は、世帯主の宛名番号を表すと考えられる。
> 項目の説明や参照先テーブルの記載はない。

## 関連
- テーブル: [[data/tbl-0101]], [[data/tbl-0102]], [[data/tbl-0104]], [[data/tbl-0103]]（TBL-0103 は推論）
- 外部IF: [[interfaces/if-0101]]

## 出典
- [[sources/bd-001-08]]（7.1 用語）
- [[sources/dd-301-03]]（TBL-0101_住民基本台帳 行6）
- [[sources/dd-301-04]]（TBL-0102_異動履歴 行7）
- [[sources/dd-301-05]]（TBL-0103_世帯 行7）
- [[sources/dd-301-06]]（TBL-0104_転出証明書情報 行7）
- [[sources/dd-401-03]]（IF項目 行4）
- [[sources/dd-101-03]]（項目定義 行4〜21）
- [[sources/dd-201-03]]（出力項目 行4〜19）
