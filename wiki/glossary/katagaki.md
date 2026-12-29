---
title: 方書
type: term
id: katagaki
aliases: []
sources: [sources/bd-001-08, sources/bd-001-00, sources/dd-301-03, sources/dd-101-03, sources/dd-201-03, sources/dd-401-03]
updated: 2026-12-29
---

# 方書

## 概要
- 住所のうち、建物名や部屋番号などの部分。基本設計書（BD-001 第1.1版、[[sources/bd-001-00]]（前付））の定義。[[sources/bd-001-08]]（7.1 用語）
- TBL-0101 のカラム `KATAGAKI` に格納される。[[sources/dd-301-03]]（TBL-0101_住民基本台帳 行18）

## 項目
| 項目名 | 型 | 桁 | 必須 | 出典 |
| --- | --- | --- | --- | --- |
| 方書 | NVARCHAR | 60 | - | [[sources/dd-301-03]]（TBL-0101_住民基本台帳 行18） |
| 方書 | （入力形式）全角 | 60 | - | [[sources/dd-101-03]]（項目定義 行16） |
| 方書 | 記載なし | 60 | 記載なし | [[sources/dd-201-03]]（出力項目 行12） |
| 方書 | NVARCHAR | 60 | - | [[sources/dd-401-03]]（IF項目 行12） |

- RPT-0101 住民票の写しでは、住所の次行に印字する。[[sources/dd-201-03]]（出力項目 行12）

## 関連
- テーブル: [[data/tbl-0101]]
- 画面: [[screens/scr-0101]]
- 帳票: [[reports/rpt-0101]]
- 外部IF: [[interfaces/if-0101]]

## 出典
- [[sources/bd-001-08]]（7.1 用語）
- [[sources/dd-301-03]]（TBL-0101_住民基本台帳 行18）
- [[sources/dd-101-03]]（項目定義 行16）
- [[sources/dd-201-03]]（出力項目 行12）
- [[sources/dd-401-03]]（IF項目 行12）
