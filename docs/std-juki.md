# 住民記録システム標準仕様書の入手元

原本と変換結果は、公開リポジトリで再配布しないため Git の対象外にしている（`.gitignore`）。
必要なときは、下の表のファイルを入手して同じ場所に置き、変換する。

公開ページ: [総務省 住民記録システム標準仕様書・機能標準化基準](https://www.soumu.go.jp/main_sosiki/kenkyu/jichitaishisutemu_hyojunka/02gyosei02_04000147.html)

入手日: 2026-12-29

| 版 | 置き場所 | 入手元 |
| --- | --- | --- |
| 第6.0版（令和7年1月31日） | `raw/originals/std-juki-v6.0/標準仕様書_本文.docx` | <https://www.soumu.go.jp/main_content/000989378.docx> |
| 第6.0版（令和7年1月31日） | `raw/originals/std-juki-v6.0/機能・帳票要件一覧.xlsx` | <https://www.soumu.go.jp/main_content/000989380.xlsx> |
| 第6.1版（令和8年3月25日版） | `raw/originals/std-juki-v6.1/標準仕様書_本文.docx` | <https://www.soumu.go.jp/main_content/001062867.docx> |
| 第6.1版（令和8年3月25日版） | `raw/originals/std-juki-v6.1/機能・帳票要件一覧.xlsx` | <https://www.soumu.go.jp/main_content/001062872.xlsx> |

## 変換

```bash
.venv/bin/python scripts/convert.py raw/originals/std-juki-v6.0 raw/originals/std-juki-v6.1
```

## 原本が変わっていないかの確認

Git の対象外なので、lint の「raw改変」では変更を検出できない。リポジトリの直下で次を実行して確かめる。

```bash
sed -n 's/^    //p' docs/std-juki.md | shasum -a 256 -c
```

    a6c2e2c410e320f1605396df2440394ac4070ed6f7999fb3b22f0c9a7294b268  raw/originals/std-juki-v6.0/標準仕様書_本文.docx
    19e1091930318fa105d980c13b246b04400ce76f0b1ea73ab7335727dd581ba8  raw/originals/std-juki-v6.0/機能・帳票要件一覧.xlsx
    594c2b19b520a2df55c86edbc03a6b8dcf400e46fa1edd0169b73ddc2ce3230e  raw/originals/std-juki-v6.1/標準仕様書_本文.docx
    1705531c031771e6024d0e355f7180b13ab303c52723f35311592613a74970a6  raw/originals/std-juki-v6.1/機能・帳票要件一覧.xlsx
