#!/usr/bin/env python3
"""架空の詳細設計書8本と、仕込んだ矛盾の正解（tests/expected-issues.md）を生成する。

使い方:
    .venv/bin/python scripts/make_mock.py                # リポジトリに出力
    .venv/bin/python scripts/make_mock.py --out /tmp/x   # 別の場所に試し出力
    .venv/bin/python scripts/make_mock.py --force        # 既存の原本を上書き

このファイルには矛盾の正解が書かれている。ingest / query / lint の作業中は
LLMに読ませないこと。

矛盾は「仕込み」と書いた箇所だけに入れる。それ以外の項目の桁・必須・コード値は
共通の定義（ITEMS, CODES）から出力し、意図しない食い違いを防ぐ。
"""

import argparse
import datetime
import re
import sys
import zipfile
from pathlib import Path

import docx
import xlsxwriter
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

SYSTEM = "住民記録システム"
NOTE = "※本書は学習用に作成した架空の資料であり、実在のシステムとは関係ありません。"
FONT = "ＭＳ Ｐゴシック"
FIXED_DATE = datetime.datetime(2026, 9, 1, 9, 0, 0)

# ---------------------------------------------------------------- 共通の定義

# 項目名: (物理名, DB型, 桁, 必須, 画面の入力形式)
ITEMS = {
    "宛名番号": ("ATENA_NO", "CHAR", 15, True, "半角数字"),
    "世帯番号": ("SETAI_NO", "CHAR", 15, True, "半角数字"),
    "住民票コード": ("JUMINHYO_CD", "CHAR", 11, False, "半角数字"),
    "個人番号": ("KOJIN_NO", "CHAR", 12, False, "半角数字"),
    "氏名": ("SHIMEI", "NVARCHAR", 60, True, "全角"),
    "氏名カナ": ("SHIMEI_KANA", "NVARCHAR", 40, True, "全角カナ"),
    "生年月日": ("SEINENGAPPI", "CHAR", 8, True, "半角数字"),
    "性別コード": ("SEIBETSU_CD", "CHAR", 1, True, "選択"),
    "続柄コード": ("ZOKUGARA_CD", "CHAR", 2, True, "選択"),
    "住民となった年月日": ("JUMIN_YMD", "CHAR", 8, True, "半角数字"),
    "郵便番号": ("YUBIN_NO", "CHAR", 7, True, "半角数字"),
    "住所": ("JUSHO", "NVARCHAR", 100, True, "全角"),
    "方書": ("KATAGAKI", "NVARCHAR", 60, False, "全角"),
    "前住所": ("ZEN_JUSHO", "NVARCHAR", 100, True, "全角"),
    "本籍": ("HONSEKI", "NVARCHAR", 100, False, "全角"),
    "筆頭者氏名": ("HITTOSHA_SHIMEI", "NVARCHAR", 60, False, "全角"),
    "異動番号": ("IDO_NO", "CHAR", 12, True, "半角数字"),
    "異動事由コード": ("IDO_JIYU_CD", "CHAR", 2, True, "選択"),
    "異動年月日": ("IDO_YMD", "CHAR", 8, True, "半角数字"),
    "届出年月日": ("TODOKEDE_YMD", "CHAR", 8, True, "半角数字"),
    "届出人氏名": ("TODOKEDENIN_SHIMEI", "NVARCHAR", 60, True, "全角"),
    "受付者ID": ("UKETSUKE_ID", "CHAR", 8, True, "半角英数"),
    "承認状態コード": ("SHONIN_CD", "CHAR", 1, True, "選択"),
    "世帯主宛名番号": ("NUSHI_ATENA_NO", "CHAR", 15, True, "半角数字"),
    "世帯主氏名": ("NUSHI_SHIMEI", "NVARCHAR", 60, True, "全角"),
    "世帯員数": ("SETAIIN_SU", "NUMERIC", 2, True, "半角数字"),
    "転出証明書番号": ("TENSHUTSU_NO", "CHAR", 10, True, "半角数字"),
    "前住所市区町村コード": ("ZEN_SHIKUCHOSON_CD", "CHAR", 6, True, "半角数字"),
    "転出予定年月日": ("TENSHUTSU_YMD", "CHAR", 8, True, "半角数字"),
    "更新日時": ("KOSHIN_TS", "TIMESTAMP", None, True, "-"),
}

# テーブルID: (論理名, 物理名, 主キー, 項目)
TABLES = {
    "TBL-0101": ("住民基本台帳", "T_JUKI_KIHON", ["宛名番号"], [
        "宛名番号", "世帯番号", "住民票コード", "個人番号", "氏名", "氏名カナ", "生年月日",
        "性別コード", "続柄コード", "住民となった年月日", "郵便番号", "住所", "方書",
        "前住所", "本籍", "筆頭者氏名", "更新日時"]),
    "TBL-0102": ("異動履歴", "T_IDO_RIREKI", ["異動番号"], [
        "異動番号", "宛名番号", "異動事由コード", "異動年月日", "届出年月日", "届出人氏名",
        "受付者ID", "承認状態コード", "更新日時"]),
    "TBL-0103": ("世帯", "T_SETAI", ["世帯番号"], [
        "世帯番号", "世帯主宛名番号", "世帯主氏名", "世帯員数", "更新日時"]),
    "TBL-0104": ("転出証明書情報", "T_TENSHUTSU_SHOMEI", ["転出証明書番号"], [
        "転出証明書番号", "宛名番号", "前住所市区町村コード", "転出予定年月日", "更新日時"]),
}

# 用語集（基本設計書 7.2）のコード値
CODES = {
    "異動事由コード": [("01", "転入"), ("02", "転居"), ("03", "転出"),
                ("04", "出生"), ("05", "死亡"), ("06", "世帯変更")],
    "性別コード": [("1", "男"), ("2", "女")],
    "続柄コード": [("01", "世帯主"), ("02", "妻"), ("03", "夫"), ("04", "子"), ("99", "その他")],
    "承認状態コード": [("0", "未承認"), ("1", "承認済"), ("9", "差戻し")],
}

# 仕込み1・6: SCR-0103 と BAT-0103 をこの一覧に載せない
FUNCTIONS = [
    ("FNC-0101", "転入届入力", "画面", "SCR-0101", "転入届の内容を入力する。", "TBL-0101, TBL-0102, TBL-0104"),
    ("FNC-0102", "転入届確認", "画面", "SCR-0102", "入力内容を確認し、登録する。", "TBL-0101, TBL-0102, TBL-0103"),
    ("FNC-0103", "異動承認", "画面", "SCR-0104", "登録された異動を承認または差し戻す。", "TBL-0102"),
    ("FNC-0104", "住民票の写し発行", "帳票", "RPT-0101", "住民票の写しを出力する。", "TBL-0101, TBL-0103"),
    ("FNC-0105", "庁内連携データ作成", "バッチ", "BAT-0101", "承認済の異動を抽出し連携データを作成する。日次 19:00 起動。", "TBL-0101, TBL-0102"),
    ("FNC-0106", "異動日次集計", "バッチ", "BAT-0102", "異動件数を事由別に集計する。BAT-0101 の正常終了後に起動。", "TBL-0102"),
    ("FNC-0107", "庁内連携", "外部IF", "IF-0101", "税・国保の各システムへ異動情報を送信する。", "-"),
]

LOC = {}  # 仕込んだ箇所の位置（正解ファイルに書く）


def digits(name):
    d = ITEMS[name][2]
    return "-" if d is None else d


def must(name):
    return "○" if ITEMS[name][3] else "-"


# ---------------------------------------------------------------- Excel共通

class Book:
    """書式と表紙を共通化した xlsxwriter のブック。"""

    def __init__(self, path, title, doc_no, history):
        self.path = path
        self.title = title
        self.wb = xlsxwriter.Workbook(str(path))
        self.wb.set_properties({"title": title, "subject": SYSTEM, "author": "架空システム設計チーム",
                                "comments": NOTE, "created": FIXED_DATE})
        self._cache = {}
        self._cover(doc_no, history)

    def fmt(self, **kw):
        key = tuple(sorted(kw.items()))
        if key not in self._cache:
            base = {"font_name": FONT, "font_size": 10, "valign": "vcenter"}
            base.update(kw)
            self._cache[key] = self.wb.add_format(base)
        return self._cache[key]

    @property
    def head(self):
        return self.fmt(bold=True, border=1, bg_color="#D9E1F2", align="center", text_wrap=True)

    @property
    def cell(self):
        return self.fmt(border=1, text_wrap=True)

    @property
    def center(self):
        return self.fmt(border=1, align="center")

    def _cover(self, doc_no, history):
        ws = self.wb.add_worksheet("表紙")
        ws.hide_gridlines(2)
        ws.set_column("A:A", 4)
        ws.set_column("B:C", 14)
        ws.set_column("D:D", 60)
        ws.set_column("E:E", 14)
        ws.write("B3", SYSTEM, self.fmt(font_size=14))
        ws.write("B5", self.title, self.fmt(font_size=20, bold=True))
        ws.write("B7", "文書番号", self.head)
        ws.write("C7", doc_no, self.cell)
        ws.write("B8", "版", self.head)
        ws.write("C8", history[-1][0], self.cell)
        ws.write("B10", "改版履歴", self.fmt(bold=True))
        self.table(ws, 10, 1, ["版", "改版日", "改版内容", "作成者"], history, centers=(0, 1, 3))
        ws.write(12 + len(history), 1, NOTE, self.fmt(font_size=9, font_color="#666666"))
        self.page(ws)

    def page(self, ws, landscape=True):
        if landscape:
            ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)
        ws.set_footer(f"&L{self.title}&R&P / &N")

    def table(self, ws, row, col, headers, rows, centers=()):
        """表を書き、データ行のExcel行番号（1始まり）の一覧を返す。"""
        for c, h in enumerate(headers):
            ws.write(row, col + c, h, self.head)
        for r, values in enumerate(rows, start=row + 1):
            for c, v in enumerate(values):
                ws.write(r, col + c, v, self.center if c in centers else self.cell)
        return [row + 2 + i for i in range(len(rows))]

    def grid(self, name, columns=48, rows=60):
        """方眼紙のシートを作る。"""
        ws = self.wb.add_worksheet(name)
        ws.hide_gridlines(2)
        ws.set_column(0, columns - 1, 2.3)
        for r in range(rows):
            ws.set_row(r, 18)
        self.page(ws)
        return ws

    def box(self, ws, r, c, h, w, text, **kw):
        """方眼紙上の h行×w列 を結合して書く。"""
        fmt = self.fmt(**kw)
        if h == 1 and w == 1:
            ws.write(r, c, text, fmt)
        else:
            ws.merge_range(r, c, r + h - 1, c + w - 1, text, fmt)

    def grid_header(self, ws, pairs):
        """設計書でよく見る、上端の見出し枠。"""
        c = 0
        for label, value, w in pairs:
            self.box(ws, 0, c, 1, w, label, border=1, bold=True, bg_color="#D9E1F2", align="center", font_size=9)
            self.box(ws, 1, c, 2, w, value, border=1, align="center", text_wrap=True)
            c += w

    def close(self):
        self.wb.close()


def repack(path, edit=None):
    """zip内の日時を固定し、同じ入力なら同じバイト列になるようにする。"""
    with zipfile.ZipFile(path) as z:
        parts = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts:
            if edit:
                data = edit(name, data)
            info = zipfile.ZipInfo(name, date_time=FIXED_DATE.timetuple()[:6])
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)


# ---------------------------------------------------------------- 各設計書

def make_functions(path):
    b = Book(path, "機能一覧", "DD-001", [
        ("第1.0版", "2026-05-15", "初版作成", "設計担当A"),
        ("第1.1版", "2026-08-28", "基本設計書 第1.1版に合わせて FNC-0105 の起動時刻を見直し", "設計担当A")])
    ws = b.wb.add_worksheet("機能一覧")
    for cols, w in (("A:A", 5), ("B:B", 12), ("C:C", 24), ("D:D", 10), ("E:E", 14), ("F:F", 56), ("G:G", 34)):
        ws.set_column(cols, w)
    ws.write("A1", "機能一覧（転入届）", b.fmt(bold=True, font_size=14))
    rows = [(i, *f) for i, f in enumerate(FUNCTIONS, 1)]
    lines = b.table(ws, 2, 0, ["No", "機能ID", "機能名", "分類", "対象ID", "機能概要", "利用テーブル"], rows,
                    centers=(0, 1, 3, 4))
    LOC["functions"] = f"機能一覧 行{lines[0]}〜{lines[-1]}"
    ws.freeze_panes(3, 0)
    b.page(ws)
    b.close()


SCREEN_ITEMS = [
    # (項目名, 登録先テーブル, 備考)
    ("届出年月日", "TBL-0102", "初期値はシステム日付"),
    ("異動事由コード", "TBL-0102", "「転入」固定で表示。変更不可"),
    ("異動年月日", "TBL-0102", "未来日は不可"),
    ("届出人氏名", "TBL-0102", ""),
    ("転出証明書番号", "TBL-0104", "照会ボタンで転出証明書情報を呼び出す"),
    ("氏名", "TBL-0101", ""),
    ("氏名カナ", "TBL-0101", "姓と名の間は全角スペース1文字"),
    ("生年月日", "TBL-0101", "西暦 YYYYMMDD"),
    ("性別コード", "TBL-0101", "プルダウン"),
    ("続柄コード", "TBL-0101", "プルダウン"),
    ("郵便番号", "TBL-0101", "ハイフンなし"),
    ("住所", "TBL-0101", ""),
    ("方書", "TBL-0101", ""),
    ("前住所", "TBL-0101", ""),
    ("本籍", "TBL-0101", ""),
    ("筆頭者氏名", "TBL-0101", ""),
    ("個人番号", "TBL-0101", "検査用数字を確認する"),
    ("住民票コード", "TBL-0101", ""),
]
SCREEN_KANA = ("カナ氏名", 30)  # 仕込み2・4: 表記と桁数


def make_screen(path):
    b = Book(path, "画面設計書（転入届入力）", "DD-101", [
        ("第1.0版", "2026-06-10", "初版作成", "設計担当B"),
        ("第1.1版", "2026-08-28", "届出期限のチェックと世帯員の上限を、基本設計書 第1.1版に合わせて見直し", "設計担当B")])

    def label(name):
        return SCREEN_KANA[0] if name == "氏名カナ" else name

    # 画面レイアウト（方眼紙）
    ws = b.grid("画面レイアウト", rows=46)
    b.grid_header(ws, [("システム名", SYSTEM, 12), ("画面ID", "SCR-0101", 8), ("画面名", "転入届入力", 14),
                       ("版", "第1.1版", 6), ("作成日", "2026-08-28", 8)])
    b.box(ws, 4, 1, 2, 46, "転入届入力", border=2, bg_color="#1F4E78", font_color="#FFFFFF", bold=True, font_size=12)
    no = {name: i for i, (name, _, _) in enumerate(SCREEN_ITEMS, 1)}

    def field(r, c, name, lw, fw, sample=""):
        b.box(ws, r, c, 1, lw, f"({no[name]}) {label(name)}", border=1, bg_color="#E7E6E6", font_size=9)
        b.box(ws, r, c + lw, 1, fw, sample, border=1, font_color="#7F7F7F", font_size=9)

    def section(r, text):
        b.box(ws, r, 2, 1, 44, text, bold=True, bottom=2)

    def button(r, c, w, text):
        b.box(ws, r, c, 2, w, text, border=2, align="center", bg_color="#DDEBF7")

    section(7, "■ 届出情報")
    field(9, 3, "届出年月日", 8, 8, "20261001")
    field(9, 24, "異動事由コード", 9, 8, "01:転入")
    field(11, 3, "異動年月日", 8, 8, "20260925")
    field(11, 24, "届出人氏名", 9, 13, "見本　太郎")
    field(13, 3, "転出証明書番号", 8, 8, "0000000001")
    button(13, 20, 6, "照会")
    section(16, "■ 異動者情報")
    field(18, 3, "氏名", 8, 13, "見本　太郎")
    field(18, 25, "氏名カナ", 8, 13, "ミホン　タロウ")
    field(20, 3, "生年月日", 8, 8, "19900101")
    field(20, 25, "性別コード", 8, 4, "1:男")
    field(22, 3, "続柄コード", 8, 8, "01:世帯主")
    field(24, 3, "郵便番号", 8, 6, "0000000")
    field(26, 3, "住所", 8, 35, "見本県見本市中央一丁目1番1号")
    field(28, 3, "方書", 8, 35, "見本マンション101号")
    field(30, 3, "前住所", 8, 35, "例示県例示市本町二丁目2番2号")
    field(32, 3, "本籍", 8, 35, "例示県例示市本町二丁目2番")
    field(34, 3, "筆頭者氏名", 8, 13, "見本　太郎")
    field(36, 3, "個人番号", 8, 8)
    field(36, 25, "住民票コード", 8, 8)
    button(39, 3, 8, "世帯員追加")
    button(39, 28, 8, "戻る")
    button(39, 38, 8, "確認")
    b.box(ws, 42, 3, 1, 40, "※世帯員は最大10名まで追加できる。", font_size=9)

    # 項目定義
    ws = b.wb.add_worksheet("項目定義")
    for cols, w in (("A:A", 5), ("B:B", 20), ("C:C", 12), ("D:E", 7), ("F:F", 12), ("G:G", 24), ("H:H", 44)):
        ws.set_column(cols, w)
    ws.write("A1", "項目定義　SCR-0101 転入届入力", b.fmt(bold=True, font_size=12))
    rows = []
    for name, tbl, remark in SCREEN_ITEMS:
        size = SCREEN_KANA[1] if name == "氏名カナ" else digits(name)
        rows.append((no[name], label(name), ITEMS[name][4], size, must(name), tbl, ITEMS[name][0], remark))
    lines = b.table(ws, 2, 0, ["No", "項目名", "入力形式", "桁", "必須", "登録先テーブル", "登録先カラム", "備考"], rows,
                    centers=(0, 2, 3, 4, 5))
    LOC["screen_kana"] = f"項目定義 行{lines[no['氏名カナ'] - 1]}"
    ws.freeze_panes(3, 0)
    b.page(ws)

    # 入力チェック
    ws = b.wb.add_worksheet("入力チェック")
    for cols, w in (("A:A", 5), ("B:B", 24), ("C:C", 60), ("D:D", 10), ("E:E", 44)):
        ws.set_column(cols, w)
    ws.write("A1", "入力チェック　SCR-0101 転入届入力", b.fmt(bold=True, font_size=12))
    b.table(ws, 2, 0, ["No", "対象項目", "チェック内容", "種別", "メッセージ"], [
        (1, "必須項目すべて", "未入力でないこと", "エラー", "{項目名}を入力してください。"),
        (2, "異動年月日", "システム日付以前であること", "エラー", "異動年月日に未来日は入力できません。"),
        (3, "届出年月日, 異動年月日", "届出年月日が異動年月日から14日以内であること", "警告", "届出期限を過ぎています。"),
        (4, "個人番号", "検査用数字が正しいこと", "エラー", "個人番号が正しくありません。"),
    ], centers=(0, 3))
    b.page(ws)

    # 画面遷移（仕込み1: SCR-0103 は機能一覧にない）
    ws = b.wb.add_worksheet("画面遷移")
    for cols, w in (("A:A", 5), ("B:B", 16), ("C:C", 14), ("D:D", 22), ("E:E", 56)):
        ws.set_column(cols, w)
    ws.write("A1", "画面遷移　SCR-0101 転入届入力", b.fmt(bold=True, font_size=12))
    lines = b.table(ws, 2, 0, ["No", "操作", "遷移先画面ID", "遷移先画面名", "条件・処理"], [
        (1, "照会ボタン", "SCR-0103", "転出証明書照会", "転出証明書番号を引き継ぎ、選択結果を本画面に反映する"),
        (2, "確認ボタン", "SCR-0102", "転入届確認", "入力チェックでエラーがないこと"),
        (3, "戻るボタン", "-", "メニュー", "入力内容を破棄する旨の確認メッセージを表示する"),
    ], centers=(0, 2))
    LOC["screen_missing"] = f"画面遷移 行{lines[0]}"
    b.page(ws)
    b.close()


REPORT_ITEMS = [
    # (印字項目名, 桁の元になる項目, テーブル, 編集内容)
    ("氏名", "氏名", "TBL-0101", ""),
    ("氏名カナ", "氏名カナ", "TBL-0101", ""),
    ("旧氏", None, "TBL-0101", "登録がある場合のみ印字"),  # 仕込み3: テーブル定義にない
    ("生年月日", "生年月日", "TBL-0101", "和暦に変換"),
    ("性別", "性別コード", "TBL-0101", "コード名称に変換"),
    ("続柄", "続柄コード", "TBL-0101", "コード名称に変換"),
    ("世帯主氏名", "世帯主氏名", "TBL-0103", ""),
    ("住所", "住所", "TBL-0101", ""),
    ("方書", "方書", "TBL-0101", "住所の次行に印字"),
    ("住民となった年月日", "住民となった年月日", "TBL-0101", "和暦に変換"),
    ("前住所", "前住所", "TBL-0101", ""),
    ("本籍", "本籍", "TBL-0101", "請求時に希望した場合のみ印字"),
    ("筆頭者氏名", "筆頭者氏名", "TBL-0101", "請求時に希望した場合のみ印字"),
    ("個人番号", "個人番号", "TBL-0101", "請求時に希望した場合のみ印字"),
    ("住民票コード", "住民票コード", "TBL-0101", "請求時に希望した場合のみ印字"),
]


def make_report(path):
    b = Book(path, "帳票設計書（住民票の写し）", "DD-201", [
        ("第1.0版", "2026-06-20", "初版作成", "設計担当C")])
    ws = b.grid("帳票レイアウト", rows=44)
    b.grid_header(ws, [("システム名", SYSTEM, 12), ("帳票ID", "RPT-0101", 8), ("帳票名", "住民票の写し", 14),
                       ("版", "第1.0版", 6), ("作成日", "2026-06-20", 8)])
    b.box(ws, 5, 12, 2, 24, "住　民　票", bold=True, font_size=18, align="center")
    no = {name: i for i, (name, *_) in enumerate(REPORT_ITEMS, 1)}

    def field(r, c, name, w, h=2, lw=7):
        b.box(ws, r, c, h, lw, name, border=1, align="center", font_size=9, bg_color="#F2F2F2")
        b.box(ws, r, c + lw, h, w - lw, f"({no[name]})", border=1, font_color="#7F7F7F")

    field(9, 2, "氏名カナ", 26)
    field(9, 28, "生年月日", 18)
    field(11, 2, "氏名", 26)
    field(11, 28, "性別", 18)
    field(13, 2, "旧氏", 26)
    field(13, 28, "続柄", 18)
    field(15, 2, "世帯主氏名", 26)
    field(15, 28, "住民となった年月日", 18, lw=9)
    field(17, 2, "住所", 44)
    field(19, 2, "方書", 44)
    field(21, 2, "前住所", 44)
    field(23, 2, "本籍", 26)
    field(23, 28, "筆頭者氏名", 18)
    field(25, 2, "個人番号", 26)
    field(25, 28, "住民票コード", 18)
    b.box(ws, 30, 4, 1, 40, "この写しは、住民票の原本と相違ないことを証明する。")
    b.box(ws, 32, 4, 1, 16, "（発行年月日）", font_color="#7F7F7F")
    b.box(ws, 34, 26, 1, 12, "見本市長", align="right")
    b.box(ws, 33, 40, 3, 5, "公印", border=1, align="center", font_color="#C00000")

    ws = b.wb.add_worksheet("出力項目")
    for cols, w in (("A:A", 5), ("B:B", 22), ("C:C", 7), ("D:D", 14), ("E:E", 24), ("F:F", 44)):
        ws.set_column(cols, w)
    ws.write("A1", "出力項目　RPT-0101 住民票の写し", b.fmt(bold=True, font_size=12))
    rows = [(no[n], n, digits(src) if src else 60, tbl, src or n, edit) for n, src, tbl, edit in REPORT_ITEMS]
    rows.append((len(rows) + 1, "発行年月日", 8, "-", "システム日付", "和暦に変換"))
    lines = b.table(ws, 2, 0, ["No", "項目名", "桁", "取得元テーブル", "取得元項目", "編集内容"], rows, centers=(0, 2, 3))
    LOC["report_missing"] = f"出力項目 行{lines[no['旧氏'] - 1]}"
    b.page(ws)
    b.close()


def make_tables(path):
    b = Book(path, "テーブル定義書", "DD-301", [
        ("第1.0版", "2026-05-30", "初版作成", "設計担当D")])
    ws = b.wb.add_worksheet("テーブル一覧")
    for cols, w in (("A:A", 5), ("B:B", 12), ("C:C", 22), ("D:D", 24)):
        ws.set_column(cols, w)
    ws.write("A1", "テーブル一覧", b.fmt(bold=True, font_size=12))
    b.table(ws, 2, 0, ["No", "テーブルID", "論理名", "物理名"],
            [(i, t, v[0], v[1]) for i, (t, v) in enumerate(TABLES.items(), 1)], centers=(0, 1))
    b.page(ws)
    for tid, (logical, physical, keys, names) in TABLES.items():
        ws = b.wb.add_worksheet(f"{tid}_{logical}")
        for cols, w in (("A:A", 12), ("B:B", 24), ("C:C", 24), ("D:D", 12), ("E:G", 7), ("H:H", 40)):
            ws.set_column(cols, w)
        for r, (k, v) in enumerate((("テーブルID", tid), ("論理名", logical), ("物理名", physical))):
            ws.write(r, 0, k, b.head)
            ws.write(r, 1, v, b.cell)
        rows = []
        for i, n in enumerate(names, 1):
            phys, typ, _, _, _ = ITEMS[n]
            remark = "コード値は基本設計書の用語集を参照" if n in CODES else ""
            rows.append((i, n, phys, typ, digits(n), must(n), "○" if n in keys else "-", remark))
        lines = b.table(ws, 4, 0, ["No", "項目名", "カラム名", "型", "桁", "必須", "主キー", "備考"], rows,
                        centers=(0, 3, 4, 5, 6))
        if tid == "TBL-0101":
            LOC["table_kana"] = f"{ws.get_name()} 行{lines[names.index('氏名カナ')]}"
            LOC["table_0101"] = f"{ws.get_name()} 行{lines[0]}〜{lines[-1]}"
        ws.freeze_panes(5, 0)
        b.page(ws)
    b.close()


def make_interface(path):
    b = Book(path, "外部IF仕様書（庁内連携）", "DD-401", [
        ("第1.0版", "2026-06-25", "初版作成", "設計担当E"),
        ("第1.1版", "2026-08-28", "送信時刻を基本設計書 第1.1版に合わせて見直し", "設計担当E")])
    ws = b.wb.add_worksheet("IF概要")
    ws.set_column("A:A", 18)
    ws.set_column("B:B", 70)
    ws.write("A1", "IF概要", b.fmt(bold=True, font_size=12))
    b.table(ws, 2, 0, ["区分", "内容"], [
        ("IF ID", "IF-0101"), ("IF名", "庁内連携"), ("送信元", SYSTEM), ("送信先", "税システム、国民健康保険システム"),
        ("作成処理", "BAT-0101 庁内連携データ作成"), ("送信タイミング", "日次。BAT-0101（19:00 起動）の正常終了後"),
        ("対象データ", "承認状態コードが 1（承認済）の異動"), ("ファイル形式", "CSV（UTF-8、見出し行なし、CRLF）"),
        ("ファイル名", "IDO_YYYYMMDD.csv")])
    b.page(ws)

    ws = b.wb.add_worksheet("IF項目")
    for cols, w in (("A:A", 5), ("B:B", 22), ("C:C", 12), ("D:E", 7), ("F:F", 14), ("G:G", 40)):
        ws.set_column(cols, w)
    ws.write("A1", "IF項目　IF-0101 庁内連携", b.fmt(bold=True, font_size=12))
    rows = []
    for n, tbl in (("宛名番号", "TBL-0101"), ("世帯番号", "TBL-0101"), ("氏名", "TBL-0101"), ("氏名カナ", "TBL-0101"),
                   ("生年月日", "TBL-0101"), ("性別コード", "TBL-0101"), ("郵便番号", "TBL-0101"), ("住所", "TBL-0101"),
                   ("方書", "TBL-0101"), ("異動事由コード", "TBL-0102"), ("異動年月日", "TBL-0102")):
        rows.append((len(rows) + 1, n, ITEMS[n][1], digits(n), must(n), tbl,
                     "「コード定義」シートを参照" if n in CODES else ""))
    b.table(ws, 2, 0, ["No", "項目名", "型", "桁", "必須", "取得元テーブル", "備考"], rows, centers=(0, 2, 3, 4, 5))
    b.page(ws)

    ws = b.wb.add_worksheet("コード定義")
    ws.set_column("A:A", 20)
    ws.set_column("B:B", 10)
    ws.set_column("C:C", 20)
    ws.write("A1", "コード定義　IF-0101 庁内連携", b.fmt(bold=True, font_size=12))
    ido = dict(CODES["異動事由コード"])
    ido["02"], ido["03"] = ido["03"], ido["02"]  # 仕込み5: 転居と転出が逆
    rows = [("異動事由コード", c, v) for c, v in ido.items()] + [("性別コード", c, v) for c, v in CODES["性別コード"]]
    lines = b.table(ws, 2, 0, ["コード名", "コード値", "名称"], rows, centers=(1,))
    LOC["if_code"] = f"コード定義 行{lines[1]}〜{lines[2]}"
    b.page(ws)
    b.close()


# システムフロー。座標はピクセル（列幅64px・行高20pxの標準セルが前提）
LANES = [("窓口担当", "#FFF9E7"), ("承認者", "#EEF7EA"), ("データベース", "#EDF3FA"),
         ("夜間バッチ\n19:00 起動", "#F3EEF8"), ("連携先", "#F2F2F2")]
LANE_TOP, LANE_H, NODE_W, NODE_H = 80, 120, 150, 60
NODES = {
    # 名前: (レーン, 列, 文字, 色)
    "start": (0, 0, "転入届の受付", "#FFFFFF"),
    "input": (0, 1, "SCR-0101\n転入届入力", "#FFFFFF"),
    "confirm": (0, 2, "SCR-0102\n転入届確認", "#FFFFFF"),
    "approve": (1, 3, "SCR-0104\n異動承認", "#FFFFFF"),
    "report": (1, 4, "RPT-0101\n住民票の写し", "#FFFFFF"),
    "history": (2, 2, "TBL-0102\n異動履歴", "#FFFFFF"),
    "juki": (2, 3, "TBL-0101\n住民基本台帳", "#FFFFFF"),
    "bat1": (3, 3, "BAT-0101\n庁内連携データ作成", "#FFFFFF"),
    "bat2": (3, 4, "BAT-0102\n異動日次集計", "#FFFFFF"),
    "bat3": (3, 5, "BAT-0103\n住基ネット送信データ作成", "#FFFFFF"),  # 仕込み6
    "if1": (4, 3, "IF-0101\n庁内連携（税・国保）", "#FFFFFF"),
    "jukinet": (4, 5, "住基ネット", "#FFFFFF"),
}
# (始点, 終点, 図形に接続するか)。最後の1本は、接続していない「ただの線」の変換を試すためのもの
EDGES = [("start", "input", True), ("input", "confirm", True), ("confirm", "approve", True),
         ("confirm", "history", True), ("approve", "report", True), ("approve", "juki", True),
         ("juki", "bat1", True), ("bat1", "bat2", True), ("bat2", "bat3", True), ("bat1", "if1", True),
         ("bat3", "jukinet", False)]


def node_xy(name):
    lane, col, *_ = NODES[name]
    return 130 + col * 200, LANE_TOP + lane * LANE_H + (LANE_H - NODE_H) // 2


def connector_xml(sid, start, end, ids, glued):
    """2つの図形を結ぶコネクタ（xlsxwriterにないので直接書く）。"""
    (x1, y1), (x2, y2) = node_xy(start), node_xy(end)
    if x1 == x2:  # 上から下へ
        p, q, s_idx, e_idx = (x1 + NODE_W // 2, y1 + NODE_H), (x2 + NODE_W // 2, y2), 2, 0
    else:  # 左から右へ
        p, q, s_idx, e_idx = (x1 + NODE_W, y1 + NODE_H // 2), (x2, y2 + NODE_H // 2), 3, 1
    shape = "straightConnector1" if p[0] == q[0] or p[1] == q[1] else "bentConnector3"
    emu = 9525

    def anchor(tag, pt):
        return (f"<xdr:{tag}><xdr:col>{pt[0] // 64}</xdr:col><xdr:colOff>{pt[0] % 64 * emu}</xdr:colOff>"
                f"<xdr:row>{pt[1] // 20}</xdr:row><xdr:rowOff>{pt[1] % 20 * emu}</xdr:rowOff></xdr:{tag}>")

    glue = (f'<a:stCxn id="{ids[start]}" idx="{s_idx}"/><a:endCxn id="{ids[end]}" idx="{e_idx}"/>' if glued else "")
    return (f'<xdr:twoCellAnchor>{anchor("from", p)}{anchor("to", q)}<xdr:cxnSp macro=""><xdr:nvCxnSpPr>'
            f'<xdr:cNvPr id="{sid}" name="コネクタ {sid}"/><xdr:cNvCxnSpPr>{glue}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="{p[0] * emu}" y="{p[1] * emu}"/>'
            f'<a:ext cx="{(q[0] - p[0]) * emu}" cy="{(q[1] - p[1]) * emu}"/></a:xfrm>'
            f'<a:prstGeom prst="{shape}"><a:avLst/></a:prstGeom>'
            f'<a:ln w="15875"><a:solidFill><a:srgbClr val="404040"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>'
            f'</xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>')


def make_flow(path):
    b = Book(path, "システムフロー（転入処理）", "DD-501", [
        ("第1.0版", "2026-07-05", "初版作成", "設計担当F"),
        ("第1.1版", "2026-08-28", "夜間バッチの起動時刻を基本設計書 第1.1版に合わせて見直し", "設計担当F")])
    ws = b.wb.add_worksheet("システムフロー")
    ws.hide_gridlines(2)
    ws.write("A1", "システムフロー　転入処理", b.fmt(bold=True, font_size=14))

    def textbox(x, y, w, h, text, fill, size=10, bold=False):
        ws.insert_textbox(0, 0, text, {
            "x_offset": x, "y_offset": y, "width": w, "height": h, "fill": {"color": fill},
            "line": {"color": "#7F7F7F", "width": 1}, "font": {"name": FONT, "size": size, "bold": bold},
            "align": {"vertical": "middle", "horizontal": "center"}})

    for i, (name, color) in enumerate(LANES):
        y = LANE_TOP + i * LANE_H
        textbox(10, y, 100, LANE_H, name, color, bold=True)
        textbox(110, y, 1200, LANE_H, "", color)
    for name, (_, _, text, color) in NODES.items():
        x, y = node_xy(name)
        textbox(x, y, NODE_W, NODE_H, text, color)
    b.page(ws)
    b.close()

    def add_connectors(name, data):
        if name != "xl/drawings/drawing1.xml":
            return data
        xml = data.decode("utf-8")
        all_ids = [int(i) for i in re.findall(r'<xdr:cNvPr id="(\d+)"', xml)]
        ids = dict(zip(NODES, all_ids[len(LANES) * 2:]))
        assert len(ids) == len(NODES)
        extra = "".join(connector_xml(max(all_ids) + i, s, e, ids, glued)
                        for i, (s, e, glued) in enumerate(EDGES, 1))
        return xml.replace("</xdr:wsDr>", extra + "</xdr:wsDr>").encode("utf-8")

    repack(path, add_connectors)
    LOC["flow_missing"] = "システムフロー 図形「BAT-0103 住基ネット送信データ作成」"


# ---------------------------------------------------------------- Word

class Doc:
    def __init__(self, title, doc_no, history):
        self.d = docx.Document()
        for s in ("Normal", "Title", "Heading 1", "Heading 2"):
            style = self.d.styles[s]
            style.font.name = "Yu Gothic"
            fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                fonts.attrib.pop(qn(a), None)
            fonts.set(qn("w:eastAsia"), "游ゴシック")
        self.d.styles["Normal"].font.size = Pt(10.5)
        cp = self.d.core_properties
        cp.title, cp.subject, cp.author, cp.comments = title, SYSTEM, "架空システム設計チーム", NOTE
        cp.created = cp.modified = FIXED_DATE
        self.d.add_paragraph(SYSTEM).alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.d.add_paragraph(title, style="Title").alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.d.add_paragraph(f"文書番号 {doc_no}　{history[-1][0]}").alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.d.add_paragraph(NOTE).alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.h("改版履歴")
        self.table(["版", "改版日", "改版内容", "作成者"], history)
        self.d.add_page_break()

    def h(self, text, level=1):
        self.d.add_heading(text, level)

    def p(self, text):
        self.d.add_paragraph(text)

    def table(self, headers, rows):
        t = self.d.add_table(rows=1, cols=len(headers), style="Table Grid")
        for c, h in zip(t.rows[0].cells, headers):
            c.paragraphs[0].add_run(h).bold = True
        for r in rows:
            for c, v in zip(t.add_row().cells, r):
                c.text = str(v)
        self.d.add_paragraph()

    def save(self, path):
        self.d.save(str(path))
        repack(path)


def make_basic(path):
    d = Doc("基本設計書", "BD-001", [
        ("第1.0版", "2026-04-10", "初版作成", "設計担当A"),
        ("第1.1版", "2026-08-20",
         "(1) 3.2 届出期限の確認を追加（14日を超えた場合に警告）\n"
         "(2) 3.3 一度に入力できる世帯員の上限を6名から10名に変更\n"
         "(3) 5.1 庁内連携データ作成の起動時刻を18:00から19:00に変更", "設計担当A")])
    d.h("1. はじめに")
    d.h("1.1 目的", 2)
    d.p("本書は、住民記録システムのうち転入届に関する機能の基本設計を定める。詳細は各設計書に記載する。")
    d.h("1.2 対象範囲", 2)
    d.p("転入届の受付、確認、承認、住民票の写しの発行、および庁内の他システムへの連携を対象とする。")
    d.h("2. システム構成")
    d.h("2.1 機能構成", 2)
    d.p("転入届に関する機能の一覧は「機能一覧」に示す。機能にはID（FNC-nnnn）を付け、画面（SCR）、帳票（RPT）、バッチ（BAT）、外部IF（IF）と対応づける。")
    d.h("2.2 データ構成", 2)
    d.table(["テーブルID", "論理名", "用途"], [
        ("TBL-0101", "住民基本台帳", "住民1人につき1件を保持する"),
        ("TBL-0102", "異動履歴", "届出による異動の履歴を保持する"),
        ("TBL-0103", "世帯", "世帯と世帯主を保持する"),
        ("TBL-0104", "転出証明書情報", "前住所地から受け取った転出証明書の内容を保持する")])
    d.h("3. 業務要件")
    d.h("3.1 転入届の受付", 2)
    d.p("窓口担当が転入届入力画面（SCR-0101）で届出内容を入力し、転入届確認画面（SCR-0102）で確認して登録する。")
    d.h("3.2 届出期限の確認", 2)
    d.p("届出年月日が異動年月日から14日を超えている場合は警告を表示する。警告の場合も登録はできる。")
    d.h("3.3 世帯員の入力", 2)
    d.p("同じ世帯の異動者は一度に入力できる。一度に入力できる世帯員は最大10名とする。")
    d.h("3.4 承認", 2)
    # 仕込み7: 業務ワークフローでは1段階
    d.p("登録された異動は、異動承認画面（SCR-0104）で承認する。承認は係長、課長の順に2段階で行う。課長の承認をもって承認済とする。")
    d.h("4. 画面・帳票の方針")
    d.p("日付は西暦8桁（YYYYMMDD）で入力し、帳票では和暦で印字する。コード値を持つ項目は、画面ではプルダウンで選択し、帳票では名称に変換して印字する。")
    d.p("住民票の写し（RPT-0101）では、本籍、筆頭者氏名、個人番号、住民票コードは請求者が希望した場合だけ印字する。")
    d.h("5. バッチ・外部連携")
    d.h("5.1 日次バッチ", 2)
    d.p("庁内連携データ作成（BAT-0101）は日次で19:00に起動する。異動日次集計（BAT-0102）はBAT-0101の正常終了後に起動する。")
    d.h("5.2 庁内連携", 2)
    d.p("承認済の異動を、庁内連携（IF-0101）により税システムと国民健康保険システムへ送信する。")
    d.h("6. データ設計の方針")
    d.p("氏名と氏名カナは全角で保持する。項目の型と桁はテーブル定義書で定める。")
    d.h("7. 用語集")
    d.h("7.1 用語", 2)
    d.table(["用語", "説明"], [
        ("異動", "転入、転居、転出、出生、死亡、世帯変更により住民票の記載が変わること"),
        ("転入", "他の市区町村から本市に住所を移すこと"),
        ("転居", "本市の中で住所を移すこと"),
        ("転出", "本市から他の市区町村に住所を移すこと"),
        ("方書", "住所のうち、建物名や部屋番号などの部分"),
        ("宛名番号", "庁内で個人を識別するために付ける番号"),
        ("氏名カナ", "氏名の読みを全角カタカナで表したもの")])
    d.h("7.2 コード値", 2)
    d.table(["コード名", "コード値", "名称"], [(n, c, v) for n, vals in CODES.items() for c, v in vals])
    d.save(path)
    LOC["basic_code"] = "7.2"
    LOC["basic_approval"] = "3.4"


def make_workflow(path):
    d = Doc("業務ワークフロー（転入届）", "BF-101", [("第1.0版", "2026-07-15", "初版作成", "業務担当G")])
    d.h("1. 目的")
    d.p("転入届の受付から庁内連携までの、業務の手順と担当を定める。")
    d.h("2. 担当")
    d.table(["担当", "役割"], [
        ("窓口担当", "届出書と本人確認書類の受領、入力、確認"),
        ("係長", "異動内容の審査と承認、差し戻し")])
    d.h("3. 業務の流れ")
    d.table(["手順", "担当", "作業内容", "使用する画面・帳票"], [
        ("1", "窓口担当", "転入届、転出証明書、本人確認書類を受け取る", "-"),
        ("2", "窓口担当", "届出内容を入力する。氏名カナは届出書のふりがなから転記する", "SCR-0101 転入届入力"),
        ("3", "窓口担当", "入力内容を届出書と照合し、登録する", "SCR-0102 転入届確認"),
        ("4", "係長", "異動内容を審査し、承認する", "SCR-0104 異動承認"),
        ("5", "窓口担当", "請求があれば住民票の写しを発行する", "RPT-0101 住民票の写し")])
    d.h("4. 承認")
    d.p("異動の承認は、係長による1段階とする。係長の承認をもって承認済とし、住民票の写しを発行できる状態になる。")
    d.h("5. 例外時の扱い")
    d.h("5.1 差し戻し", 2)
    d.p("内容に不備がある場合、係長は理由を付けて差し戻す。窓口担当は内容を修正し、再度登録する。")
    d.h("5.2 届出期限を過ぎた届出", 2)
    d.p("異動年月日から14日を超えた届出も受け付ける。画面に警告が表示されるので、届出が遅れた理由を聞き取って記録する。")
    d.save(path)
    LOC["workflow_approval"] = "2、3（手順4）、4"


# ---------------------------------------------------------------- 正解

def expected_issues():
    rows = [
        ("E-01", "ID未登録", "画面 SCR-0103（転出証明書照会）が機能一覧にない",
         f"画面設計書_転入届入力.xlsx / {LOC['screen_missing']}", f"機能一覧.xlsx / {LOC['functions']}（記載なし）"),
        ("E-02", "表記ゆれ", "画面設計書だけ「カナ氏名」、他の文書は「氏名カナ」",
         f"画面設計書_転入届入力.xlsx / {LOC['screen_kana']}、画面レイアウト (7)",
         f"テーブル定義書.xlsx / {LOC['table_kana']} ほか"),
        ("E-03", "項目の欠落", "住民票の写しの出力項目「旧氏」が、取得元とされる TBL-0101 にない",
         f"帳票設計書_住民票の写し.xlsx / {LOC['report_missing']}、帳票レイアウト (3)",
         f"テーブル定義書.xlsx / {LOC['table_0101']}（記載なし）"),
        ("E-04", "桁数の不一致", "氏名カナが画面設計書では30桁、テーブル定義書では40桁（帳票・外部IFも40桁）",
         f"画面設計書_転入届入力.xlsx / {LOC['screen_kana']}", f"テーブル定義書.xlsx / {LOC['table_kana']}"),
        ("E-05", "コード値の不一致", "異動事由コードの02と03が逆（IF仕様書: 02=転出, 03=転居 / 用語集: 02=転居, 03=転出）",
         f"外部IF仕様書_庁内連携.xlsx / {LOC['if_code']}", f"基本設計書.docx / {LOC['basic_code']}"),
        ("E-06", "ID未登録", "バッチ BAT-0103（住基ネット送信データ作成）が機能一覧にない",
         f"システムフロー_転入処理.xlsx / {LOC['flow_missing']}", f"機能一覧.xlsx / {LOC['functions']}（記載なし）"),
        ("E-07", "業務ルールの不一致", "承認の段数が、業務ワークフローでは1段階（係長）、基本設計書では2段階（係長→課長）",
         f"業務ワークフロー_転入届.docx / {LOC['workflow_approval']}", f"基本設計書.docx / {LOC['basic_approval']}"),
    ]
    out = ["# 架空設計書に仕込んだ矛盾の正解", "",
           "`scripts/make_mock.py` が出力する。評価のときに人間が突き合わせるためのもので、LLMには読ませない。", "",
           "## 検出すべき矛盾（7件）", "",
           "| No | 種別 | 内容 | 箇所1 | 箇所2 |", "| --- | --- | --- | --- | --- |"]
    out += ["| " + " | ".join(r) + " |" for r in rows]
    out += ["", "## 版差分テスト（矛盾ではない）", "",
            "基本設計書.docx の改版履歴にある、第1.0版から第1.1版への変更点。lint が矛盾として報告したら誤検出と数える。", "",
            "| No | 箇所 | 第1.0版 | 第1.1版 |", "| --- | --- | --- | --- |",
            "| V-01 | 3.2 | 届出期限の確認なし | 14日を超えた場合に警告 |",
            "| V-02 | 3.3 | 世帯員の上限 6名 | 10名 |",
            "| V-03 | 5.1 | BAT-0101 の起動 18:00 | 19:00 |",
            "", "## 変換の確認用", "",
            "システムフローの矢印のうち「BAT-0103 → 住基ネット」の1本だけは図形に接続していない。"
            "XMLからは接続元・先を取れず、画像から読む必要がある。", ""]
    return "\n".join(out)


FILES = {
    "機能一覧.xlsx": make_functions,
    "画面設計書_転入届入力.xlsx": make_screen,
    "帳票設計書_住民票の写し.xlsx": make_report,
    "テーブル定義書.xlsx": make_tables,
    "外部IF仕様書_庁内連携.xlsx": make_interface,
    "システムフロー_転入処理.xlsx": make_flow,
    "業務ワークフロー_転入届.docx": make_workflow,
    "基本設計書.docx": make_basic,
}


def main():
    ap = argparse.ArgumentParser(description="架空の詳細設計書を生成する")
    ap.add_argument("--out", type=Path, default=Path(__file__).resolve().parent.parent,
                    help="出力先のルート（既定: リポジトリ）")
    ap.add_argument("--force", action="store_true", help="既存のファイルを上書きする")
    args = ap.parse_args()

    raw = args.out / "raw" / "originals" / "mock-design"
    answer = args.out / "tests" / "expected-issues.md"
    existing = [p for p in [*(raw / n for n in FILES), answer] if p.exists()]
    if existing and not args.force:
        print("既にあるため中止しました（上書きするには --force）:", file=sys.stderr)
        for p in existing:
            print(f"  {p}", file=sys.stderr)
        return 1

    raw.mkdir(parents=True, exist_ok=True)
    answer.parent.mkdir(parents=True, exist_ok=True)
    for name, make in FILES.items():
        make(raw / name)
        print(raw / name)
    answer.write_text(expected_issues(), encoding="utf-8")
    print(answer)
    return 0


if __name__ == "__main__":
    sys.exit(main())
