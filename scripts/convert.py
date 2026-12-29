#!/usr/bin/env python3
"""原本（xlsx / docx）をMarkdownと画像に変換する。

使い方（人間がターミナルで実行する）:
    .venv/bin/python scripts/convert.py                         # raw/originals/ のすべて
    .venv/bin/python scripts/convert.py raw/originals/mock-design/機能一覧.xlsx
    .venv/bin/python scripts/convert.py --out /tmp/x            # 別の場所に試し出力

出力:
    raw/md/<原本の場所>/<原本名>/NN_<シート名または章>.md
    raw/images/<原本の場所>/<原本名>/NN_<シート名>-<ページ>.png

シートの種類は自動で判定する:
    table  表形式   … Excelの行番号と列記号を付けたMarkdown表
    grid   方眼紙   … 「セル番地: 値」の列挙 ＋ 画像
    shape  図形あり … 図形の文字と接続関係 ＋ セルの値 ＋ 画像
"""

import argparse
import datetime
import json
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
from markitdown import MarkItDown
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
ORIGINALS = ROOT / "raw" / "originals"
NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/package/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}
GRID_MAX_WIDTH = 4.5   # この幅以下の列を「方眼紙の升目」とみなす
GRID_MIN_COLUMNS = 15  # 升目がこの数以上並んでいれば方眼紙
DPI = 150
MAC_FONTS = {
    "Hiragino Sans": ["ＭＳ Ｐゴシック", "MS PGothic", "ＭＳ ゴシック", "MS Gothic", "MS UI Gothic", "メイリオ", "Meiryo",
                      "Meiryo UI", "游ゴシック", "Yu Gothic", "Yu Gothic UI"],
    "Hiragino Mincho ProN": ["ＭＳ Ｐ明朝", "MS PMincho", "ＭＳ 明朝", "MS Mincho", "游明朝", "Yu Mincho"],
}


# ---------------------------------------------------------------- 共通

def slug(text):
    """ファイル名に使えない文字と、Obsidianのリンクで困る文字を置き換える。"""
    return re.sub(r'[\s.\\/:*?"<>|#^\[\]]+', "_", text).strip("_") or "無題"


def cell_text(value):
    if isinstance(value, datetime.datetime) and value.time() == datetime.time():
        value = value.date()
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def table_text(value):
    return cell_text(value).replace("|", "\\|").replace("\n", "<br>")


def write_md(path, meta, body):
    """値はJSON形式で書く（YAMLとしても正しく、記号を含んでも壊れない）。"""
    head = "\n".join(f"{k}: {json.dumps(v, ensure_ascii=False)}" for k, v in meta.items())
    path.write_text(f"---\n{head}\n---\n\n{body.rstrip()}\n", encoding="utf-8")


# ---------------------------------------------------------------- Excel

def sheet_parts(z):
    """シート名 → xlsx内のシートXMLのパス。"""
    rels = read_rels(z, "xl/workbook.xml")
    book = ET.fromstring(z.read("xl/workbook.xml"))
    return {s.get("name"): rels[s.get(f"{{{NS['r']}}}id")] for s in book.findall("m:sheets/m:sheet", NS)}


def read_rels(z, part):
    folder, name = posixpath.split(part)
    path = f"{folder}/_rels/{name}.rels"
    if path not in z.namelist():
        return {}
    return {r.get("Id"): posixpath.normpath(posixpath.join(folder, r.get("Target"))).lstrip("/")
            for r in ET.fromstring(z.read(path)).findall("p:Relationship", NS)
            if r.get("TargetMode") != "External"}


def read_shapes(z, sheet_part):
    """シートの図形とコネクタを返す。"""
    shapes, links = [], []
    for target in read_rels(z, sheet_part).values():
        if not target.startswith("xl/drawings/") or not target.endswith(".xml") or "drawing" not in posixpath.basename(target):
            continue
        for anchor in ET.fromstring(z.read(target)):
            start, end = anchor.find("xdr:from", NS), anchor.find("xdr:to", NS)

            def address(node):
                if node is None:
                    return "?"
                return (get_column_letter(int(node.findtext("xdr:col", namespaces=NS)) + 1)
                        + str(int(node.findtext("xdr:row", namespaces=NS)) + 1))

            place = f"{address(start)}:{address(end)}"
            for sp in anchor.iter(f"{{{NS['xdr']}}}sp"):
                lines = ["".join(t.text or "" for t in p.iter(f"{{{NS['a']}}}t"))
                         for p in sp.iterfind("xdr:txBody/a:p", NS)]
                shapes.append({"id": sp.find("xdr:nvSpPr/xdr:cNvPr", NS).get("id"), "place": place,
                               "text": " ".join(s.strip() for s in lines if s.strip())})
            for cx in anchor.iter(f"{{{NS['xdr']}}}cxnSp"):
                s = cx.find("xdr:nvCxnSpPr/xdr:cNvCxnSpPr/a:stCxn", NS)
                e = cx.find("xdr:nvCxnSpPr/xdr:cNvCxnSpPr/a:endCxn", NS)
                line = cx.find("xdr:spPr/a:ln", NS)

                def arrow(tag):
                    node = None if line is None else line.find(f"a:{tag}", NS)
                    return node is not None and node.get("type", "none") != "none"

                links.append({"start": None if s is None else s.get("id"), "end": None if e is None else e.get("id"),
                              "place": place, "head": arrow("headEnd"), "tail": arrow("tailEnd")})
    return shapes, links


def is_grid(ws):
    narrow = 0
    for dim in ws.column_dimensions.values():
        if dim.width and dim.width <= GRID_MAX_WIDTH and not dim.hidden:
            last = min(dim.max or dim.min or 1, ws.max_column)
            narrow += max(0, last - (dim.min or 1) + 1)
    return narrow >= GRID_MIN_COLUMNS


def used_cells(ws):
    """値のあるセルを行ごとに返す: [(行番号, {列番号: 値})]"""
    rows = []
    for row in ws.iter_rows():
        cells = {c.column: c.value for c in row if c.value is not None and cell_text(c.value)}
        if cells:
            rows.append((row[0].row, cells))
    return rows


def body_table(ws):
    """見出し行を推測せず、列記号を見出しにする。見出しが複数段でも崩れない。"""
    rows = used_cells(ws)
    if not rows:
        return "（値のあるセルなし）"
    columns = sorted({c for _, cells in rows for c in cells})
    out = ["「行」と列記号はExcelのもの。空行と空列は省いた。", "",
           "| 行 | " + " | ".join(get_column_letter(c) for c in columns) + " |",
           "| --- |" + " --- |" * len(columns)]
    for number, cells in rows:
        out.append(f"| {number} | " + " | ".join(table_text(cells[c]) if c in cells else "" for c in columns) + " |")
    merged = sorted(str(m) for m in ws.merged_cells.ranges)
    if merged:
        out += ["", "結合セル: " + ", ".join(merged)]
    return "\n".join(out)


def body_cells(ws):
    merged = {(m.min_row, m.min_col): str(m) for m in ws.merged_cells.ranges}
    out = []
    for number, cells in used_cells(ws):
        out.append(f"- 行{number}")
        for c, value in cells.items():
            place = merged.get((number, c), f"{get_column_letter(c)}{number}")
            out.append(f"    - {place}: " + cell_text(value).replace("\n", " / "))
    return "\n".join(out) or "（値のあるセルなし）"


def body_shapes(ws, shapes, links):
    names = {s["id"]: s["text"] or f"（文字なし {s['place']}）" for s in shapes}

    def name(sid):
        return "（接続なし）" if sid is None else names.get(sid, f"（図形ID {sid}）")

    out = ["## 図形", "", "| 位置 | 文字 |", "| --- | --- |"]
    out += [f"| {s['place']} | {table_text(s['text'])} |" for s in shapes if s["text"]]
    joined = [k for k in links if k["start"] and k["end"]]
    loose = [k for k in links if not (k["start"] and k["end"])]
    if joined:
        out += ["", "## 接続", ""]
        for k in joined:
            a, b = name(k["start"]), name(k["end"])
            if k["head"] and not k["tail"]:
                a, b = b, a
            mark = "↔" if k["head"] and k["tail"] else "→" if k["head"] or k["tail"] else "—"
            out.append(f"- {a} {mark} {b}")
    if loose:
        out += ["", "## 接続先が特定できない線", "", "図形に接続されていない。つながりは画像で確認すること。", ""]
        out += [f"- 位置 {k['place']}（始点: {name(k['start'])}、終点: {name(k['end'])}）" for k in loose]
    out += ["", "## セル", "", body_cells(ws)]
    return "\n".join(out)


def only_sheet(src, dst, keep):
    """keep 以外のシートを非表示にした複製を作る。

    非表示でも印刷範囲などの定義名が残っているとPDFに出るので、keep 以外の定義名も外す。
    """
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/workbook.xml":
                for prefix in ("m", "r"):
                    ET.register_namespace("" if prefix == "m" else prefix, NS[prefix])
                book = ET.fromstring(data)
                keep_id = None
                for i, s in enumerate(book.findall("m:sheets/m:sheet", NS)):
                    if s.get("name") == keep:
                        keep_id = str(i)
                        s.attrib.pop("state", None)
                        for view in book.findall("m:bookViews/m:workbookView", NS):
                            view.set("activeTab", str(i))
                            view.set("firstSheet", str(i))
                    else:
                        s.set("state", "hidden")
                names = book.find("m:definedNames", NS)
                if names is not None:
                    for d in list(names):
                        if d.get("localSheetId") not in (None, keep_id):
                            names.remove(d)
                    if len(names) == 0:
                        book.remove(names)
                data = ET.tostring(book, encoding="UTF-8", xml_declaration=True)
            zout.writestr(item, data)


def font_env(tmp):
    """Macのフォントを使うための環境変数を返す。

    LibreOfficeを画面なしで動かすとmacOSのフォントを見つけられず、日本語が空白になる。
    フォントの場所と、Windows用の日本語フォントの代わりを設定ファイルで渡す。
    """
    if sys.platform != "darwin":
        return None
    alias = "".join(
        f'<alias binding="same"><family>{name}</family><prefer><family>{use}</family></prefer></alias>'
        for use, names in MAC_FONTS.items() for name in names)
    conf = tmp / "fonts.conf"
    conf.write_text(
        '<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd"><fontconfig>'
        "<dir>/System/Library/Fonts</dir><dir>/Library/Fonts</dir><dir>~/Library/Fonts</dir>"
        '<cachedir prefix="xdg">fontconfig</cachedir>'
        f"{alias}"
        '<match target="pattern"><test name="lang" compare="contains"><string>ja</string></test>'
        '<edit name="family" mode="append"><string>Hiragino Sans</string></edit></match>'
        "</fontconfig>", encoding="utf-8")
    return {**os.environ, "FONTCONFIG_FILE": str(conf)}


def render(src, sheet, out_prefix):
    """シートをPDF経由でPNGにし、できたファイルを返す。"""
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        only_sheet(src, tmp / "sheet.xlsx", sheet)
        result = subprocess.run(
            ["soffice", f"-env:UserInstallation={(tmp / 'profile').as_uri()}", "--headless",
             "--convert-to", "pdf", "--outdir", str(tmp), str(tmp / "sheet.xlsx")],
            capture_output=True, text=True, timeout=180, env=font_env(tmp))
        if not (tmp / "sheet.pdf").exists():
            raise RuntimeError(f"PDF化に失敗: {src.name} / {sheet}\n{result.stderr}")
        subprocess.run(["pdftoppm", "-png", "-r", str(DPI), str(tmp / "sheet.pdf"), str(tmp / "page")], check=True)
        pages = []
        for i, png in enumerate(sorted(tmp.glob("page*.png")), 1):
            dest = Path(f"{out_prefix}-{i}.png")
            shutil.move(png, dest)
            pages.append(dest)
        return pages


def convert_xlsx(src, md_dir, img_dir, meta, out):
    book = openpyxl.load_workbook(src, data_only=True)
    with zipfile.ZipFile(src) as z:
        parts = sheet_parts(z)
        drawings = {name: read_shapes(z, parts[name]) for name in parts}
    for i, ws in enumerate(book.worksheets, 1):
        shapes, links = drawings[ws.title]
        kind = "shape" if shapes or links else "grid" if is_grid(ws) else "table"
        method = {"table": "openpyxl（表）", "grid": "openpyxl（セル列挙）＋画像", "shape": "図形XML＋openpyxl（セル列挙）＋画像"}[kind]
        name = f"{i:02d}_{slug(ws.title)}"
        images = []
        if kind != "table":
            img_dir.mkdir(parents=True, exist_ok=True)
            images = render(src, ws.title, img_dir / name)
        body = {"table": lambda: body_table(ws), "grid": lambda: body_cells(ws),
                "shape": lambda: body_shapes(ws, shapes, links)}[kind]()
        write_md(md_dir / f"{name}.md",
                 {**meta, "sheet": ws.title, "kind": kind, "method": method,
                  "images": [str(p.relative_to(out)) for p in images]},
                 f"# {ws.title}\n\n{body}")
        print(f"  {kind:5}  {name}.md" + (f"  画像{len(images)}枚" if images else ""))


# ---------------------------------------------------------------- Word

def convert_docx(src, md_dir, img_dir, meta, out):
    """見出し1ごとに1ファイルへ分ける。"""
    text = MarkItDown().convert(str(src)).text_content
    with zipfile.ZipFile(src) as z:
        if any(n.startswith(("word/media/", "word/charts/", "word/diagrams/")) for n in z.namelist()):
            print(f"  注意: {src.name} に図がある。Wordの画像化は未対応なので原本を確認すること", file=sys.stderr)
    for i, part in enumerate(re.split(r"^(?=# )", text, flags=re.M)):
        if not part.strip():
            continue
        match = re.match(r"# (.+)", part)
        chapter = match.group(1).strip() if match else "前付"
        name = f"{i:02d}_{slug(chapter)}"
        write_md(md_dir / f"{name}.md",
                 {**meta, "chapter": chapter, "kind": "word", "method": "MarkItDown", "images": []},
                 part if match else f"# 前付\n\n{part}")
        print(f"  word   {name}.md")


# ---------------------------------------------------------------- 実行

CONVERTERS = {".xlsx": convert_xlsx, ".xlsm": convert_xlsx, ".docx": convert_docx}


def find_sources(paths):
    for path in paths:
        path = path.resolve()
        if not path.is_relative_to(ORIGINALS):
            sys.exit(f"raw/originals/ の外は変換しない: {path}")
        if not path.exists():
            sys.exit(f"見つからない: {path}")
        files = sorted(p for p in path.rglob("*") if p.is_file()) if path.is_dir() else [path]
        for f in files:
            if f.name.startswith((".", "~$")):
                continue
            if f.suffix.lower() in CONVERTERS:
                yield f
            else:
                print(f"対象外の形式なので飛ばした: {f.relative_to(ROOT)}", file=sys.stderr)


def main():
    ap = argparse.ArgumentParser(description="原本をMarkdownと画像に変換する")
    ap.add_argument("paths", nargs="*", type=Path, default=[ORIGINALS], help="原本のファイルまたはフォルダ")
    ap.add_argument("--out", type=Path, default=ROOT, help="出力先のルート（既定: リポジトリ）")
    args = ap.parse_args()
    out = args.out.resolve()

    missing = [c for c in ("soffice", "pdftoppm") if not shutil.which(c)]
    if missing:
        sys.exit("コマンドがない: " + ", ".join(missing) + "（brew で LibreOffice と poppler を入れる）")

    now = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
    failed = 0
    for src in find_sources(args.paths):
        rel = src.relative_to(ORIGINALS).with_suffix("")
        md_dir, img_dir = out / "raw" / "md" / rel, out / "raw" / "images" / rel
        print(src.relative_to(ROOT))
        # 前回の変換結果だけを消す（シート名が変わったときに古いファイルを残さないため）
        for old in [*md_dir.glob("*.md"), *img_dir.glob("*.png")]:
            old.unlink()
        md_dir.mkdir(parents=True, exist_ok=True)
        try:
            CONVERTERS[src.suffix.lower()](
                src, md_dir, img_dir, {"source": str(src.relative_to(ROOT)), "converted_at": now}, out)
        except Exception as e:  # 1ファイルの失敗で残りを止めない
            failed += 1
            print(f"  失敗: {e}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
