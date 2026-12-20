#!/usr/bin/env python3
"""wikiの機械的チェック。標準ライブラリだけで動く（Python 3.8以上）。

使い方:
    python3 scripts/lint.py
    python3 scripts/lint.py --root /tmp/x    # 別の場所のwikiを調べる（動作確認用）

標準出力に「種別<TAB>ファイル<TAB>詳細」を1件1行で出し、件数を標準エラーに出す。
終了コードは、問題の有無によらず最後まで調べられれば 0、調べられなければ 2。

文書間の桁や必須の食い違いは、ここでは見ない（/lint の手順2でLLMが確認する）。
"""

import argparse
import re
import subprocess
import sys
import unicodedata
from pathlib import Path

REQUIRED = ("title", "type", "id", "sources", "updated")
ID_PATTERN = re.compile(r"(?<![A-Za-z0-9])(?:FNC|SCR|RPT|TBL|IF|BAT)-\d{4}(?!\d)")
# [[path]] / [[path|表示名]] / [[path#見出し]]。表の中では | が \| と書かれる
LINK_PATTERN = re.compile(r"\[\[([^\[\]|#\\]*)(?:#[^\[\]|\\]*)?(?:\\?\|[^\[\]]*)?\]\]")
# 出典として認める位置: 行番号、セル番地、章節番号、番号のない章
PLACE_PATTERN = re.compile(
    r"行\s*\d+|\d+\s*行|(?<![A-Za-z0-9])[A-Z]{1,3}\d+(?![A-Za-z0-9])"
    r"|^\s*第?\s*\d+(?:\.\d+)*(?![\d_])|改版履歴|前付")
INDEX, LOG, OVERVIEW = "index", "log", "overview"


def nfc(text):
    return unicodedata.normalize("NFC", text)


def strip_code(text):
    """コードブロックと `...` の中は、書式の説明なので調べない。"""
    text = re.sub(r"^(```+|~~~+).*?^\1[ \t]*$", "", text, flags=re.S | re.M)
    return re.sub(r"`[^`\n]*`", "", text)


def parse_frontmatter(text):
    """(frontmatterの辞書, 本文) を返す。frontmatterがなければ (None, 全文)。"""
    match = re.match(r"---[ \t]*\n(.*?)^---[ \t]*(?:\n|\Z)", text, flags=re.S | re.M)
    if not match:
        return None, text
    meta, key = {}, None
    for line in match.group(1).splitlines():
        pair = re.match(r"([A-Za-z_][\w-]*)\s*:\s*(.*)$", line)
        if pair:
            key = pair.group(1)
            meta[key] = pair.group(2).strip().strip("\"'")
        elif key and re.match(r"\s*-\s+\S", line):  # 複数行で書かれたリスト
            meta[key] += line.strip()
    return meta, text[match.end():]


def citation_place(rest):
    """出典リンクの直後の（…）の中身を返す。括弧の入れ子に対応する。"""
    rest = rest.lstrip(" 　")
    if not rest or rest[0] not in "（(":
        return None
    depth = 0
    for i, ch in enumerate(rest):
        if ch in "（(":
            depth += 1
        elif ch in "）)":
            depth -= 1
            if depth == 0:
                return rest[1:i]
        elif ch == "\n":
            return None
    return None


class Page:
    def __init__(self, path, wiki):
        self.file = nfc(path.relative_to(wiki.parent).as_posix())
        self.name = nfc(path.relative_to(wiki).with_suffix("").as_posix())
        self.meta, body = parse_frontmatter(nfc(path.read_text(encoding="utf-8")))
        self.body = strip_code(body)
        self.links = [m.group(1).strip() for m in LINK_PATTERN.finditer(self.body)]
        self.id = ((self.meta or {}).get("id") or "").upper()


def target_name(link):
    return link[:-3] if link.endswith(".md") else link


def check_wiki(root):
    wiki = root / "wiki"
    pages = [Page(p, wiki) for p in sorted(wiki.rglob("*.md"))]
    names = {p.name for p in pages}
    # log.md は追記専用で直せないので、調べる対象にもリンク元にも数えない
    checked = [p for p in pages if p.name != LOG]
    contents = [p for p in checked if p.name != INDEX]

    for p in checked:
        for link in sorted(set(p.links)):
            if not link or target_name(link) in names:  # 空は同じページ内の見出しへのリンク
                continue
            if Path(link).suffix not in ("", ".md") and ((wiki / link).exists() or (root / link).exists()):
                continue  # 画像など
            yield "リンク切れ", p.file, "[[{}]]".format(link)

    linked = {target_name(link) for p in contents for link in p.links if target_name(link) != p.name}
    for p in contents:
        if p.name != OVERVIEW and p.name not in linked:
            yield "孤立ページ", p.file, "他のページからリンクされていない"

    listed = {target_name(link) for p in pages if p.name == INDEX for link in p.links}
    for p in contents:
        if p.name not in listed:
            yield "index未掲載", p.file, "index.md に [[{}]] がない".format(p.name)

    for p in contents:
        if p.meta is None:
            yield "frontmatter欠落", p.file, "frontmatterがない"
            continue
        missing = [k for k in REQUIRED if not p.meta.get(k)]
        if missing:
            yield "frontmatter欠落", p.file, ", ".join(missing)

    owners = {}
    for p in contents:
        if p.id:
            owners.setdefault(p.id, []).append(p.file)
    for page_id, files in sorted(owners.items()):
        if len(files) > 1:
            yield "ID重複", files[0], "{} が次のページにもある: {}".format(page_id, ", ".join(files[1:]))

    mentions = {}
    for p in checked:
        for found in sorted(set(ID_PATTERN.findall(p.body))):
            mentions.setdefault(found, []).append(p.file)
    for found, files in sorted(mentions.items()):
        if found not in owners:
            more = "（ほか{}ページ）".format(len(files) - 1) if len(files) > 1 else ""
            yield "ID未登録", files[0], "{} のページがない{}".format(found, more)

    for p in contents:
        if p.name.startswith("sources/"):
            continue
        for m in LINK_PATTERN.finditer(p.body):
            if not m.group(1).strip().startswith("sources/"):
                continue
            place = citation_place(p.body[m.end():])
            if place is None or not PLACE_PATTERN.search(place):
                yield "出典の粒度不足", p.file, "{}{}".format(
                    m.group(0), "（{}）".format(place) if place is not None else " の後に行・章節がない")


def check_raw(root):
    result = subprocess.run(
        ["git", "status", "--porcelain", "-z", "--no-renames", "--untracked-files=all", "--", "raw/originals/"],
        cwd=str(root), stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    if result.returncode != 0:
        raise RuntimeError("git status に失敗: " + result.stderr.decode("utf-8", "replace").strip())
    for entry in result.stdout.decode("utf-8").split("\0"):
        if entry:
            state = entry[:2]
            label = "未コミットの追加" if state == "??" or "A" in state else "削除" if "D" in state else "変更"
            yield "raw改変", nfc(entry[3:]), label


def main():
    ap = argparse.ArgumentParser(description="wikiの機械的チェック")
    ap.add_argument("--root", type=Path, default=Path(__file__).resolve().parent.parent,
                    help="wiki/ と raw/ があるフォルダ（既定: リポジトリ）")
    root = ap.parse_args().root.resolve()
    if not (root / "wiki").is_dir():
        print("wiki/ がない: {}".format(root), file=sys.stderr)
        return 2
    try:
        issues = [*check_wiki(root), *check_raw(root)]
    except (OSError, UnicodeDecodeError, RuntimeError) as e:
        print("調べられなかった: {}".format(e), file=sys.stderr)
        return 2
    for issue in issues:
        print("\t".join(re.sub(r"[\t\n]+", " ", part) for part in issue))
    print("{}件".format(len(issues)), file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())
