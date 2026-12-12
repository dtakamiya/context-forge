"""MD出力の規約（変換器が足した文言と原文を区別するための唯一の定義）。

- 出所: HTML コメント  <!-- src: ファイル | 位置 -->
- 変換器が足した可視文言は次の2形式に限る:
    1. 引用行      > 【変換器】...
    2. 構造見出し  ## 〔...〕   （スライド・シート等の区切り）
  この2形式以外の可視テキストは「原文そのまま」でなければならない。
  verify_fidelity.py はこの規約で原文と変換器文言を分離する。
- 表セル内の改行は <br>、パイプは \\| に置換する（原文との差はこの2つの記法のみ）。
- 変換器行・構造見出しは必ず1行。中に入る原文由来の文字列（図形ラベル・代替テキスト・レーン名等）の
  改行は <br> にする。改行のまま出すと2行目以降が無印の本文として漏れるため。
"""
from __future__ import annotations

import hashlib
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

CONVERTER_VERSION = "1.7"


def src(file: str, locator: str) -> str:
    return f"<!-- src: {file} | {locator} -->"


# CommonMark の行区切り(\r\n, \r, \n)に加え、PowerPoint の垂直タブ等、行を割りうる文字
_LINE_BREAKS = re.compile(r"\r\n|[\r\n\v\f\x1c-\x1e\x85\u2028\u2029]")


def one_line(text: str) -> str:
    """変換器行・構造見出し用。改行を <br> にして必ず1行にする。"""
    return _LINE_BREAKS.sub("<br>", text)


def note(text: str) -> str:
    return f"> 【変換器】{one_line(text)}"


def struct_heading(text: str, level: int = 2) -> str:
    return f"{'#' * level} 〔{one_line(text)}〕"


def cell_text(text: str) -> str:
    """表セル用。改行は <br>、| はエスケープ。"""
    return text.replace("\\", "\\\\").replace("|", "\\|").replace("\r\n", "\n").replace("\n", "<br>")


def md_table(rows: list[list[str]]) -> list[str]:
    """先頭行をヘッダとするGFM表。セル値は cell_text 済みで渡す。"""
    if not rows:
        return []
    width = max(len(r) for r in rows)
    norm = [r + [""] * (width - len(r)) for r in rows]
    out = ["| " + " | ".join(norm[0]) + " |", "|" + "---|" * width]
    out += ["| " + " | ".join(r) + " |" for r in norm[1:]]
    return out


_DOCPROPS = ("title", "subject", "creator", "lastModifiedBy", "created", "modified",
             "revision", "version", "keywords", "category", "description",
             "Application", "AppVersion", "Company", "Template", "Manager")


def _docprops(path: Path) -> list[str]:
    """Office の docProps（版・作成日時等。本文ではないが、版の食い違いの素材になる）。

    読めない docProps で変換を落とさない。その事実だけ残す。
    """
    if not zipfile.is_zipfile(path):
        return []
    facts, broken = [], []
    with zipfile.ZipFile(path) as z:
        for part in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"):
            if part not in z.namelist():
                continue
            try:
                root = ET.fromstring(z.read(part))
            except Exception:
                broken.append(part)
                continue
            for el in root.iter():
                name = el.tag.split("}")[-1]
                if part.endswith("custom.xml") and name == "property" and el.get("name"):
                    val = "".join(el.itertext()).strip()
                    if val:
                        facts.append(f"custom.{el.get('name')}={val}")
                elif name in _DOCPROPS and (el.text or "").strip():
                    facts.append(f"{name}={el.text.strip()}")
    out = []
    if facts:
        out.append(note("文書プロパティ（docProps。本文ではなく、ファイルに保存されたメタデータ。"
                        "本文中の版表示と食い違うことがあり、どちらが正しいかは判定しない）: "
                        + "; ".join(facts)))
    if broken:
        out.append(note("文書プロパティを読めなかったパーツ: " + ", ".join(broken)))
    return out


def front_matter(path: Path, kind: str, rel: str = None) -> list[str]:
    """sha256 は全長（検証器が元ファイルと照合する）。rel は入力ルートからの相対パス。

    絶対パスは書かない。rel 未指定（直接変換・埋め込み展開）ではファイル名だけ。
    """
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    shown = (rel or path.name).replace("--", "- -")
    return [
        f"<!-- forge-md {CONVERTER_VERSION} | source: {shown} | type: {kind} | sha256: {digest} -->",
        note("このファイルは元資料の忠実な文字起こしである。要約・言い換え・補完はしていない。"
             "原文以外の可視文言は『> 【変換器】』行と『〔…〕』見出しだけ。出所は <!-- src: --> コメント。"),
        *_docprops(path),
        "",
    ]
