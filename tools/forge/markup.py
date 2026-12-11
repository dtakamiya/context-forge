"""MD出力の規約（変換器が足した文言と原文を区別するための唯一の定義）。

- 出所: HTML コメント  <!-- src: ファイル | 位置 -->
- 変換器が足した可視文言は次の2形式に限る:
    1. 引用行      > 【変換器】...
    2. 構造見出し  ## 〔...〕   （スライド・シート等の区切り）
  この2形式以外の可視テキストは「原文そのまま」でなければならない。
  verify_fidelity.py はこの規約で原文と変換器文言を分離する。
- 表セル内の改行は <br>、パイプは \\| に置換する（原文との差はこの2つの記法のみ）。
"""
from __future__ import annotations

import hashlib
from pathlib import Path

CONVERTER_VERSION = "1.0"


def src(file: str, locator: str) -> str:
    return f"<!-- src: {file} | {locator} -->"


def note(text: str) -> str:
    return f"> 【変換器】{text}"


def struct_heading(text: str, level: int = 2) -> str:
    return f"{'#' * level} 〔{text}〕"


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


def front_matter(path: Path, kind: str) -> list[str]:
    digest = hashlib.sha256(path.read_bytes()).hexdigest()[:16]
    return [
        f"<!-- forge-md {CONVERTER_VERSION} | source: {path.name} | type: {kind} | sha256: {digest} -->",
        note("このファイルは元資料の忠実な文字起こしである。要約・言い換え・補完はしていない。"
             "原文以外の可視文言は『> 【変換器】』行と『〔…〕』見出しだけ。出所は <!-- src: --> コメント。"),
        "",
    ]
