#!/usr/bin/env python3
"""原文忠実な取り込み: docx / xlsx / 画像転記md -> work/intermediate.json

解釈・要約・正規化はしない。各ブロックに出所（file / locator）を付ける。
画像そのものは読まない。エージェントの視覚読み取り転記（work/image-transcript.md、
'## SRC-IMG-xxxx | locator' 見出し区切り）があれば取り込む。
"""
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def ingest_docx(path: Path) -> list[dict]:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(path)
    blocks, heading_path, n_para, n_table = [], [], 0, 0

    def add(kind, locator, text, cells=None):
        b = {
            "id": f"SRC-DOCX-{len(blocks) + 1:04d}",
            "file": path.name,
            "kind": kind,
            "locator": locator,
            "heading_path": list(heading_path),
            "text": text,
        }
        if cells is not None:
            b["cells"] = cells
        blocks.append(b)

    # 段落と表を文書順に辿る（python-docx の paragraphs/tables は別々のため body を走査）
    for child in doc.element.body.iterchildren():
        if child.tag.endswith("}p"):
            p = Paragraph(child, doc)
            text = p.text.strip()
            if not text:
                continue
            n_para += 1
            style = p.style.name if p.style else ""
            m = re.match(r"(?:Heading|見出し)\s*(\d+)", style)
            if m:
                level = int(m.group(1))
                heading_path = heading_path[: level - 1] + [text]
                add("heading", f"段落{n_para}", text)
            else:
                add("paragraph", f"段落{n_para}", text)
        elif child.tag.endswith("}tbl"):
            t = Table(child, doc)
            n_table += 1
            cells = [[c.text.strip() for c in row.cells] for row in t.rows]
            text = "\n".join(" | ".join(r) for r in cells)
            add("table", f"表{n_table}", text, cells=cells)
    return blocks


def ingest_xlsx(path: Path) -> list[dict]:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    wb = load_workbook(path, data_only=True)
    blocks = []
    for ws in wb.worksheets:
        merged = [str(r) for r in ws.merged_cells.ranges]
        for row in ws.iter_rows():
            vals = [(c.coordinate, c.value) for c in row if c.value not in (None, "")]
            if not vals:
                continue
            r = row[0].row
            cols = [c.column for c in row if c.value not in (None, "")]
            span = f"{get_column_letter(min(cols))}{r}:{get_column_letter(max(cols))}{r}"
            row_merged = [m for m in merged if _range_covers_row(m, r)]
            b = {
                "id": f"SRC-XLSX-{len(blocks) + 1:04d}",
                "file": path.name,
                "kind": "row",
                "locator": f"シート「{ws.title}」 {span}",
                "heading_path": [ws.title],
                "text": " | ".join(f"{coord}={v}" for coord, v in vals),
                "cells": [[str(v) for _, v in vals]],
            }
            if row_merged:
                b["merged"] = row_merged
            blocks.append(b)
    return blocks


def _range_covers_row(rng: str, row: int) -> bool:
    m = re.match(r"[A-Z]+(\d+):[A-Z]+(\d+)", rng)
    return bool(m) and int(m.group(1)) <= row <= int(m.group(2))


def ingest_transcript(path: Path) -> list[dict]:
    """'## SRC-IMG-0001 | locator' 区切りの転記mdを取り込む。"""
    blocks = []
    text = path.read_text(encoding="utf-8")
    parts = re.split(r"^## (SRC-IMG-\d+)\s*\|\s*(.+)$", text, flags=re.M)
    # parts: [前置き, id, locator, body, id, locator, body, ...]
    for i in range(1, len(parts), 3):
        blocks.append({
            "id": parts[i],
            "file": "flow.png（エージェント視覚読み取り転記）",
            "kind": "image-element",
            "locator": parts[i + 1].strip(),
            "heading_path": ["業務フロー図"],
            "text": parts[i + 2].strip(),
        })
    return blocks


def main() -> int:
    sample, work = ROOT.parent.parent / "sample", ROOT / "work"
    work.mkdir(exist_ok=True)
    blocks = []
    for p in sorted(sample.glob("*.docx")):
        blocks += ingest_docx(p)
    for p in sorted(sample.glob("*.xlsx")):
        blocks += ingest_xlsx(p)
    transcript = work / "image-transcript.md"
    if transcript.exists():
        blocks += ingest_transcript(transcript)
    else:
        print("note: work/image-transcript.md がないため画像は未取り込み", file=sys.stderr)
    out = work / "intermediate.json"
    out.write_text(json.dumps({"blocks": blocks}, ensure_ascii=False, indent=2), encoding="utf-8")
    by = {}
    for b in blocks:
        by[b["file"]] = by.get(b["file"], 0) + 1
    print(f"{out}: {len(blocks)} blocks {by}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
