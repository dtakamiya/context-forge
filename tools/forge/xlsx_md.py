"""xlsx -> 忠実MD。

設計判断: シートは帳票レイアウト（結合・飾り行・注記）が多く、機械的に1枚のGFM表へ
変換すると意味が壊れる。よって「行単位の忠実表現」を正本にする:
  - 値のある行ごとに1行: `- 行5: B5=値 | C5=値 ...`（セル座標つき）
  - 結合範囲は『B5(B5:B7結合)=値』と起点セルに明記。結合内の空セルは出さない
  - 非表示列・行、セル背景色、コメント、数式、数値/日付の型を `{...}` で付記
  - 結合も非表示も無い矩形の表だけ、読みやすさのためGFM表も併記する
値の正規化はしない（全角・末尾空白・型混在はそのまま）。
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

from .markup import cell_text, front_matter, md_table, note, src, struct_heading


def _fmt(v) -> str:
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return str(v)


def _fill(c) -> str:
    f = c.fill
    if f is None or f.fill_type != "solid":
        return ""
    rgb = f.fgColor.rgb if f.fgColor.type == "rgb" else ""
    if isinstance(rgb, str) and len(rgb) == 8 and rgb not in ("00000000", "FFFFFFFF"):
        return rgb[2:]
    return f"theme{f.fgColor.theme}" if f.fgColor.type == "theme" else ""


def _formula(cell):
    v = cell.value
    return v if isinstance(v, str) and v.startswith("=") else None


def _hidden_cols(ws) -> set[int]:
    out = set()
    for key, d in ws.column_dimensions.items():
        if d.hidden:
            lo = d.min or 0
            hi = d.max or lo
            out.update(range(lo, hi + 1))
    return out


def _cell_repr(c, merge_of: dict, hidden_cols: set, formula) -> str:
    tags = []
    v = c.value
    text = "" if v is None else _fmt(v)
    if isinstance(v, (dt.datetime, dt.date)):
        tags.append(f"日付 元値={to_excel(v)} 書式={c.number_format}")
    elif isinstance(v, (int, float)) and not isinstance(v, bool) and c.number_format != "General":
        tags.append(f"書式={c.number_format}（表示は書式適用後の値になる場合がある。上は保存値）")
    if formula:
        tags.append(f"数式 {formula}" + ("" if v not in (None, "") else "; 計算結果の保存なし"))
    if c.column in hidden_cols:
        tags.append("非表示列")
    fill = _fill(c)
    if fill:
        tags.append(f"背景{fill}")
    if c.comment:
        tags.append(f"コメント({c.comment.author or '作者不明'}): {c.comment.text}")
    rng = merge_of.get(c.coordinate)
    head = f"{c.coordinate}({rng}結合)" if rng else c.coordinate
    tail = f" {{{'; '.join(tags)}}}" if tags else ""
    return f"{head}={cell_text(text)}{tail}"


def _sheet(ws, wsf, fname: str) -> list[str]:
    out = [struct_heading(f"シート: {ws.title}")]
    out.append(src(fname, f"シート「{ws.title}」"))
    meta = [f"状態={ws.sheet_state}", f"使用範囲={ws.dimensions}"]
    merged = sorted(str(r) for r in ws.merged_cells.ranges)
    hcols = _hidden_cols(ws)
    hrows = sorted(k for k, d in ws.row_dimensions.items() if d.hidden)
    if merged:
        meta.append("結合範囲=" + ",".join(merged))
    if hcols:
        meta.append("非表示列=" + ",".join(get_column_letter(i) for i in sorted(hcols)))
    if hrows:
        meta.append("非表示行=" + ",".join(map(str, hrows)))
    out.append(note("; ".join(meta)))
    merge_of = {}
    for r in ws.merged_cells.ranges:
        merge_of[f"{get_column_letter(r.min_col)}{r.min_row}"] = str(r)
    rows_for_table = []
    for row in ws.iter_rows():
        cells = [c for c in row if c.value not in (None, "") or c.comment or _formula(wsf[c.coordinate])]
        if not cells:
            continue
        r = row[0].row
        parts = []
        for c in cells:
            formula = _formula(wsf[c.coordinate])
            parts.append(_cell_repr(c, merge_of, hcols, formula))
        mark = " [非表示行]" if r in hrows else ""
        out.append(src(fname, f"シート「{ws.title}」行{r}"))
        out.append(f"- 行{r}{mark}: " + " | ".join(parts))
        rows_for_table.append([cell_text(_fmt(c.value)) if c.value is not None else "" for c in row])
    if not merged and not hcols and not hrows and len(rows_for_table) > 1:
        out.append("")
        out.append(src(fname, f"シート「{ws.title}」表（行単位表現の再掲）"))
        out.append(note("上の行単位表現と同内容の表。値の重複は表示用で、正本は行単位表現。"))
        out += md_table(rows_for_table)
    out.append("")
    return out


def convert(path: Path) -> str:
    wb = load_workbook(path, data_only=True)
    wbf = load_workbook(path, data_only=False)
    out = front_matter(path, "xlsx")
    out.append(note("セル色は solid 塗りのみ『背景RRGGBB』で付記。色の意味づけ（例: 黄色=確認中）は原文の注記に従い、変換器は解釈しない。"))
    out.append("")
    for ws in wb.worksheets:
        out += _sheet(ws, wbf[ws.title], path.name)
    return "\n".join(out).rstrip() + "\n"
