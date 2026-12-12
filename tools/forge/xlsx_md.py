"""xlsx -> 忠実MD。

設計判断: シートは帳票レイアウト（結合・飾り行・注記）が多く、機械的に1枚のGFM表へ
変換すると意味が壊れる。よって「行単位の忠実表現」を正本にする:
  - 値のある行ごとに1行: `- 行5: B5=値 | C5=値 ...`（セル座標つき）
  - 結合範囲は『B5(B5:B7結合)=値』と起点セルに明記。結合内の空セルへ値は複製しない
  - 非表示列・行、セル背景色、数式、数値/日付の型を `{...}` で付記。
    コメント本文は改行・記号でタグが割れるため、行の直後に引用として原文のまま置く
  - 結合も非表示も無い矩形の表だけ、読みやすさのためGFM表も併記する
シート末尾に、行表現に出ない事実を置く（書式・検証等は xlsx_xml.py で XML 直読み）:
  - 値なし（空文字列含む）solid 塗り: 色ごとに矩形範囲へ集約。結合起点は結合範囲つき、
    結合内（起点でない）は分ける。色の意味は解釈しない
  - データ検証: 対象・種類・属性（XMLのまま）と、式（list の選択肢等）・入力メッセージ・
    エラーメッセージを原文のまま引用。式は展開も評価もしない
  - 条件付き書式: 対象・ルール・dxf の塗り/文字色等。評価しない（今どこに効いているかは言わない）
印刷タイトル/印刷範囲はシート冒頭、他の定義名は冒頭に。値の正規化はしない。
画像（2026-12-12 追加。範囲は office_media.py 冒頭）: 描画 pic・図形塗り・シート背景・
ヘッダー/フッターやコメントの VML・セル内画像（richData、セル対応は未解析）を抽出して
転記置き場を示し、末尾にメディア単位の画像一覧を置く。OLE 代替表示は記録のみ。
画像内の文字は正本に抽出せず、転記も取り込まない（pptx / docx と同じ）。
"""
from __future__ import annotations

import datetime as dt
import re
import warnings
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import coordinate_to_tuple, get_column_letter
from openpyxl.utils.datetime import to_excel

from lxml import etree

from . import embedded, office_media, xlsx_xml
from .markup import cell_text, front_matter, md_table, note, src, struct_heading
from .xlsx_xml import q

DV_FIELDS = [("formula1", "式 formula1（list なら選択肢）"), ("formula2", "式 formula2"),
             ("promptTitle", "入力メッセージの題名"), ("prompt", "入力メッセージ"),
             ("errorTitle", "エラーメッセージの題名"), ("error", "エラーメッセージ")]
DV_ATTRS = ["operator", "allowBlank", "showDropDown", "showInputMessage",
            "showErrorMessage", "errorStyle", "imeMode"]


@dataclass
class XlsxStats:
    registry: object = None         # office_media.Registry（画像配置と転記対応）
    embedded_books: list = field(default_factory=list)


def _fmt(v) -> str:
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return str(v)


def _formula(cell):
    v = cell.value
    return v if isinstance(v, str) and v.startswith("=") else None


def _hidden_cols(ws) -> set[int]:
    out = set()
    for d in ws.column_dimensions.values():
        if d.hidden:
            lo = d.min or 0
            out.update(range(lo, (d.max or lo) + 1))
    return out


def _cell_repr(c, merge_of: dict, hidden_cols: set, formula, fill: str, raw: str = None, font: str = None) -> str:
    tags = []
    v = c.value
    text = "" if v is None else _fmt(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool) and raw is not None:
        text = raw   # XMLの v 文字列そのまま（float経由だと 9.2233720368547697E+18 の桁が変わる）
    if isinstance(v, (dt.datetime, dt.date)):
        tags.append(f"日付 元値={raw if raw is not None else to_excel(v)} 書式={c.number_format}")
    elif isinstance(v, (int, float)) and not isinstance(v, bool) and c.number_format != "General":
        tags.append(f"書式={c.number_format}（表示は書式適用後の値になる場合がある。上は保存値）")
    if formula:
        tags.append(f"数式 {formula}" + ("; 上の値は保存された計算結果のキャッシュ（再計算していない）"
                                        if v not in (None, "") else "; 計算結果の保存なし"))
    if c.column in hidden_cols:
        tags.append("非表示列")
    if fill:
        tags.append(f"背景{fill}")
    if font:
        white = ""
        if font.startswith("FFFFFF"):
            # solid背景が白以外と解決できたセルに定型警告を付けない。ただし条件付き書式・
            # シート背景・描画は未評価なので、見えるとも隠れているとも断定しない
            white = (f"（白文字。solid背景{fill}上）" if re.match(r"^[0-9A-F]{6}", fill or "")
                     and not fill.startswith("FFFFFF")
                     else "（白文字。背景が白なら見えない）")
        tags.append(f"文字色{font}" + white)
    if c.comment:
        tags.append("コメントあり（行の直後）")
    rng = merge_of.get(c.coordinate)
    head = f"{c.coordinate}({rng}結合)" if rng else c.coordinate
    tail = f" {{{'; '.join(tags)}}}" if tags else ""
    return f"{head}={cell_text(text)}{tail}"


def _ranges(coords) -> list[str]:
    """セル集合を矩形範囲へ集約する。行ごとの連続区間を、同じ区間が続く行で縦に束ねる。

    最小個数の矩形分割ではない（決定的で、帯・塊がそのまま読めることを優先）。
    """
    by_row = defaultdict(list)
    for r, c in coords:
        by_row[r].append(c)
    rects, active = [], {}          # (列始, 列終) -> [行始, 行終]
    for r in sorted(by_row):
        cols = sorted(by_row[r])
        runs, start, prev = [], cols[0], cols[0]
        for c in cols[1:] + [None]:
            if c is None or c > prev + 1:
                runs.append((start, prev))
                start = c
            prev = c if c is not None else prev
        for key in list(active):
            if key not in runs or active[key][1] != r - 1:
                rects.append((active[key][0], active[key][1], *key))
                del active[key]
        for key in runs:
            active[key] = [active[key][0], r] if key in active else [r, r]
    rects += [(v[0], v[1], *k) for k, v in active.items()]

    def name(r, c):
        return f"{get_column_letter(c)}{r}"
    return [name(r1, c1) if (r1, c1) == (r2, c2) else f"{name(r1, c1)}:{name(r2, c2)}"
            for r1, r2, c1, c2 in sorted(rects, key=lambda t: (t[0], t[2], t[1], t[3]))]


def _color_display(book) -> tuple[dict, list[str]]:
    """セル塗りの表示形と凡例。テーマ色等の元値はセルごとに繰り返さず冒頭に1回だけ置く。

    実物 wbs.xlsx では tint 併記が増分の大半（570件で約19KB）だったため。
    同じ RRGGBB に複数の元値が重なる場合だけ、曖昧にしないようセル側にも元値を残す。
    """
    tokens = {t for root in book.sheets.values() for el in book.cells(root).values()
              if (t := book.solid_fill_token(el))}
    by_hex = defaultdict(set)
    for t in tokens:
        if m := re.match(r"^([0-9A-F]{6})", t):
            by_hex[m.group(1)].add(t)
    display, legend = {}, []
    for t in sorted(tokens):
        m = re.match(r"^([0-9A-F]{6})\((.+)\)$", t)
        if m and len(by_hex[m.group(1)]) == 1:
            display[t] = m.group(1)
            legend.append(note(f"色の元値: 背景{m.group(1)} = {m.group(2)}"))
        else:
            display[t] = t
    return display, legend


def _empty_fill_lines(book, root, merge_of: dict, interior: dict, commented: set, display: dict) -> list[str]:
    """値なし solid 塗り。行表現に出たセル（数式・コメントあり）は除く。"""
    groups = defaultdict(list)      # (種別, 色) -> 座標（起点だけ結合範囲つき文字列）
    for coord, el in book.cells(root).items():
        raw = book.solid_fill_token(el)
        token = display.get(raw, raw)
        if token is None or coord in commented or not book.is_empty(el):
            continue
        if coord in merge_of:
            groups[("起点", token)].append(coord)
        elif coord in interior:
            groups[("結合内", token)].append(coordinate_to_tuple(coord))
        else:
            groups[("独立", token)].append(coordinate_to_tuple(coord))
    if not groups:
        return []
    out = [struct_heading("値なしセルの塗り", 3),
           note("値が無い（空文字列を含む）明示セルの solid 塗り。入力欄・帯・飾りの区別や色の意味は"
                "解釈しない。矩形範囲への集約は表示のためで、範囲内の全セルが同じ色。"
                "行・列の既定書式だけのセル（XMLに c 要素なし）は含まない。")]
    labels = {"独立": "値なしsolid塗り",
              "起点": "値なしsolid塗り（結合起点。結合範囲つき）",
              "結合内": "値なしsolid塗り（結合内・起点でない。XML上の書式で、描画では結合として扱われる）"}
    for kind in ("独立", "起点", "結合内"):
        for (k, token), cells in sorted(groups.items()):
            if k != kind:
                continue
            if kind == "起点":
                body = ", ".join(f"{c}({merge_of[c]}結合)"
                                 for c in sorted(cells, key=coordinate_to_tuple))
            else:
                body = ", ".join(_ranges(cells))
            out.append(note(f"{labels[kind]} 背景{token} {len(cells)}セル: {body}"))
    return out


def _quoted(label: str, text: str) -> list[str]:
    """原文文字列1件。ラベルは変換器行、本文は引用で原文のまま（改行は <br>）。

    変換器行の中に入れると忠実度検証の可視本文から外れて死角になるため分ける。
    """
    return [note(f"{label}（次行に原文のまま）"), "> " + cell_text(text)]


def _validation_lines(root) -> list[str]:
    dvs = list(root.iter(q("dataValidation")))
    x14 = list(root.iter(f"{{{xlsx_xml.X14}}}dataValidation"))
    if not dvs and not x14:
        return []
    out = [struct_heading("データ検証", 3),
           note(f"dataValidation {len(dvs)}件＋拡張（x14、シート跨ぎリスト等）{len(x14)}件。属性はXMLのまま（showDropDown=1 はドロップダウンを"
                "出さない意味等、変換器は解釈し直さない）。式は展開も評価もしない"
                "（範囲・定義名を指す式の先の値は、そのセル・定義名の記述を見ること）。")]
    for i, dv in enumerate(dvs, 1):
        kind = dv.get("type") or "any（type属性なしの既定）"
        attrs = [f"{a}={dv.get(a)}" for a in DV_ATTRS if dv.get(a) is not None]
        attrs += [f"{k}={v}" for k, v in dv.attrib.items()
                  if "{" not in k and k not in DV_ATTRS + ["type", "sqref"] + [f for f, _ in DV_FIELDS]]
        out.append(note(f"データ検証{i}: 対象={dv.get('sqref')}; 種類={kind}"
                        + ("; " + "; ".join(attrs) if attrs else "")))
        for field, label in DV_FIELDS:
            el = dv.find(q(field))
            text = xlsx_xml.decode_ooxml(el.text if el is not None else dv.get(field))
            if text:
                out += _quoted(f"データ検証{i} {label}", text)
    for i, dv in enumerate(x14, 1):
        sq = next((e.text for e in dv.iter() if e.tag.split("}")[1] == "sqref"), "")
        attrs = [f"{k}={v}" for k, v in dv.attrib.items() if "{" not in k]
        out.append(note(f"データ検証（x14）{i}: 対象={sq}; " + "; ".join(attrs)))
        for field in ("formula1", "formula2"):
            el = dv.find(f"{{{xlsx_xml.X14}}}{field}")
            text = next((e.text for e in el.iter() if e.tag.split("}")[1] == "f"), None) if el is not None else None
            if text:
                out += _quoted(f"データ検証（x14）{i} 式 {field}", xlsx_xml.decode_ooxml(text))
        for field, label in DV_FIELDS[2:]:
            if dv.get(field):
                out += _quoted(f"データ検証（x14）{i} {label}", xlsx_xml.decode_ooxml(dv.get(field)))
    return out


def _xml_facts(book, el) -> str:
    """条件付き書式の子要素（colorScale / dataBar / iconSet 等）を属性のまま1行に。"""
    tag = el.tag.split("}")[1]
    if tag in ("color", "fgColor", "bgColor"):
        return f"{tag}={book.color_token(el)}"
    attrs = " ".join(f"{k.split('}')[1] if '}' in k else k}={v}" for k, v in el.attrib.items())
    head = f"{tag}({attrs})" if attrs else tag
    kids = [_xml_facts(book, c) for c in el]
    return head + (f"[{', '.join(kids)}]" if kids else (f"={el.text}" if (el.text or '').strip() else ""))


def _conditional_lines(book, root) -> list[str]:
    blocks = list(root.iter(q("conditionalFormatting")))
    rules = [(b, r) for b in blocks for r in b.findall(q("cfRule"))]
    if not rules:
        return []
    out = [struct_heading("条件付き書式", 3),
           note(f"conditionalFormatting {len(blocks)}件・ルール{len(rules)}件。評価していない"
                "（今どのセルに効いているかは言わない。セルの背景色の記述は保存書式のみ）。")]
    for i, (b, r) in enumerate(rules, 1):
        attrs = [f"{k}={v}" for k, v in r.attrib.items() if "{" not in k and k != "text"]
        facts = [_xml_facts(book, c) for c in r if c.tag != q("formula")]
        dxf = book.dxf_text(r.get("dxfId"))
        out.append(note(f"条件付き書式{i}: 対象={b.get('sqref')}; " + "; ".join(attrs)
                        + (f"; 書式: {dxf}" if dxf else "")
                        + (f"; {' '.join(facts)}" if facts else "")))
        if r.get("text"):
            out += _quoted(f"条件付き書式{i} 対象文字列 text", xlsx_xml.decode_ooxml(r.get("text")))
        for j, f in enumerate(r.findall(q("formula")), 1):
            if f.text:
                out += _quoted(f"条件付き書式{i} 式 formula{j}", xlsx_xml.decode_ooxml(f.text))
    return out


XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"


def _anchor_text(anchor) -> str:
    def cell(tag):
        e = anchor.find(f"{{{XDR}}}{tag}")
        if e is None:
            return ""
        col = e.find(f"{{{XDR}}}col")
        row = e.find(f"{{{XDR}}}row")
        return (f"{get_column_letter(int(col.text) + 1)}{int(row.text) + 1}"
                if col is not None and row is not None else "")
    a, b = cell("from"), cell("to")
    return f"アンカー={a}:{b}" if b else (f"アンカー={a}" if a else anchor.tag.split("}")[1])


def _register_images(registry, el, part, host_rels, locate, flags=(), adjust=None) -> list[str]:
    registry.scanned_parts.add(part)
    registered = []
    for p, refs in office_media.find_placements(el, part, host_rels):
        p.location = locate(p)
        p.flags += list(flags)
        if adjust:
            adjust(p)
        registered.append((p, registry.add(p, refs)))
    return office_media.placement_notes(registered)


def _vml_anchor(p) -> str:
    """VML の x:Anchor（列,ずれ,行,ずれ,列,ずれ,行,ずれ。0始まり）をセル範囲に。"""
    shape = next((a for a in p.element.iterancestors()
                  if etree.QName(a).localname in ("shape", "rect", "oval", "roundrect")), None)
    if shape is None:
        return ""
    a = next((e for e in shape.iter() if etree.QName(e).localname == "Anchor"), None)
    nums = [x.strip() for x in (a.text or "").split(",")] if a is not None else []
    if len(nums) == 8 and all(x.lstrip("-").isdigit() for x in nums):
        c1, r1, c2, r2 = int(nums[0]), int(nums[2]), int(nums[4]), int(nums[6])
        return f"アンカー={get_column_letter(c1 + 1)}{r1 + 1}:{get_column_letter(c2 + 1)}{r2 + 1}"
    return ""


def _drawing_lines(book, title: str, root, done: set, registry=None) -> list[str]:
    """描画上の図形文字・グラフ・SmartArt・画像と、シートの OLE（embedded.py）。

    文字なし図形・コネクタは数だけ（実物の ER図の線は接続情報 stCxn/endCxn を
    持たず、位置だけから関係は言えないため）。接続情報があれば id 関係を出す。
    """
    part = book.sheet_parts.get(title, "")
    host = embedded.rels(book.zip, part) if part else {}
    out, counts, conns = [], {}, []
    if registry is not None and part:
        registry.scanned_parts.add(part)
        sheet_rels = office_media.rels(book.zip, part)
        for pic in root.iter(q("picture")) if root is not None else []:
            rid = pic.get(f"{{{embedded.R}}}id")
            p = office_media.Placement("background", part, f"シート「{title}」の背景",
                                       facts=["シート背景（picture。タイル表示で配置サイズの概念が無い）"],
                                       flags=["background"], element=pic)
            refs = [("picture(r:id)", office_media.target_of(sheet_rels, rid))] if rid else []
            out += office_media.placement_notes([(p, registry.add(p, refs))])
    for kind, dpart in host.values():
        if kind != "drawing" or dpart not in book.zip.namelist():
            continue
        droot = etree.fromstring(book.zip.read(dpart))
        drels = embedded.rels(book.zip, dpart)
        for anchor in droot:
            for el in anchor.iter():
                name = el.tag.split("}")[1]
                if el.tag not in (f"{{{XDR}}}sp", f"{{{XDR}}}cxnSp", f"{{{XDR}}}pic", f"{{{XDR}}}graphicFrame"):
                    continue
                counts[name] = counts.get(name, 0) + 1
                nv = el.find(f".//{{{XDR}}}cNvPr")
                who = (f"id={nv.get('id')} name={nv.get('name')!r}" if nv is not None else name)
                if name == "graphicFrame":
                    for item in embedded.graphic_items(el, drels):
                        if item[1] in done:
                            out.append(note(f"グラフ/SmartArt {item[1]} は出力済み（再参照）"))
                        else:
                            done.add(item[1])
                            out.append(note(f"描画フレーム {who}; {_anchor_text(anchor)}"))
                            out += embedded.render_item(book.zip, item, drels)
                    continue
                if name == "pic":
                    continue            # 画像はアンカーごとに office_media で出す
                for tag in ("stCxn", "endCxn"):
                    c = el.find(f".//{{{embedded.A}}}{tag}")
                    if c is not None:
                        conns.append(f"{who} {tag}->id={c.get('id')}")
                texts = [embedded.para_text(p_) for p_ in el.iter(f"{{{embedded.A}}}p")]
                for t in [t for t in texts if t.strip()]:
                    out += _quoted(f"描画図形の文字 {who}; {_anchor_text(anchor)}", t)
            if registry is not None:
                def adjust(p, anchor=anchor):
                    if p.size_in is None:
                        ext = anchor.find(f"{{{XDR}}}ext")
                        if ext is not None:
                            p.size_in = (int(ext.get("cx")) / office_media.EMU_IN,
                                         int(ext.get("cy")) / office_media.EMU_IN)
                        elif etree.QName(anchor).localname == "twoCellAnchor":
                            p.facts.append("twoCellAnchor で図形の ext が無いため、"
                                           "配置サイズは列幅・行高に依存し未計算")
                out += _register_images(
                    registry, anchor, dpart, office_media.rels(book.zip, dpart),
                    lambda p, anchor=anchor: f"シート「{title}」描画 {_anchor_text(anchor)}",
                    adjust=adjust)
    oles = list(root.iter(q("oleObject"))) if root is not None else []
    if registry is not None and part:
        ole_ids = {o.get("shapeId") for o in oles}
        sheet_rels = office_media.rels(book.zip, part)
        for tag, label, flags in (("legacyDrawingHF", "ヘッダー/フッター", ("header_footer",)),
                                  ("legacyDrawing", "VML描画（コメント・コントロール等）", ("vml",))):
            for el in root.iter(q(tag)) if root is not None else []:
                vpart = sheet_rels.get(el.get(f"{{{embedded.R}}}id"), ("", "", False))[1]
                if vpart not in book.zip.namelist():
                    out.append(note(f"{label}の VML パーツが見つからない（{vpart or '参照先不明'}）"))
                    continue
                try:
                    vroot = etree.fromstring(book.zip.read(vpart))
                except etree.XMLSyntaxError:
                    registry.scanned_parts.add(vpart)
                    out.append(note(f"{vpart} をXMLとして読めないため、{label}の画像は未走査"))
                    continue
                def adjust_vml(p, ole_ids=ole_ids):
                    m = re.search(r"(\d+)$", p.shape_id or "")
                    if m and m.group(1) in ole_ids:
                        p.kind = "ole_preview"
                out += _register_images(
                    registry, vroot, vpart, office_media.rels(book.zip, vpart),
                    lambda p, label=label: (f"シート「{title}」{label}"
                                            + (f" {_vml_anchor(p)}" if _vml_anchor(p) else "")),
                    flags=flags, adjust=adjust_vml)
    for ole in oles:
        rid = ole.get(f"{{{embedded.R}}}id")
        out += embedded.ole_lines(book.zip, ole.get("progId", ""),
                                  host.get(rid, ("", f"unresolved:{rid}"))[1],
                                  f"shapeId={ole.get('shapeId')}" if ole.get("shapeId") else "")
    if not out and not counts:
        return []
    head = [struct_heading("描画・埋め込み", 3),
            note("描画パーツ上の要素数=" + (", ".join(f"{k} {v}" for k, v in sorted(counts.items())) or "なし")
                 + "。文字なし図形・コネクタの位置関係は解釈しない"
                 + ("; 接続情報: " + "; ".join(conns) if conns else "; 接続情報(stCxn/endCxn)なし"))]
    return head + out


def _sheet(ws, wsf, fname: str, book, display: dict, done: set = None, registry=None) -> list[str]:
    root = book.sheets.get(ws.title)
    fills = {c: display.get(t, t) for c, el in book.cells(root).items()
             if (t := book.solid_fill_token(el))} if root is not None else {}
    raws = {c: el.find(q("v")).text for c, el in book.cells(root).items()
            if el.find(q("v")) is not None} if root is not None else {}
    cell_els = book.cells(root) if root is not None else {}
    fonts = {c: t for c, el in cell_els.items() if (t := book.font_color_token(el))}
    out = [struct_heading(f"シート: {ws.title}"), src(fname, f"シート「{ws.title}」")]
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
    idx = book.titles.index(ws.title) if ws.title in book.titles else None
    for d in book.defined_names:
        if d["local"] == idx and d["name"] in ("_xlnm.Print_Titles", "_xlnm.Print_Area"):
            label = "印刷タイトル" if d["name"].endswith("Print_Titles") else "印刷範囲"
            out.append(note(f"{label}: {d['text']}（定義名 {d['name']}）"))
    rows_at = len(out)       # 表の再掲がある場合、二重表現の注意を行表現の前へ入れる位置
    merge_of, interior = {}, {}
    for r in ws.merged_cells.ranges:
        anchor = f"{get_column_letter(r.min_col)}{r.min_row}"
        merge_of[anchor] = str(r)
        for row in range(r.min_row, r.max_row + 1):
            for col in range(r.min_col, r.max_col + 1):
                if (c := f"{get_column_letter(col)}{row}") != anchor:
                    interior[c] = str(r)
    rows_for_table, commented = [], set()
    for row in ws.iter_rows():
        cells = [c for c in row if c.value not in (None, "") or c.comment or _formula(wsf[c.coordinate])]
        if not cells:
            continue
        r = row[0].row
        mark = " [非表示行]" if r in hrows else ""
        out.append(src(fname, f"シート「{ws.title}」行{r}"))
        out.append(f"- 行{r}{mark}: " + " | ".join(
            _cell_repr(c, merge_of, hcols, _formula(wsf[c.coordinate]), fills.get(c.coordinate, ""),
                       raws.get(c.coordinate), fonts.get(c.coordinate))
            for c in cells))
        for c in cells:
            runs = book.rich_color_runs(cell_els[c.coordinate]) if c.coordinate in cell_els else []
            if runs:
                out.append(note(f"部分文字色 {c.coordinate}: "
                                + "; ".join(f"「{t}」=文字色{col}" for t, col in runs)
                                + "（セル内の一部だけの文字色。色の意味は解釈しない）"))
            if c.comment:
                commented.add(c.coordinate)
                out.append(note(f"セルコメント {c.coordinate} 作者={c.comment.author or '作者不明'}"
                                "（以下、本文を原文のまま引用）"))
                out.append("> " + cell_text(c.comment.text or ""))
        rows_for_table.append([cell_text(_fmt(c.value)) if c.value is not None else "" for c in row])
    if not merged and not hcols and not hrows and len(rows_for_table) > 1:
        out.insert(rows_at, note("このシートは同じセルの二つの表現を持つ（行単位表現と、末尾の"
                                 "GFM表の再掲）。件数・集計はどちらか一方だけを使うこと"
                                 "（両方数えると2倍になる）。正本は行単位表現。"))
        out += ["", src(fname, f"シート「{ws.title}」表（行単位表現の再掲）"),
                note("二重表現の2回目: 上の行単位表現と同内容の表で、別のセルではない。"
                     "件数・集計は行単位表現とこの表のどちらか一方だけを使うこと"
                     "（両方数えると2倍になる）。正本は行単位表現。")]
        out += md_table(rows_for_table)
    if root is None:
        out.append(note("シートXMLを特定できないため、塗り・データ検証・条件付き書式は未出力。"))
    else:
        for section in (_empty_fill_lines(book, root, merge_of, interior, commented, display),
                        _validation_lines(root), _conditional_lines(book, root),
                        _drawing_lines(book, ws.title, root, done if done is not None else set(), registry)):
            if section:
                out += ["", src(fname, f"シート「{ws.title}」{section[0][5:-1]}")] + section
    out.append("")
    return out


def _other_images(book, registry) -> list[str]:
    """セル内画像（richData）と、シートから辿れなかったグラフ・描画パーツ内の画像。

    セル内画像は xl/richData/richValueRel.xml の参照までで、どのセルか
    （metadata の vm 対応）は未解析。範囲外パーツ（テーマ・スタイル等）は計数のみ。
    """
    lines = []
    part = "xl/richData/richValueRel.xml"
    if part in book.zip.namelist():
        registry.scanned_parts.add(part)
        host = office_media.rels(book.zip, part)
        try:
            root = etree.fromstring(book.zip.read(part))
        except etree.XMLSyntaxError:
            root = None
            lines.append(note(f"{part} をXMLとして読めないため、セル内画像は未走査"))
        for el in root.iter() if root is not None else []:
            rid = el.get(f"{{{embedded.R}}}id") if isinstance(el.tag, str) else None
            if not rid:
                continue
            p = office_media.Placement(
                "cell_image", part, "セル内画像（richData。どのセルかは未解析）",
                facts=["セルとの対応（metadata の vm）は未解析で、配置サイズも不明"],
                flags=["cell_image"], element=el)
            lines += office_media.placement_notes(
                [(p, registry.add(p, [("richData", office_media.target_of(host, rid))]))])
    for part in sorted(book.zip.namelist()):
        if part in registry.scanned_parts or not part.startswith("xl/"):
            continue
        if not part.endswith((".xml", ".vml")) or "/_rels/" in part:
            continue
        try:
            root = etree.fromstring(book.zip.read(part))
        except etree.XMLSyntaxError:
            lines.append(note(f"{part} をXMLとして読めないため、画像参照は未走査"))
            continue
        if re.match(r"xl/(charts/[^/]+|diagrams/[^/]+|drawings/[^/]+)\.(xml|vml)$", part):
            lines += _register_images(registry, root, part, office_media.rels(book.zip, part),
                                      lambda p, part=part: f"{part} 内",
                                      flags=("chart_or_diagram",))
        else:
            n = office_media.count_references(root)
            if n:
                registry.out_of_scope.append((part, n))
    if not lines:
        return []
    return [struct_heading("セル内画像・グラフ・描画パーツ内の画像"),
            note("シートの配置から位置を特定できない画像参照（位置はパーツ名まで。"
                 "セル内画像のセル対応、グラフの図形塗り・ユーザー図形、孤児の描画等）")] + lines + [""]


def convert_with_stats(path: Path, rel: str = None, media_dir: Path = None, rel_prefix: str = None):
    if rel_prefix is None:
        rel_prefix = f"{media_dir.parent.name}/{media_dir.name}/" if media_dir is not None else ""
    embedded.begin_top(media_dir, rel_prefix)
    with warnings.catch_warnings():
        # openpyxl の「Shapes and drawings will be lost」等は openpyxl 内部の話で、
        # 描画文字・x14 検証は xlsx_xml.py が XML 直読みで出す。生で漏らすと
        # 「失われた」と実態と逆に読めるため、この類だけ抑える（他の警告は通す）
        warnings.filterwarnings("ignore", message="DrawingML support is incomplete.*")
        warnings.filterwarnings("ignore", message=".*is not supported and will be removed.*")
        wb = load_workbook(path, data_only=True)
        wbf = load_workbook(path, data_only=False)
    book = xlsx_xml.BookXml(path)
    registry = office_media.Registry(book.zip, media_dir, rel_prefix)
    stats = XlsxStats(registry=registry)
    out = front_matter(path, "xlsx", rel)
    out.append(note("セル色は solid 塗りのみ『背景RRGGBB』で付記。色の意味づけ（例: 黄色=確認中）は"
                    "原文の注記に従い、変換器は解釈しない。テーマ色は theme XML の基準色＋HLS輝度の"
                    "tint/shade 計算による近似で、Excel の丸めと各チャネル1程度ずれうるため、"
                    "元値（theme番号・tint等）は直後の『色の元値』に1回だけ置く"
                    "（同じRRGGBBに元値が重なる場合だけセル側にも併記）。"))
    out.append(note("読み順: シートはブックのシート順、行は行番号順、行内は列順。"
                    "印刷範囲・表示上の並び替え・フィルタの見た目ではない。"
                    f"文字色は既定書式（cellXfs[0]）の文字色={book.default_font_color() or '指定なし'}"
                    "と違うセルだけ『文字色RRGGBB』で付記し、セル内の一部の文字色は行の直後に"
                    "『部分文字色』で出す。赤字等の意味づけは原文の凡例に従い、変換器は解釈しない。"))
    display, legend = _color_display(book)
    out += legend
    others = [d for d in book.defined_names
              if not (d["local"] is not None and d["name"] in ("_xlnm.Print_Titles", "_xlnm.Print_Area"))]
    if others:
        out += ["", struct_heading("定義名")]
        for d in others:
            where = (f"シート「{book.titles[d['local']]}」" if d["local"] is not None
                     and 0 <= d["local"] < len(book.titles) else "ブック全体")
            out.append(note(f"定義名 {d['name']} = {d['text']}（対象={where}"
                            + ("、非表示" if d["hidden"] else "") + "）"))
    out.append("")
    done = set()
    for ws in wb.worksheets:
        out += _sheet(ws, wbf[ws.title], path.name, book, display, done, registry)
    out += embedded.orphan_lines(book.zip, "xl/", done, path.name)
    out += _other_images(book, registry)
    stats.embedded_books = embedded.image_books() if embedded.depth() == 0 else []
    out += office_media.media_section(
        registry, path.name, "xl/media/",
        office_media.fallback_media(book.zip, sorted(registry.scanned_parts)))
    return "\n".join(out).rstrip() + "\n", stats


def convert(path: Path, rel: str = None, media_dir: Path = None) -> str:
    return convert_with_stats(path, rel, media_dir)[0]
