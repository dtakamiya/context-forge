"""グラフ・SmartArt・OLE の忠実な文字起こし（docx / xlsx / pptx 共通）。

解釈しないための線引き（2026-12-11 実物追加検証で追加）:
- グラフ（c: 標準グラフと cx: ChartEx の両方）: タイトル等のリッチテキスト段落、
  参照式（c:f / cx:f）、系列名・カテゴリ・値の**キャッシュ**を XML の文字列のまま出す。
  キャッシュは保存時点の写しで、参照先セルや埋め込みブックと食い違うことがある
  （どちらが正しいかは判定しない。両方辿れるよう参照式を併記する）。
  軸の目盛り数値・データラベルの描画文字列・色や配置は描画時に生まれるため出さない。
  埋め込みブック（externalData）はパーツ名だけ記録し、中身は転記しない（喪失レポート）。
- SmartArt: データパーツ（dgm:pt）の図形テキストと、接続（dgm:cxn の id 関係）を出す。
  描画パーツ（drawing*.xml）は同じ文字の描画済みコピーなので二重に出さず、存在と
  文字段落数だけ記す。レイアウトの意味（階層・循環等の解釈）はしない。
- OLE: progId・パーツ名・大きさ等の事実だけ。中身は転記しない（喪失レポートに数える）。
原文文字列は変換器行の外に引用する（忠実度検証の可視本文に入れるため）。
"""
from __future__ import annotations

import hashlib
import posixpath
import re

from lxml import etree

from .markup import cell_text, note, src, struct_heading

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
URI_CHART = C
URI_CHARTEX = CX
URI_DGM = DGM


def _local(el) -> str:
    return el.tag.split("}")[1] if "}" in el.tag else el.tag


def _ns(el) -> str:
    return el.tag[1:].split("}")[0] if el.tag.startswith("{") else ""


def rels(z, part: str) -> dict:
    """パーツの rels。{rId: (Type末尾, 正規化した対象パーツ名 | 外部URL)}"""
    d, base = posixpath.split(part)
    relp = posixpath.join(d, "_rels", base + ".rels")
    if relp not in z.namelist():
        return {}
    out = {}
    for rel in etree.fromstring(z.read(relp)).findall(f"{{{PR}}}Relationship"):
        tgt = rel.get("Target") or ""
        if rel.get("TargetMode") != "External":
            tgt = tgt[1:] if tgt.startswith("/") else posixpath.normpath(posixpath.join(d, tgt))
        out[rel.get("Id")] = ((rel.get("Type") or "").rsplit("/", 1)[-1], tgt)
    return out


def para_text(p) -> str:
    return "".join((e.text or "") if _local(e) == "t" else "\n"
                   for e in p.iter() if e.tag in (f"{{{A}}}t", f"{{{A}}}br"))


def _quoted(label: str, text: str) -> list:
    return [note(f"{label}（次行に原文のまま）"), "> " + cell_text(text)]


def _in_fallback(el) -> bool:
    return any(a.tag == f"{{{MC}}}Fallback" for a in el.iterancestors())


# ------------------------------------------------------------------ グラフ
_CACHE = ("strCache", "numCache", "strLit", "numLit", "multiLvlStrCache")


def _chart_walk(el, path: str, out: list):
    """XML順に、リッチテキスト段落・参照式・キャッシュ値・リテラル値だけを拾う。"""
    name = _local(el)
    if el.tag == f"{{{A}}}p":
        text = para_text(el)
        if text.strip():
            out += _quoted(f"グラフの文字 {path}", text)
        return
    if name in _CACHE or (name == "lvl" and _ns(el) == CX):
        pts = []
        for pt in el.iter():
            if _local(pt) != "pt":
                continue
            if _ns(pt) == CX:
                pts.append((pt.get("idx"), pt.text or ""))
            else:
                v = pt.find(f"{{{C}}}v")
                pts.append((pt.get("idx"), (v.text or "") if v is not None else ""))
        fmt = el.find(f"{{{C}}}formatCode")
        fmt = (fmt.text if fmt is not None else el.get("formatCode")) or ""
        out.append(note(f"グラフのキャッシュ値 {path}: {len(pts)}件、idx="
                        + ",".join(str(i) for i, _ in pts)
                        + (f"、formatCode={fmt}" if fmt else "")
                        + "（次行に原文のまま、idx順に『 | 』区切り。保存時点の写し）"))
        out.append("> " + " | ".join(cell_text(v) for _, v in pts))
        return
    if name == "f" and _ns(el) in (C, CX):
        if (el.text or "").strip():
            out += _quoted(f"グラフの参照式 {path}", el.text)
        return
    if name == "v" and _ns(el) in (C, CX):
        if (el.text or "").strip():
            out += _quoted(f"グラフの値（キャッシュ外） {path}", el.text)
        return
    counts = {}
    for ch in el:
        counts[_local(ch)] = counts.get(_local(ch), 0) + 1
    seen = {}
    for ch in el:
        n = _local(ch)
        seen[n] = seen.get(n, 0) + 1
        seg = f"{n}[{seen[n]}]" if counts[n] > 1 else n
        _chart_walk(ch, f"{path}/{seg}" if path else seg, out)


def chart_lines(z, part: str) -> list:
    if part not in z.namelist():
        return [note(f"グラフ: 参照先パーツ {part} がパッケージに無い（参照切れ）")]
    root = etree.fromstring(z.read(part))
    kind = "ChartEx（cx:、箱ひげ・サンバースト等）" if _ns(root) == CX else "標準グラフ（c:）"
    types = [ _local(e) for e in root.iter() if _local(e).endswith("Chart") and _local(e) != "chart"]
    types += [e.get("layoutId") for e in root.iter() if _local(e) == "series" and e.get("layoutId")]
    facts = [f"グラフ {part}（{kind}）"]
    if types:
        facts.append("種類=" + ",".join(dict.fromkeys(types)))
    for e in root.iter():
        if _local(e) == "externalData":
            rid = e.get(f"{{{R}}}id")
            tgt = rels(z, part).get(rid, ("", f"unresolved:{rid}"))[1]
            facts.append(f"埋め込みブック={tgt}（中身は未転記。下はグラフXMLのキャッシュ）")
    facts.append("軸の目盛り・データラベルの描画文字列、色・配置は未出力")
    out = [note("; ".join(facts))]
    _chart_walk(root, "", out)
    return out


# ------------------------------------------------------------------ SmartArt
def diagram_lines(z, part: str, refs: dict = None, host_rels: dict = None) -> list:
    if part not in z.namelist():
        return [note(f"SmartArt: データパーツ {part} がパッケージに無い（参照切れ）")]
    root = etree.fromstring(z.read(part))
    pts = [e for e in root.iter(f"{{{DGM}}}pt")]
    cxns = [e for e in root.iter(f"{{{DGM}}}cxn")]
    facts = [f"SmartArt {part}: 図形データ dgm:pt {len(pts)}件、接続 dgm:cxn {len(cxns)}件"]
    if refs:
        facts.append("参照=" + ", ".join(f"{k}={v}" for k, v in refs.items() if v != part))
    drawing = next((t for k, t in (host_rels or {}).values() if k == "diagramDrawing"), None)
    if drawing and drawing in z.namelist():
        droot = etree.fromstring(z.read(drawing))
        n = sum(1 for p in droot.iter(f"{{{A}}}p") if para_text(p).strip())
        facts.append(f"描画パーツ={drawing}（文字段落{n}件。同じ文字の描画済みコピーのため本文は出さない）")
    facts.append("レイアウトの意味は解釈しない。文字の無い pt は数だけ")
    out = [note("; ".join(facts))]
    for pt in pts:
        texts = [para_text(p) for p in pt.iter(f"{{{A}}}p")]
        texts = [t for t in texts if t.strip()]
        if not texts:
            continue
        label = f"SmartArt図形 modelId={pt.get('modelId')}"
        if pt.get("type"):
            label += f" type={pt.get('type')}"
        for t in texts:
            out += _quoted(label, t)
    if cxns:
        out.append(note("SmartArt接続（modelId の関係。向きの意味は解釈しない）: " + "; ".join(
            f"{c.get('srcId')}->{c.get('destId')}"
            + (f"({c.get('type')})" if c.get("type") else "")
            + (f" parTransId={c.get('parTransId')} sibTransId={c.get('sibTransId')}"
               if c.get("parTransId") or c.get("sibTransId") else "")
            for c in cxns)))
    return out


# ------------------------------------------------------------------ OLE
def ole_lines(z, prog_id: str, part: str, extra: str = "") -> list:
    if part and part in z.namelist():
        data = z.read(part)
        fact = f"パーツ={part} {len(data)}バイト sha256={hashlib.sha256(data).hexdigest()[:16]}"
    elif part:
        fact = f"参照先パーツ {part} がパッケージに無い（参照切れ）"
    else:
        fact = "参照先不明"
    return [note(f"OLE埋め込みオブジェクト progId={prog_id or '不明'}; {fact}"
                 + (f"; {extra}" if extra else "") + "。中身は未転記（喪失レポートに数える）")]


# ------------------------------------------------------------------ 参照の発見
def graphic_items(el, host_rels: dict) -> list:
    """要素配下のグラフ/SmartArt 参照 [(種別, パーツ, refs)]。mc:Fallback 内は除く。"""
    out = []
    for gd in el.iter(f"{{{A}}}graphicData"):
        if _in_fallback(gd):
            continue
        uri = gd.get("uri", "")
        if uri in (URI_CHART, URI_CHARTEX):
            ch = next((e for e in gd.iter() if _local(e) == "chart" and e.get(f"{{{R}}}id")), None)
            rid = ch.get(f"{{{R}}}id") if ch is not None else None
            out.append(("chart", host_rels.get(rid, ("", f"unresolved:{rid}"))[1], {}))
        elif uri == URI_DGM:
            rel_ids = gd.find(f"{{{DGM}}}relIds")
            refs = {}
            if rel_ids is not None:
                for k, v in rel_ids.attrib.items():
                    refs[k.split("}")[1] if "}" in k else k] = host_rels.get(v, ("", f"unresolved:{v}"))[1]
            out.append(("diagram", refs.get("dm", ""), refs))
    return out


def render_item(z, item, host_rels: dict = None) -> list:
    kind, part, refs = item
    return chart_lines(z, part) if kind == "chart" else diagram_lines(z, part, refs, host_rels)


def chart_parts(z, prefix: str) -> list:
    return sorted(n for n in z.namelist() if re.match(rf"{prefix}charts/chart\d+\.xml$", n))


def diagram_parts(z, prefix: str) -> list:
    return sorted(n for n in z.namelist() if re.match(rf"{prefix}diagrams/data\d+\.xml$", n))


def orphan_lines(z, prefix: str, emitted: set, fname: str) -> list:
    """本文の参照から辿れなかったグラフ/SmartArt パーツ（参照切れ・付随パーツ内等）を落とさない。"""
    rest = [("chart", p, {}) for p in chart_parts(z, prefix) if p not in emitted]
    rest += [("diagram", p, {}) for p in diagram_parts(z, prefix) if p not in emitted]
    if not rest:
        return []
    out = [struct_heading("参照から辿れなかったグラフ・SmartArt"),
           note("パッケージ内にあるが、本文・スライド・描画の参照から位置を特定できなかったもの")]
    for item in rest:
        out.append(src(fname, item[1]))
        out += render_item(z, item)
        out.append("")
    return out
