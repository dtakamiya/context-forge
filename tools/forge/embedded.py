"""グラフ・SmartArt・OLE の忠実な文字起こし（docx / xlsx / pptx 共通）。

解釈しないための線引き（2026-12-11 実物追加検証で追加）:
- グラフ（c: 標準グラフと cx: ChartEx の両方）: タイトル等のリッチテキスト段落、
  参照式（c:f / cx:f）、系列名・カテゴリ・値の**キャッシュ**を XML の文字列のまま出す。
  キャッシュは保存時点の写しで、参照先セルや埋め込みブックと食い違うことがある
  （どちらが正しいかは判定しない。両方辿れるよう参照式を併記する）。
  軸の目盛り数値・データラベルの描画文字列・色や配置は描画時に生まれるため出さない。
  埋め込みブック（externalData）はキャッシュの後に xlsx 変換で展開する（下記）。
- SmartArt: データパーツ（dgm:pt）の図形テキストと、接続（dgm:cxn の id 関係）を出す。
  描画パーツ（drawing*.xml）は同じ文字の描画済みコピーなので二重に出さず、存在と
  文字段落数だけ記す。レイアウトの意味（階層・循環等の解釈）はしない。
- OLE: progId・パーツ名・大きさ等の事実。埋め込み xlsx（zip で xl/workbook.xml を持つもの）だけ
  既存の xlsx 変換に回してインライン展開する。任意 OLE（CFB の .bin、Word/PowerPoint 埋め込み、
  Visio 等）は展開せず理由つきで記録する。展開は深さ・大きさ・循環に上限を持ち
  （MAX_EMBED_DEPTH 等）、上限超過・循環・変換失敗は黙らず理由を書く。展開ブロックは
  `<!-- embedded-xlsx part=... depth=N -->` 〜 `<!-- /embedded-xlsx -->` で囲み、
  検証器が内側を独立に xlsx として照合する。埋め込みブックの値とグラフのキャッシュ・
  代替表示が食い違っても直さず、両方残す。
原文文字列は変換器行の外に引用する（忠実度検証の可視本文に入れるため）。
"""
from __future__ import annotations

import hashlib
import io
import json
import posixpath
import re
import tempfile
import zipfile
from pathlib import Path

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
            from urllib.parse import unquote
            if tgt not in z.namelist() and unquote(tgt) in z.namelist():
                tgt = unquote(tgt)      # OPC の URI 符号化（%20 等）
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
    books = []
    for e in root.iter():
        if _local(e) == "externalData":
            rid = e.get(f"{{{R}}}id")
            tgt = rels(z, part).get(rid, ("", f"unresolved:{rid}"))[1]
            books.append(tgt)
            facts.append(f"埋め込みブック={tgt}（キャッシュの後に展開、または未展開の理由。"
                         "キャッシュと食い違うことがあり、どちらが正しいかは判定しない）")
    facts.append("軸の目盛り・データラベルの描画文字列、色・配置は未出力")
    out = [note("; ".join(facts))]
    _chart_walk(root, "", out)
    for tgt in books:
        out += expand_book_lines(z, tgt, "グラフの埋め込みブック") or [
            note(f"埋め込みブック未展開: {tgt}（xlsx として読めない、または参照切れ）")]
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


# ------------------------------------------------------------------ 埋め込み xlsx の展開
# 上限は検証器（verify_fidelity.py）にも同じ値を書く（forge/ を import しないため）。
# ずれは tests/test_forge.py で検出する。
MAX_EMBED_DEPTH = 3                 # 元資料=0。埋め込みの埋め込みは3段まで
MAX_EMBED_PART_BYTES = 32 * 1024 * 1024
MAX_EMBED_UNCOMPRESSED = 256 * 1024 * 1024
MAX_EMBED_ENTRIES = 10000
_state = {"depth": 0, "chain": [], "emitted": set(), "media_dir": None, "rel_prefix": "",
          "image_books": []}
_convertible = {}   # ブックの sha256 -> xlsx 変換できたか（喪失計数が展開結果と食い違わないため）


def begin_top(media_dir=None, rel_prefix: str = ""):
    """最上位の変換の開始時に呼ぶ（埋め込み展開の途中では何もしない）。

    media_dir / rel_prefix は画像抽出先。埋め込みブック内の画像は
    `<media_dir>/embedded-<ブックのsha256先頭16>/` へ抽出する（同じブックが
    複数箇所にあっても同じ置き場で、転記は1つで済む）。
    """
    if _state["depth"] == 0:
        _state.update(chain=[], emitted=set(), media_dir=media_dir,
                      rel_prefix=rel_prefix, image_books=[])


def depth() -> int:
    return _state["depth"]


def image_books() -> list:
    """展開した埋め込みブックの画像レジストリ [{part, depth, digest, registry}]。"""
    return list(_state["image_books"])


def _zip_key(z):
    return str(getattr(z, "filename", None) or id(z))


def is_embed_candidate(part: str) -> bool:
    return bool(part) and (part.lower().endswith(".xlsx") or "/embeddings/" in part)


def book_status(z, part: str):
    """(状態, 理由)。状態: xlsx | not_xlsx | missing | too_large。

    xlsx = zip で xl/workbook.xml を持つ。拡張子でなく中身で決める（.bin 名の xlsx もある）。
    大きさは展開前に zip の目次で見る（zip bomb を読み込んでから判定しない）。
    """
    if not part or part not in z.namelist():
        return "missing", "参照先パーツがパッケージに無い"
    info = z.getinfo(part)
    if info.file_size > MAX_EMBED_PART_BYTES:
        return "too_large", (f"パーツが上限 {MAX_EMBED_PART_BYTES // (1024 * 1024)}MiB を超える"
                             f"（{info.file_size} バイト）")
    data = z.read(part)
    if not zipfile.is_zipfile(io.BytesIO(data)):
        return "not_xlsx", "zip ではない（CFB の OLE 等）"
    with zipfile.ZipFile(io.BytesIO(data)) as inner:
        if "xl/workbook.xml" not in inner.namelist():
            return "not_xlsx", "xl/workbook.xml が無い（xlsx 以外の OOXML 等）"
        total = sum(i.file_size for i in inner.infolist())
        if total > MAX_EMBED_UNCOMPRESSED or len(inner.infolist()) > MAX_EMBED_ENTRIES:
            return "too_large", (f"展開後の合計 {total} バイト / {len(inner.infolist())} パーツが"
                                 f"上限（{MAX_EMBED_UNCOMPRESSED // (1024 * 1024)}MiB / "
                                 f"{MAX_EMBED_ENTRIES} パーツ）を超える")
    return "xlsx", ""


def _convert_book(data: bytes, part: str) -> str:
    from . import xlsx_md   # 循環 import を避ける（xlsx_md が embedded を使う）
    name = posixpath.basename(part) or "embedded.xlsx"
    if not name.lower().endswith(".xlsx"):
        name += ".xlsx"
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d) / re.sub(r"[^\w.\- ]", "_", name)
        tmp.write_bytes(data)
        digest = hashlib.sha256(data).hexdigest()
        saved = (_state["media_dir"], _state["rel_prefix"])
        if saved[0] is not None:
            _state["media_dir"] = saved[0] / f"embedded-{digest[:16]}"
            _state["rel_prefix"] = saved[1] + f"embedded-{digest[:16]}/"
        try:
            text, stats = xlsx_md.convert_with_stats(
                tmp, rel=part, media_dir=_state["media_dir"], rel_prefix=_state["rel_prefix"])
        finally:
            _state["media_dir"], _state["rel_prefix"] = saved
        if digest not in [b["digest"] for b in _state["image_books"]]:
            _state["image_books"].append({"part": part, "depth": _state["depth"],
                                          "digest": digest, "registry": stats.registry})
        return text


def book_convertible(z, part: str) -> bool:
    """埋め込み xlsx として実際に展開できるか（喪失レポート用）。

    book_status は中身の形と上限だけなので、zip＋xl/workbook.xml はあるが変換に
    失敗する壊れたブックを「展開済み」に数えうる（2026-12-12 独立検証）。展開時の
    成否を覚えておき、未展開のまま数える場合（喪失だけ単独で呼ぶ等）は1回だけ
    試しに変換する。試し変換は深さ・循環の状態を退避してから行う。
    """
    if book_status(z, part)[0] != "xlsx":
        return False
    data = z.read(part)   # book_status が目次で上限内を確認済み
    digest = hashlib.sha256(data).hexdigest()
    if digest not in _convertible:
        saved = dict(_state)
        _state.update(depth=1, chain=[digest], emitted=set(), media_dir=None,
                      rel_prefix="", image_books=[])   # 試し変換で画像を抽出しない
        try:
            _convert_book(data, part)
            _convertible[digest] = True
        except Exception:
            _convertible[digest] = False
        finally:
            _state.update(saved)
    return _convertible[digest]


def expand_book_lines(z, part: str, label: str):
    """埋め込み xlsx を既存変換で展開した行。xlsx でなければ None（呼び側が理由を書く）。

    上限超過・循環（同じバイト列が祖先にある）・変換失敗は、展開したことにせず理由の行を返す。
    同じブックが別の場所にも埋め込まれていれば場所ごとに展開する（循環は祖先だけ見る）。
    """
    status, why = book_status(z, part)
    if status in ("missing", "not_xlsx"):
        return None
    _state["emitted"].add((_zip_key(z), part))
    if status == "too_large":
        return [note(f"{label}未展開: {part}（{why}）")]
    if _state["depth"] >= MAX_EMBED_DEPTH:
        return [note(f"{label}未展開: {part}（埋め込みの深さ上限 {MAX_EMBED_DEPTH} 段）")]
    data = z.read(part)
    digest = hashlib.sha256(data).hexdigest()
    if digest in _state["chain"]:
        return [note(f"{label}未展開: {part}（祖先と同じバイト列。循環のため）")]
    _state["depth"] += 1
    _state["chain"].append(digest)
    try:
        body = _convert_book(data, part)
    except Exception as ex:   # 壊れた埋め込み1件で元資料全体を落とさない
        _convertible[digest] = False
        return [note(f"{label}未展開: {part}（xlsx 変換に失敗: {type(ex).__name__}: {ex}）")]
    finally:
        _state["depth"] -= 1
        _state["chain"].pop()
    _convertible[digest] = True
    depth = _state["depth"] + 1
    quoted = json.dumps(part, ensure_ascii=False).replace("--", "-\\u002d")
    return [note(f"{label}の展開: {part}（{len(data)} バイト sha256={digest}。"
                 "以下は埋め込みブック自身の忠実MDで、元資料の本文ではない。"
                 "グラフのキャッシュや代替表示と食い違っても直していない）"),
            f"<!-- embedded-xlsx part={quoted} depth={depth} -->",
            *body.rstrip("\n").split("\n"),
            "<!-- /embedded-xlsx -->",
            note(f"{label}の展開ここまで: {part}")]


# ------------------------------------------------------------------ OLE
def ole_lines(z, prog_id: str, part: str, extra: str = "") -> list:
    if part and part in z.namelist() and z.getinfo(part).file_size > MAX_EMBED_PART_BYTES:
        # 目次の大きさで先に止める。ハッシュのために全体を読んでから上限を判定すると、
        # 上限が zip bomb 対策にならない（2026-12-12 独立検証。グラフ/孤児経路は元々事前判定）
        fact = (f"パーツ={part} {z.getinfo(part).file_size}バイト"
                f"（上限 {MAX_EMBED_PART_BYTES // (1024 * 1024)}MiB 超過のため読み込まず、sha256 未計算）")
    elif part and part in z.namelist():
        data = z.read(part)
        fact = f"パーツ={part} {len(data)}バイト sha256={hashlib.sha256(data).hexdigest()[:16]}"
    elif part:
        fact = f"参照先パーツ {part} がパッケージに無い（参照切れ）"
    else:
        fact = "参照先不明"
    head = (f"OLE埋め込みオブジェクト progId={prog_id or '不明'}; {fact}"
            + (f"; {extra}" if extra else ""))
    expanded = expand_book_lines(z, part, "OLE埋め込みブック") if part in z.namelist() else None
    if expanded is not None:
        return [note(head + "。埋め込み xlsx として下に展開する（上限超過等なら理由）")] + expanded
    status, why = book_status(z, part)
    return [note(head + f"。中身は未転記（{why or status}。任意 OLE の展開はしない。"
                        "喪失レポートに数える）")]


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
    for item in list(rest):   # グラフを先に描くと、その埋め込みブックは出力済みになる
        pass
    out = []
    if rest:
        out = [struct_heading("参照から辿れなかったグラフ・SmartArt"),
               note("パッケージ内にあるが、本文・スライド・描画の参照から位置を特定できなかったもの")]
        for item in rest:
            out.append(src(fname, item[1]))
            out += render_item(z, item)
            out.append("")
    books = [p_ for p_ in sorted(z.namelist()) if is_embed_candidate(p_)
             and (_zip_key(z), p_) not in _state["emitted"]
             and book_status(z, p_)[0] in ("xlsx", "too_large")]
    if books:
        out += [struct_heading("参照から辿れなかった埋め込みブック"),
                note("パッケージ内にある埋め込み xlsx のうち、OLE・グラフの参照から"
                     "位置を特定できなかったもの")]
        for part in books:
            out.append(src(fname, part))
            out += expand_book_lines(z, part, "埋め込みブック") or []
            out.append("")
    return out
