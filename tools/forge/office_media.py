"""docx / xlsx の画像配置を集めて抽出し、エージェントの転記ファイルとの対応を取る。

pptx（pptx_media.py）と同じ流儀: 同じバイト列は1ファイル（`<media_dir>/<sha256先頭16><拡張子>`）、
転記は同じ場所の `<sha256先頭16>.transcript.md` をエージェントが書き、正本MDには取り込まず
有無と相対パスだけを示す（DESIGN.md 原則9）。表示用は a:blip と asvg:svgBlip の2経路があり、
両方ある配置は同一内容と断定せず両方抽出する。a14:imgLayer は記録・計数のみ。
SVG 内 <text> は件数だけ（理由は pptx_media.py 冒頭と同じ）。

範囲の線引き（2026-12-12、公開実物 docx 6件・xlsx 7件の実態を見て決めた。
実物では docx の pic 25配置（うち EMF 3件、グループ内2配置、代替テキスト1件）、
mc:Fallback 内のグラフ/OLE プレビュー、xlsx の VML OLE プレビュー2件が実在し、
ヘッダー/フッター・背景・図形塗り・セル内画像は実物コーパスには無かった）:

- 転記対象（抽出する）: 本文・ヘッダー/フッター・脚注・コメント・テキストボックス・表の中の
  pic:pic、図形/線の塗り（a:blipFill）、VML 画像（v:imagedata / 画像を指す v:fill）、
  文書背景（w:background）、xlsx の描画 pic・図形塗り・シート背景（picture）・
  ヘッダー/フッター VML・コメント等 VML・セル内画像（richData。セル対応は未解析）、
  グラフ/SmartArt/描画パーツ内の画像参照（位置はパーツ名まで）。
- 記録するが転記対象にしない: OLE の代替表示プレビュー（pptx と同じ。OLE 本体は
  embedded.py が記録し、埋め込み xlsx は展開する。任意 OLE の見た目はプレビューにしか
  無いことがあるため、存在・パーツ・大きさは MD と喪失レポートに残す）、a14:imgLayer。
- 配置として数えない: mc:Fallback 内の互換用コピー（グラフのプレビュー画像等。
  メディアファイル数の差として画像一覧の末尾に列挙する）、テーマ・スタイル等の
  書式定義や glossary（文書部品）の中の画像参照（`image_references_out_of_scope` に数える）。
- 外部リンク・参照先パーツ欠落・rels に無い rId・表示用参照の無い配置は区別して記録する。

抽出はバイト列の写しなので形式によらずできるが、EMF/WMF 等はそのままでは画素へ
復号できない（Pillow のヘッダー判定で分け、理由つきで数える）。「抽出済み」と
「画像として開いて転記できる」は別で、MD にもその旨を書く。切り抜き（a:srcRect）が
ある配置は、抽出画像が切り抜き前の全体であることを明記する。
配置サイズは EMU（グループの ext/chExt で縮尺）または VML の style から取り、
取れないものは「不明」とする（推測で埋めない。xlsx の twoCellAnchor は図形の
xfrm ext が無い場合、列幅・行高に依存するためセル範囲だけを示す）。
"""
from __future__ import annotations

import hashlib
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

from .markup import note, src, struct_heading
from .pptx_media import TRANSCRIPT_SUFFIX, _count_svg_text, probe_image as _probe

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
EMU_IN = 914400.0
_SAFE_EXT = re.compile(r"^\.[A-Za-z0-9]{1,8}$")

DISPLAY_ROLES = ("a:blip", "a:blip(r:link)", "asvg:svgBlip", "v:imagedata", "v:fill",
                 "picture(r:id)", "richData")
LAYER_ROLE = "a14:imgLayer"
KIND_LABEL = {
    "picture": "画像", "shape_fill": "図形塗りの画像", "line_fill": "線の塗りの画像",
    "background": "背景画像", "vml_picture": "VML画像", "vml_fill": "VML図形塗りの画像",
    "cell_image": "セル内画像", "ole_preview": "OLE代替表示プレビュー",
    "other": "画像参照",
}


def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _ns(el) -> str:
    return etree.QName(el).namespace or "" if isinstance(el.tag, str) else ""


def rels(z, part: str) -> dict:
    """{rId: (Type末尾, 対象パーツ名|外部URL, 外部か)}。embedded.rels と違い TargetMode も持つ。"""
    d, base = posixpath.split(part)
    relp = posixpath.join(d, "_rels", base + ".rels")
    if relp not in z.namelist():
        return {}
    out = {}
    for rel in etree.fromstring(z.read(relp)).findall(f"{{{PR}}}Relationship"):
        tgt, ext = rel.get("Target") or "", rel.get("TargetMode") == "External"
        if not ext:
            tgt = tgt[1:] if tgt.startswith("/") else posixpath.normpath(posixpath.join(d, tgt))
            from urllib.parse import unquote
            if tgt not in z.namelist() and unquote(tgt) in z.namelist():
                tgt = unquote(tgt)      # OPC の URI 符号化（media/my%20image.png 等）
        out[rel.get("Id")] = ((rel.get("Type") or "").rsplit("/", 1)[-1], tgt, ext)
    return out


def target_of(host_rels: dict, rid, external_hint: bool = False) -> str:
    rel = host_rels.get(rid)
    if rel is None:
        return f"unresolved:{rid}"
    return ("external:" + rel[1]) if (external_hint or rel[2]) else rel[1]


@dataclass
class Placement:
    kind: str
    part: str                       # 参照を持つパーツ
    location: str = ""              # 人間向けの位置（変換器が埋める）
    size_in: tuple = None           # (幅, 高さ) インチ。不明は None
    alt: str = ""                   # 代替テキスト（descr）
    title: str = ""
    name: str = ""
    shape_id: str = ""
    facts: list = field(default_factory=list)   # 非表示・切り抜き・回転等
    flags: list = field(default_factory=list)   # header_footer / comment / textbox 等（優先順位表の材料）
    element: object = field(default=None, repr=False)

    @property
    def label(self):
        return KIND_LABEL.get(self.kind, self.kind)


@dataclass
class Entry:
    part: str
    status: str = "embedded"        # embedded | external | missing_part | unresolved_rel | no_reference
    parts: list = field(default_factory=list)
    sha16: str = ""
    sha256: str = ""
    ext: str = ""
    size_bytes: int = 0
    refs: list = field(default_factory=list)    # [(参照の種類|None, Placement)]
    rel_path: str = ""
    transcript_rel: str = ""
    transcribed: bool = None        # None = 出力先未指定で未確認
    svg_text_total: int = None
    svg_text_nonempty: int = None
    svg_parse_error: bool = False
    image_format: str = ""          # Pillow が判定した形式（SVG は "SVG"）
    pixels: tuple = None            # (幅, 高さ)。復号できない・SVG は None
    undecodable: str = ""           # そのままでは画素へ復号できない理由

    @property
    def roles(self):
        return {r for r, _ in self.refs if r}

    @property
    def is_target(self):
        """転記対象か。OLE プレビューだけから参照されるバイト列は対象にしない
        （同じバイト列が通常の画像としても配置されていれば対象）。"""
        return self.status == "embedded" and any(
            r in DISPLAY_ROLES and p.kind != "ole_preview" for r, p in self.refs)


class Registry:
    """資料1件分の画像メディア。配置を見つけた順に登録し、転記対象はその場で抽出する。"""

    def __init__(self, z, media_dir: Path = None, rel_prefix: str = ""):
        self.z, self.media_dir, self.rel_prefix = z, media_dir, rel_prefix
        self.entries, self._by_key, self._part_sha = [], {}, {}
        self.scanned_parts = set()      # 配置として走査したパーツ（残りの走査と二重にしない）
        self.out_of_scope = []          # [(パーツ, 参照数)] テーマ・glossary 等

    def _entry(self, key, make):
        if key not in self._by_key:
            self._by_key[key] = make()
            self.entries.append(self._by_key[key])
        return self._by_key[key]

    def add(self, placement: Placement, refs) -> list:
        """配置1件とその参照 [(種類, 対象)] を登録し [(種類, Entry)] を返す。

        表示用参照が無い配置は配置ごとに1項目（pptx と同じ。集約すると別の絵が混ざる）。
        """
        out = []
        if not any(r in DISPLAY_ROLES for r, _ in refs):
            e = Entry(part=f"(表示用参照なし {placement.location})", status="no_reference")
            self.entries.append(e)
            e.refs.append((None, placement))
            out.append((None, e))
        for role, target in refs:
            if target.startswith("external:"):
                e = self._entry(target, lambda t=target: Entry(part=t, status="external"))
            elif target.startswith("unresolved:"):
                e = self._entry((placement.part, target),
                                lambda t=target: Entry(part=t, status="unresolved_rel"))
            elif target not in self.z.namelist():
                e = self._entry(("missing", target),
                                lambda t=target: Entry(part=t, status="missing_part"))
            else:
                if target not in self._part_sha:
                    data = self.z.read(target)
                    self._part_sha[target] = (hashlib.sha256(data).hexdigest(), data)
                sha, data = self._part_sha[target]
                e = self._entry(sha, lambda t=target, s=sha, d=data: self._embedded(t, s, d))
                if target not in e.parts:
                    e.parts.append(target)
            e.refs.append((role, placement))
            if e.status == "embedded" and e.is_target and not e.rel_path:
                self._store(e, self._part_sha[e.part][1])
            out.append((role, e))
        return out

    def _embedded(self, part, sha, data) -> Entry:
        ext = Path(part).suffix.lower()
        e = Entry(part=part, parts=[part], sha16=sha[:16], sha256=sha,
                  ext=ext if _SAFE_EXT.match(ext) else ".bin", size_bytes=len(data))
        _probe(e, data)
        return e

    def _store(self, e: Entry, data: bytes):
        if e.image_format == "SVG" and e.svg_text_total is None and not e.svg_parse_error:
            _count_svg_text(e, data)
        if self.media_dir is None:
            return
        self.media_dir.mkdir(parents=True, exist_ok=True)
        dest = self.media_dir / (e.sha16 + e.ext)
        if not dest.exists() or dest.read_bytes() != data:
            dest.write_bytes(data)      # ハッシュ名でも中身が違えば（壊れた既存等）書き直す
        e.rel_path = f"{self.rel_prefix}{dest.name}"
        e.transcript_rel = f"{self.rel_prefix}{e.sha16}{TRANSCRIPT_SUFFIX}"
        tr = self.media_dir / (e.sha16 + TRANSCRIPT_SUFFIX)
        e.transcribed = tr.exists() and bool(tr.read_text(encoding="utf-8", errors="replace").strip())




# ------------------------------------------------------------------ 配置の発見
def _ancestors(el):
    a = el.getparent()
    while a is not None:
        yield a
        a = a.getparent()


def _first_local(el, name):
    return next((e for e in el.iter() if _local(e) == name), None)


def _cnvpr(el):
    return _first_local(el, "cNvPr")


def _group_scale(el):
    """祖先グループ（grpSp / wgp）の ext/chExt の積。回転したグループの歪みは未補正。"""
    sx = sy = 1.0
    for a in _ancestors(el):
        if _local(a) in ("grpSp", "wgp"):
            xfrm = next((e for e in a.iter() if _local(e) == "xfrm"
                         and _local(e.getparent()) == "grpSpPr"), None)
            if xfrm is None:
                continue
            ext, ch = xfrm.find(f"{{{A}}}ext"), xfrm.find(f"{{{A}}}chExt")
            if ext is not None and ch is not None:
                for k, i in (("cx", 0), ("cy", 1)):
                    try:
                        s = int(ext.get(k)) / int(ch.get(k))
                    except (TypeError, ValueError, ZeroDivisionError):
                        s = 1.0
                    if i == 0:
                        sx *= s
                    else:
                        sy *= s
    return sx, sy


def _xfrm(el):
    """図形自身の xfrm（spPr / grpSpPr 直下。子の図形のものは拾わない）。"""
    for ch in el:
        if _local(ch) in ("spPr", "grpSpPr"):
            x = ch.find(f"{{{A}}}xfrm")
            if x is not None:
                return x
    return el.find(f"{{{A}}}xfrm")


def _emu_size(el, fallback_ext=None):
    """(大きさインチ|None, 回転等の事実)。"""
    facts, ext, xfrm = [], None, _xfrm(el) if el is not None else None
    if xfrm is not None:
        ext = xfrm.find(f"{{{A}}}ext")
        rot = xfrm.get("rot")
        if rot and int(rot) % (360 * 60000):
            facts.append(f"回転={int(rot) / 60000.0:g}°（大きさは回転前の外形）")
    if ext is None:
        ext = fallback_ext
    if ext is None:
        return None, facts
    try:
        cx, cy = int(ext.get("cx")), int(ext.get("cy"))
    except (TypeError, ValueError):
        return None, facts
    sx, sy = _group_scale(el) if el is not None else (1.0, 1.0)
    return (cx * sx / EMU_IN, cy * sy / EMU_IN), facts


def _blip_refs(blip, host_rels) -> list:
    out = []
    def add(role, rid, external=False):
        if rid is not None:
            out.append((role, target_of(host_rels, rid, external)))
    add("a:blip", blip.get(f"{{{R}}}embed"))
    add("a:blip(r:link)", blip.get(f"{{{R}}}link"), external=True)
    for e in blip.iter(f"{{{ASVG}}}svgBlip"):
        add("asvg:svgBlip", e.get(f"{{{R}}}embed"))
        add("asvg:svgBlip", e.get(f"{{{R}}}link"), external=True)
    for e in blip.iter(f"{{{A14}}}imgLayer"):
        add(LAYER_ROLE, e.get(f"{{{R}}}embed"))
    return out


def _crop_fact(blip_fill):
    r = blip_fill.find(f"{{{A}}}srcRect") if blip_fill is not None else None
    vals = {k: r.get(k) for k in ("l", "t", "r", "b") if r is not None and r.get(k) not in (None, "0")}
    return ([f"切り抜きあり（a:srcRect {vals}、100000=100%。抽出画像は切り抜き前の全体で、"
              "見えている範囲とは違う）"] if vals else [])


def _shape_facts(el, p: Placement):
    cnv = _cnvpr(el)
    if cnv is not None:
        p.shape_id, p.name = cnv.get("id", ""), cnv.get("name", "")
        p.alt, p.title = cnv.get("descr", ""), cnv.get("title", "")
        if cnv.get("hidden") in ("1", "true"):
            p.facts.append("非表示図形（cNvPr hidden）")
    return p


def _docx_docpr(el, p: Placement):
    """wp:inline / wp:anchor の docPr。グループ内ではグループの説明なので使わない。"""
    if any(_local(a) in ("grpSp", "wgp") for a in _ancestors(el)):
        return
    for a in _ancestors(el):
        if _local(a) in ("inline", "anchor") and _ns(a) == WP:
            if a.get("hidden") in ("1", "true"):
                p.facts.append("非表示の浮動図形（wp:anchor hidden）")
            p.facts.append("浮動配置（wp:anchor）" if _local(a) == "anchor" else "行内配置（wp:inline）")
            d = a.find(f"{{{WP}}}docPr")
            if d is not None:
                p.alt = p.alt or d.get("descr", "")
                p.title = p.title or d.get("title", "")
                p.name = p.name or d.get("name", "")
            return


_VML_UNIT = {"pt": 1 / 72.0, "in": 1.0, "cm": 1 / 2.54, "mm": 1 / 25.4, "pc": 1 / 6.0,
             "px": 1 / 96.0}


def _vml_style(shape) -> dict:
    out = {}
    for part in (shape.get("style", "") if shape is not None else "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            out[k.strip()] = v.strip()
    return out


def _vml_size(shape):
    style = _vml_style(shape)
    vals = []
    for k in ("width", "height"):
        m = re.fullmatch(r"([\d.]+)(pt|in|cm|mm|pc|px)", style.get(k, ""))
        vals.append(float(m.group(1)) * _VML_UNIT[m.group(2)] if m else None)
    return tuple(vals) if all(v is not None for v in vals) else None


def find_placements(root, part: str, host_rels: dict) -> list:
    """要素配下の画像配置 [(Placement, [(種類, 対象)])]。mc:Fallback 内は除く。

    位置（location）は呼び側が埋める。OLE プレビューの判定は docx の w:object だけ
    ここで行い、xlsx の VML（shapeId の対応）は呼び側で kind を付け替える。
    """
    out = []

    def walk(el):
        if el.tag == f"{{{MC}}}Fallback" or not isinstance(el.tag, str):
            return
        name, ns = _local(el), _ns(el)
        if name == "pic":   # pic:pic / xdr:pic / グラフ・SmartArt 描画パーツの pic（名前空間は生成器で増える）
            fill = next((e for e in el if _local(e) == "blipFill"), None)
            blip = fill.find(f"{{{A}}}blip") if fill is not None else None
            p = _shape_facts(el, Placement("picture", part, element=el))
            fallback = None
            for a in _ancestors(el):
                if _local(a) in ("inline", "anchor") and _ns(a) == WP:
                    fallback = a.find(f"{{{WP}}}extent")
                    break
            p.size_in, facts = _emu_size(el, fallback)
            p.facts += facts + _crop_fact(fill)
            _docx_docpr(el, p)
            out.append((p, _blip_refs(blip, host_rels) if blip is not None else []))
            return
        if name == "blipFill" and ns == A:
            blip = el.find(f"{{{A}}}blip")
            shape = next((a for a in _ancestors(el)
                          if _local(a) in ("wsp", "sp", "cxnSp", "grpSp", "wgp", "spPr")), None)
            host = shape if shape is not None and _local(shape) != "spPr" else None
            kind = "line_fill" if any(_local(a) == "ln" for a in _ancestors(el)) else "shape_fill"
            p = Placement(kind, part, element=el)
            if host is not None:
                _shape_facts(host, p)
                p.size_in, facts = _emu_size(host)
                p.facts += facts
            p.facts += _crop_fact(el)
            out.append((p, _blip_refs(blip, host_rels) if blip is not None else []))
            return
        if name in ("imagedata", "fill") and ns == V:
            rid = el.get(f"{{{R}}}id") or el.get(f"{{{O}}}relid") or el.get(f"{{{O}}}href")
            if name == "fill" and not rid:
                pass                    # 色だけの v:fill は画像ではない
            else:
                shape = next((a for a in _ancestors(el)
                              if _local(a) in ("shape", "rect", "oval", "roundrect", "background")), None)
                ole = any(_local(a) == "object" for a in _ancestors(el))
                p = Placement("ole_preview" if ole else
                              ("vml_picture" if name == "imagedata" else "vml_fill"),
                              part, element=el)
                if shape is not None:
                    p.shape_id = shape.get("id", "")
                    p.alt = shape.get("alt", "")
                    p.size_in = _vml_size(shape)
                    if _vml_style(shape).get("visibility") == "hidden":
                        p.facts.append("非表示図形（VML visibility:hidden）")
                p.title = el.get(f"{{{O}}}title", "") or el.get("title", "")
                role = "v:imagedata" if name == "imagedata" else "v:fill"
                out.append((p, [(role, target_of(host_rels, rid))] if rid else []))
                return
        if name == "blip" and ns == A:
            # pic / blipFill の外の a:blip（動画のポスター等）。黙って落とさない
            p = Placement("other", part, element=el)
            out.append((p, _blip_refs(el, host_rels)))
            return
        for ch in el:
            walk(ch)

    walk(root)
    return out


def count_references(root) -> int:
    """範囲外パーツ用の粗い数（a:blip と v:imagedata。mc:Fallback 除く）。"""
    n = 0
    def walk(el):
        nonlocal n
        if el.tag == f"{{{MC}}}Fallback" or not isinstance(el.tag, str):
            return
        if (_local(el), _ns(el)) in (("blip", A), ("imagedata", V)):
            n += 1
        for ch in el:
            walk(ch)
    walk(root)
    return n


# ------------------------------------------------------------------ MD 出力
def _size_text(p: Placement) -> str:
    return (f"配置サイズ={p.size_in[0]:.2f}x{p.size_in[1]:.2f}インチ" if p.size_in
            else "配置サイズ=不明")


def status_text(e: Entry, role=None, placement: Placement = None) -> str:
    if e.status == "no_reference":
        return "表示用メディア参照が無い（a:blip・asvg:svgBlip・v:imagedata 等が無い）。抽出・転記の対象なし"
    if e.status == "external":
        return f"外部リンク画像={e.part[len('external:'):]}（ファイルに埋め込まれていない。抽出・転記の対象外）"
    if e.status == "unresolved_rel":
        return f"参照先が解決できない（{e.part[len('unresolved:'):]} が {placement.part if placement else ''} の rels に無い）"
    if e.status == "missing_part":
        return f"メディアが見つからない（参照先パーツ {e.part} が無い）"
    base = f"メディア={','.join(e.parts)} sha256先頭16={e.sha16} {e.size_bytes}バイト"
    if e.pixels:
        base += f" {e.pixels[0]}x{e.pixels[1]}画素"
    if e.undecodable:
        base += f"; {e.undecodable}"
    if e.svg_parse_error:
        base += "; SVGをXMLとして読めなかった（<text>要素数は未計数）"
    elif e.svg_text_total is not None:
        base += (f"; SVG内<text>要素={e.svg_text_total}（うち空でない{e.svg_text_nonempty}。"
                 "本文は正本に抽出していない。転記の対象）")
    if role == LAYER_ROLE:
        return base + "; blip拡張の画像レイヤー参照のためこの参照は抽出・転記の対象外（記録のみ）"
    if placement is not None and placement.kind == "ole_preview" and not e.is_target:
        return base + "; OLEの代替表示のため抽出・転記の対象にしていない（記録のみ）"
    if not e.is_target:
        return base + "; 抽出・転記の対象外（記録のみ）"
    if not e.rel_path:
        return base + "; 抽出先=未抽出（出力先が指定されていない）"
    tr = (f"転記あり={e.transcript_rel}（エージェントの視覚読み取り。機械抽出ではなく検証対象外。正本には取り込まない）"
          if e.transcribed else f"転記なし（置き場={e.transcript_rel}）")
    return f"{base}; 抽出先={e.rel_path}; {tr}"


def placement_notes(registered) -> list:
    """[(Placement, [(種類, Entry)])] -> 変換器行。"""
    out = []
    for p, refs in registered:
        facts = [p.label, f"位置={p.location}", _size_text(p)]
        if p.shape_id:
            facts.append(f"図形id={p.shape_id}")
        if p.name:
            facts.append(f"名前={p.name!r}")
        if p.alt:
            facts.append(f"代替テキスト={p.alt}")
        if p.title:
            facts.append(f"題名={p.title}")
        facts += p.facts
        facts.append("画像内の文字は正本に未抽出（SVGの<text>も件数だけ）")
        facts += [(f"画像参照[{role}]: " if role else "") + status_text(e, role, p)
                  for role, e in refs]
        out.append(note("; ".join(facts)))
    return out


def _counts_note(registry: Registry) -> str:
    ms = summary(registry)
    return note(f"画像の件数: 配置{ms['placements']}件／メディア参照{ms['media_references']}件／"
                f"転記対象の一意バイト列{ms['unique_media']}件／一覧項目{len(registry.entries)}件"
                "（外部・参照切れ・記録のみを含む）。配置注記や参照の出現回数を"
                "一意画像数と読まないこと（同じバイト列の繰り返しと、1配置の複数参照がある）。")


def media_section(registry: Registry, fname: str, media_prefix: str,
                  fallback_parts=()) -> list:
    """末尾の画像一覧（pptx と同じ形）＋一覧に出ないメディアの列挙。"""
    known = {p for e in registry.entries for p in e.parts}
    extra = [(p, "mc:Fallback 内の互換用コピー・プレビュー" if p in fallback_parts
              else "走査した配置からは辿れない（未参照・範囲外パーツ等）")
             for p in sorted(registry.z.namelist())
             if p.startswith(media_prefix) and not p.endswith("/") and p not in known]
    if not registry.entries and not extra and not registry.out_of_scope:
        return []
    out = [struct_heading("画像一覧"),
           note("画像配置をメディア単位にまとめた一覧。同じバイト列は1つにまとめ、参照箇所と参照の種類を並べる"
                "（表示用は a:blip と asvg:svgBlip の2経路があり、両方ある配置は両方出す。a14:imgLayer と"
                "OLE代替表示は記録のみ。表示用参照の無い配置は配置ごとに1項目）。"
                "画像内の文字は正本に機械抽出していない（SVGの<text>は件数だけ）。"
                "転記はエージェントの視覚読み取りで、正本には取り込まない。"
                "転記の順序の材料は出力ルートの _image-priority.md / .json"),
           _counts_note(registry)]
    for e in registry.entries:
        refs = ", ".join(f"{p.location}" + (f"[{role}]" if role else "") for role, p in e.refs)
        out.append(src(fname, f"画像 {e.part}"))
        out.append(note(f"{status_text(e, placement=e.refs[0][1] if e.refs else None)}; "
                        f"参照={len(e.refs)}箇所（{refs}）"))
    if extra:
        out.append(note(f"転記対象の一覧に出ないメディア {len(extra)}件"
                        f"（{media_prefix} のファイル数と上の一覧の差はこれ。抽出・転記の対象にしていない）: "
                        + "; ".join(f"{p}（{why}）" for p, why in extra)))
    if registry.out_of_scope:
        out.append(note("範囲外パーツ（テーマ・スタイル・glossary 等の書式定義や文書部品）の中の"
                        "画像参照（配置として抽出していない）: "
                        + "; ".join(f"{p} {n}件" for p, n in registry.out_of_scope)))
    return out + [""]


def fallback_media(z, parts) -> set:
    """mc:Fallback 内から参照されるメディア（プレビュー等）。"""
    out = set()
    for part in parts:
        if part not in z.namelist() or not part.endswith((".xml", ".vml")):
            continue
        try:
            root = etree.fromstring(z.read(part))
        except etree.XMLSyntaxError:
            continue
        host = rels(z, part)
        for fb in root.iter(f"{{{MC}}}Fallback"):
            for el in fb.iter():
                if not isinstance(el.tag, str):
                    continue
                rid = (el.get(f"{{{R}}}embed") or el.get(f"{{{R}}}id")
                       or el.get(f"{{{O}}}relid"))
                if rid and rid in host and not host[rid][2]:
                    out.add(host[rid][1])
    return out


def summary(registry: Registry) -> dict:
    entries = registry.entries
    targets = [e for e in entries if e.is_target]
    refs = [(r, p, e) for e in entries for r, p in e.refs]
    placements = {id(p) for _, p, _ in refs}
    kinds = {}
    for p in {id(p): p for _, p, _ in refs}.values():
        kinds[p.kind] = kinds.get(p.kind, 0) + 1
    return {
        "placements": len(placements),
        "placements_by_kind": kinds,
        "media_references": sum(1 for r, _, _ in refs if r),
        "display_references": sum(1 for r, _, _ in refs if r in DISPLAY_ROLES),
        "svg_references": sum(1 for r, _, _ in refs if r == "asvg:svgBlip"),
        "unique_media": len(targets),
        "unique_svg_media": sum(1 for e in targets if e.image_format == "SVG"),
        "external_links": sum(1 for _, _, e in refs if e.status == "external"),
        "img_layer_references": sum(1 for r, _, _ in refs if r == LAYER_ROLE),
        "ole_preview_placements": kinds.get("ole_preview", 0),
        "missing_part_references": sum(1 for _, _, e in refs if e.status == "missing_part"),
        "unresolved_rel_references": sum(1 for _, _, e in refs if e.status == "unresolved_rel"),
        "unreferenced_pictures": sum(1 for e in entries if e.status == "no_reference"),
        "extracted": sum(1 for e in targets if e.rel_path),
        "transcribed": sum(1 for e in targets if e.transcribed),
        "untranscribed": sum(1 for e in targets if e.transcribed is False),
        "unchecked": sum(1 for e in targets if e.transcribed is None),
        "undecodable": sum(1 for e in targets if e.undecodable),
        "with_alt_text": len({id(p) for _, p, _ in refs if p.alt}),
        "out_of_scope_references": sum(n for _, n in registry.out_of_scope),
    }
