"""pptx のXMLを直接読み、図形を絶対座標つきの事実の集合に落とす（グループ入れ子は座標変換して展開）。"""
from __future__ import annotations

import posixpath
import re
import zipfile
from dataclasses import dataclass, field

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"   # Office SVG 拡張 asvg:svgBlip
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"        # a14:imgProps/a14:imgLayer
EMU_IN = 914400.0


def a(t): return f"{{{A}}}{t}"
def p(t): return f"{{{P}}}{t}"
def r(t): return f"{{{R}}}{t}"


@dataclass
class Shape:
    id: int
    name: str
    kind: str                      # sp | cxn | pic | table | group
    z: int                         # 展開後の描画順（大きいほど前面）
    group_path: list = field(default_factory=list)   # 親グループの id 列（外側→内側）
    box: tuple = None              # (x, y, w, h) EMU。不明なら None
    prst: str = ""
    paragraphs: list = field(default_factory=list)   # 段落ごとの文字列
    hidden: bool = False
    fill: str = ""                 # solid の RRGGBB。無ければ ""
    text_colors: list = field(default_factory=list)
    strike: bool = False
    # コネクタ
    begin_id: int = None
    end_id: int = None
    head_arrow: bool = False       # 始点側に矢尻
    tail_arrow: bool = False       # 終点側に矢尻
    begin_pt: tuple = None
    end_pt: tuple = None
    # 表
    table: list = None             # [[セル文字列]]
    table_merges: list = None
    alt: str = ""
    placeholder: str = ""
    rot: float = 0.0               # 時計回りの回転（度）。xfrm@rot/60000
    flip_h: bool = False
    flip_v: bool = False
    rotated_in_group: bool = False  # 回転/反転したグループの中（子の座標は未補正。近似）
    # 画像（p:pic）。1配置が複数のメディアを指すことがある（下記 _pic_refs）
    media_refs: list = field(default_factory=list)  # [(参照の種類, パーツ名 | "external:URL" | "unresolved:rId")]
    graphic: tuple = None        # グラフ/SmartArt 参照 (embedded.graphic_items の1件)
    ole: dict = None             # OLE の事実 {progId, part, name, extra}
    fields: list = field(default_factory=list)  # a:fld [(type, 保存された結果)]

    def vis_box(self):
        """描画上の外接矩形（回転を反映した軸平行の箱）。box が無ければ None。"""
        if not self.box:
            return None
        if not self.rot % 180:
            return self.box
        x, y, w, h = self.box
        cx, cy = x + w / 2.0, y + h / 2.0
        pts = [_rotate(px, py, cx, cy, self.rot) for px, py in ((x, y), (x + w, y), (x, y + h), (x + w, y + h))]
        xs, ys = [q[0] for q in pts], [q[1] for q in pts]
        return (min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))


@dataclass
class Slide:
    index: int
    path: str
    hidden: bool
    shapes: list
    notes: list
    size: tuple
    rels: dict = field(default_factory=dict)


def _rotate(x, y, cx, cy, deg):
    """画面座標（y 下向き）で中心 (cx,cy) まわりに時計回り deg 度回す。OOXML の rot と同じ向き。"""
    import math
    if not deg % 360:
        return (x, y)
    t = math.radians(deg)
    dx, dy = x - cx, y - cy
    return (cx + dx * math.cos(t) - dy * math.sin(t), cy + dx * math.sin(t) + dy * math.cos(t))


def _xfrm(el):
    x = el.find(f".//{a('xfrm')}") if el.tag != p("graphicFrame") else el.find(p("xfrm"))
    return x


def _read_xfrm(x):
    if x is None:
        return None, False, False
    off, ext = x.find(a("off")), x.find(a("ext"))
    if off is None or ext is None:
        return None, False, False
    box = (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))
    return box, x.get("flipH") == "1", x.get("flipV") == "1"


def _rot(x) -> float:
    return (int(x.get("rot", "0")) / 60000.0) % 360 if x is not None else 0.0


def para_texts(txbody) -> list:
    out = []
    if txbody is None:
        return out
    for para in txbody.findall(a("p")):
        buf = []
        for ch in para:
            if ch.tag in (a("r"), a("fld")):
                t = ch.find(a("t"))
                buf.append(t.text or "" if t is not None else "")
            elif ch.tag == a("br"):
                buf.append("\n")
        out.append("".join(buf))
    return out


def _colors(txbody):
    cols, strike = [], False
    if txbody is None:
        return cols, strike
    for rp in txbody.iter(a("rPr")):
        if rp.get("strike") in ("sngStrike", "dblStrike"):
            strike = True
        c = rp.find(f"{a('solidFill')}/{a('srgbClr')}")
        if c is not None and c.get("val") not in cols:
            cols.append(c.get("val"))
    return cols, strike


def _solid_fill(sppr):
    if sppr is None:
        return ""
    f = sppr.find(f"{a('solidFill')}/{a('srgbClr')}")
    return f.get("val") if f is not None else ""


def _table(gf):
    tbl = gf.find(f".//{a('tbl')}")
    if tbl is None:
        return None, None
    rows, merges = [], []
    for ri, tr in enumerate(tbl.findall(a("tr")), 1):
        row = []
        for ci, tc in enumerate(tr.findall(a("tc")), 1):
            row.append("\n".join(para_texts(tc.find(a("txBody")))))
            gs, rs = tc.get("gridSpan"), tc.get("rowSpan")
            if gs and int(gs) > 1:
                merges.append(f"行{ri}列{ci}: 横{gs}セル結合")
            if rs and int(rs) > 1:
                merges.append(f"行{ri}列{ci}: 縦{rs}セル結合")
            if tc.get("hMerge") or tc.get("vMerge"):
                merges.append(f"行{ri}列{ci}: 結合に含まれる（空）")
        rows.append(row)
    return rows, merges


class _Walker:
    def __init__(self, layout_boxes, rels=None):
        self.shapes, self.z = [], 0
        self.layout_boxes = layout_boxes
        self.rels = rels or {}
        self.rot_groups = set()   # 回転・反転を持つグループの id（子の座標は補正しない）

    def walk(self, container, tf, path):
        """tf = (ox, oy, sx, sy): 子座標 -> スライド絶対座標の変換 x' = ox + (x-?)... 展開済みの形で持つ。"""
        for el in container:
            tag = etree.QName(el).localname
            if tag in ("sp", "cxnSp", "pic", "graphicFrame"):
                self._add(el, tag, tf, path)
            elif tag == "grpSp":
                self._group(el, tf, path)
            elif tag == "AlternateContent":
                self._alternate(el, tf, path)
            elif tag == "oleObj":
                self._ole(el, None, tf, path)

    def _alternate(self, el, tf, path):
        """mc:AlternateContent は Choice を正とする（Fallback は同内容の互換用コピー）。

        実物の OLE（think-cell 等）はここに入っていて、Choice 側の p:oleObj には
        図形id・位置が無く、Fallback のプレビュー画像だけが持つ。
        """
        from .embedded import MC
        choice = el.find(f"{{{MC}}}Choice")
        fallback = el.find(f"{{{MC}}}Fallback")
        host = choice if choice is not None else fallback
        if host is None:
            return
        for ch in host:
            if etree.QName(ch).localname == "oleObj":
                self._ole(ch, fallback, tf, path)
            else:
                self.walk(host, tf, path)
                return

    def _ole(self, el, fallback, tf, path):
        pic = fallback.find(f".//{p('pic')}") if fallback is not None else el.find(p("pic"))
        nv = pic.find(f".//{p('cNvPr')}") if pic is not None else None
        box, fh, fv = _read_xfrm(pic.find(f"{p('spPr')}/{a('xfrm')}") if pic is not None else None)
        if box is not None:
            box = (int(round(tf[0] + box[0] * tf[2])), int(round(tf[1] + box[1] * tf[3])),
                   int(round(box[2] * tf[2])), int(round(box[3] * tf[3])))
        rid = el.get(r("id"))
        s = Shape(int(nv.get("id")) if nv is not None else 0, el.get("name", ""), "ole",
                  self.z, list(path), box, hidden=nv is not None and nv.get("hidden") == "1")
        self.z += 1
        s.ole = {"progId": el.get("progId", ""),
                 "part": self.rels.get(rid, ("", f"unresolved:{rid}"))[1],
                 "extra": "; ".join([f"name={el.get('name')!r}"]
                                    + [f"{k}={el.get(k)}" for k in ("showAsIcon", "imgW", "imgH") if el.get(k)]
                                    + (["図形id・位置・非表示は Fallback のプレビュー画像のもの"] if nv is not None else []))}
        self.shapes.append(s)

    def _group(self, el, tf, path):
        nv = el.find(f"{p('nvGrpSpPr')}/{p('cNvPr')}")
        x = el.find(f"{p('grpSpPr')}/{a('xfrm')}")
        gid = int(nv.get("id"))
        box_abs = None
        if x is not None and x.find(a("off")) is not None:
            off, ext = x.find(a("off")), x.find(a("ext"))
            choff, chext = x.find(a("chOff")), x.find(a("chExt"))
            ox, oy, cx, cy = int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))
            qx, qy = int(choff.get("x")), int(choff.get("y"))
            qw, qh = int(chext.get("cx")) or 1, int(chext.get("cy")) or 1
            # 子座標 -> 親座標 -> 絶対
            sx, sy = cx / qw, cy / qh
            ptx = (lambda v, tf=tf, ox=ox, qx=qx, sx=sx: tf[0] + (ox + (v - qx) * sx) * tf[2])
            pty = (lambda v, tf=tf, oy=oy, qy=qy, sy=sy: tf[1] + (oy + (v - qy) * sy) * tf[3])
            new_tf = (ptx(0), pty(0), sx * tf[2], sy * tf[3])
            box_abs = (tf[0] + ox * tf[2], tf[1] + oy * tf[3], cx * tf[2], cy * tf[3])
            new_tf = (tf[0] + (ox - qx * sx) * tf[2], tf[1] + (oy - qy * sy) * tf[3], sx * tf[2], sy * tf[3])
        else:
            new_tf = tf
        g = Shape(gid, nv.get("name", ""), "group", self.z, list(path),
                  tuple(int(round(v)) for v in box_abs) if box_abs else None,
                  hidden=nv.get("hidden") == "1")
        if x is not None and (_rot(x) or x.get("flipH") == "1" or x.get("flipV") == "1"):
            g.rot, g.flip_h, g.flip_v = _rot(x), x.get("flipH") == "1", x.get("flipV") == "1"
            self.rot_groups.add(gid)
        g.rotated_in_group = any(i in self.rot_groups for i in path)
        self.shapes.append(g)
        self.z += 1
        self.walk(el, new_tf, path + [gid])

    def _add(self, el, tag, tf, path):
        nv = el.find(f".//{p('cNvPr')}")
        sid, name = int(nv.get("id")), nv.get("name", "")
        sppr = el.find(p("spPr"))
        xf = el.find(p("xfrm")) if tag == "graphicFrame" else (sppr.find(a("xfrm")) if sppr is not None else None)
        box, fh, fv = _read_xfrm(xf)
        ph = el.find(f".//{p('ph')}")
        placeholder = ""
        if ph is not None:
            placeholder = f"{ph.get('type', 'body')}:{ph.get('idx', '0')}"
            if box is None:
                box = lookup_box(self.layout_boxes, ph.get("type", "body"), ph.get("idx", "0"))
                tf = (0, 0, 1, 1)
        if box is not None:
            box = (int(round(tf[0] + box[0] * tf[2])), int(round(tf[1] + box[1] * tf[3])),
                   int(round(box[2] * tf[2])), int(round(box[3] * tf[3])))
        s = Shape(sid, name, {"sp": "sp", "cxnSp": "cxn", "pic": "pic", "graphicFrame": "table"}[tag],
                  self.z, list(path), box, hidden=nv.get("hidden") == "1",
                  alt=nv.get("descr", ""), placeholder=placeholder)
        self.z += 1
        s.rot, s.flip_h, s.flip_v = _rot(xf), fh, fv
        s.rotated_in_group = any(i in self.rot_groups for i in path)
        if tag == "pic":
            s.media_refs = self._pic_refs(el)
        geom = sppr.find(a("prstGeom")) if sppr is not None else None
        s.prst = geom.get("prst", "") if geom is not None else ("" if sppr is None or sppr.find(a("custGeom")) is None else "custGeom")
        s.fill = _solid_fill(sppr)
        tx = el.find(p("txBody"))
        s.paragraphs = para_texts(tx)
        s.text_colors, s.strike = _colors(tx)
        if tag == "graphicFrame":
            s.table, s.table_merges = _table(el)
            if s.table is None:
                s.kind = "other-frame"
                from . import embedded
                items = embedded.graphic_items(el, self.rels)
                s.graphic = items[0] if items else None
                ole = next((e for e in el.iter(p("oleObj"))
                            if not any(x.tag == f"{{{embedded.MC}}}Fallback" for x in e.iterancestors())), None)
                if ole is not None:   # 実物の OLE は graphicFrame > mc:AlternateContent > p:oleObj
                    s.kind = "ole"
                    rid = ole.get(r("id"))
                    s.ole = {"progId": ole.get("progId", ""),
                             "part": self.rels.get(rid, ("", f"unresolved:{rid}"))[1],
                             "extra": "; ".join([f"name={ole.get('name')!r}"] + [f"{k}={ole.get(k)}"
                                                for k in ("showAsIcon", "imgW", "imgH") if ole.get(k)])}
        s.fields = [(f.get("type", ""), (f.find(a("t")).text or "") if f.find(a("t")) is not None else "")
                    for f in el.iter(a("fld"))]
        if tag == "cxnSp":
            self._connector(el, s, sppr, box, fh, fv)
        self.shapes.append(s)

    def _pic_refs(self, el) -> list:
        """p:pic のメディア参照を全部拾う。表示用は a:blip と asvg:svgBlip の2経路ある。

        - a:blip/@r:embed（PNG等の埋め込み）/ @r:link（外部リンク）
        - asvg:svgBlip/@r:embed（a:blip の a:extLst 内にある Office SVG 拡張）。
          a:blip に @r:embed が無く SVG だけの配置が実物にある（identity.pptx の
          187配置中51配置）。両方ある配置（SVG＋互換用ラスター等）もありうるので、
          どちらかに決めず両方を参照として残す
        - a14:imgLayer/@r:embed（a:blip 拡張の画像レイヤー。identity では HD Photo
          (.wdp) 10参照）。表示用メディアとは別種なので種類を分けて残す
        rels に無い rId は "unresolved:rId" として残す（参照が無かったことにしない）。
        """
        blip = el.find(f"{p('blipFill')}/{a('blip')}")
        if blip is None:
            return []
        out = []

        def add(role, rid, external=False):
            if rid is None:
                return
            rel = self.rels.get(rid)
            out.append((role, f"unresolved:{rid}" if rel is None
                        else ("external:" + rel[1]) if external else rel[1]))

        add("a:blip", blip.get(r("embed")))
        add("a:blip(r:link)", blip.get(r("link")), external=True)
        for e in blip.iter(f"{{{ASVG}}}svgBlip"):
            add("asvg:svgBlip", e.get(r("embed")))
            add("asvg:svgBlip", e.get(r("link")), external=True)
        for e in blip.iter(f"{{{A14}}}imgLayer"):
            add("a14:imgLayer", e.get(r("embed")))
        return out

    def _connector(self, el, s, sppr, box, fh, fv):
        cnv = el.find(f"{p('nvCxnSpPr')}/{p('cNvCxnSpPr')}")
        st, en = cnv.find(a("stCxn")), cnv.find(a("endCxn"))
        s.begin_id = int(st.get("id")) if st is not None else None
        s.end_id = int(en.get("id")) if en is not None else None
        ln = sppr.find(a("ln")) if sppr is not None else None
        if ln is not None:
            for tag, attr in (("headEnd", "head_arrow"), ("tailEnd", "tail_arrow")):
                e = ln.find(a(tag))
                if e is not None and e.get("type") not in (None, "none"):
                    setattr(s, attr, True)
        if box:
            # 反転を先に、回転（箱の中心まわり・時計回り）を後に適用する（OOXML の xfrm の定義どおり）
            x, y, w, h = box
            cx, cy = x + w / 2.0, y + h / 2.0
            b = (x + (w if fh else 0), y + (h if fv else 0))
            e = (x + (0 if fh else w), y + (0 if fv else h))
            s.begin_pt = tuple(int(round(v)) for v in _rotate(b[0], b[1], cx, cy, s.rot))
            s.end_pt = tuple(int(round(v)) for v in _rotate(e[0], e[1], cx, cy, s.rot))


def _rels(z, part):
    d, base = posixpath.split(part)
    relp = posixpath.join(d, "_rels", base + ".rels")
    if relp not in z.namelist():
        return {}
    root = etree.fromstring(z.read(relp))
    out = {}
    for rel in root.findall(f"{{{PR}}}Relationship"):
        tgt = rel.get("Target")
        if rel.get("TargetMode") != "External":
            tgt = posixpath.normpath(posixpath.join(d, tgt)) if not tgt.startswith("/") else tgt[1:]
            from urllib.parse import unquote
            if tgt not in z.namelist() and unquote(tgt) in z.namelist():
                tgt = unquote(tgt)      # OPC の URI 符号化（%20 等）
        out[rel.get("Id")] = (rel.get("Type").rsplit("/", 1)[-1], tgt)
    return out


_ALIAS = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}


def _ph_boxes(z, part, out):
    if not part or part not in z.namelist():
        return
    for sp in etree.fromstring(z.read(part)).iter(p("sp")):
        ph = sp.find(f".//{p('ph')}")
        box, _, _ = _read_xfrm(sp.find(f"{p('spPr')}/{a('xfrm')}"))
        if ph is not None and box:
            t = ph.get("type", "body")
            out.setdefault((t, ph.get("idx", "0")), box)
            out.setdefault((t, None), box)


def _layout_boxes(z, layout_path):
    """プレースホルダの継承位置。レイアウト -> スライドマスタの順に補う。"""
    out = {}
    _ph_boxes(z, layout_path, out)
    if layout_path and layout_path in z.namelist():
        master = next((t for k, t in _rels(z, layout_path).values() if k == "slideMaster"), None)
        _ph_boxes(z, master, out)
    return out


def lookup_box(boxes, ph_type, idx):
    for t in (ph_type, _ALIAS.get(ph_type)):
        if t and ((t, idx) in boxes or (t, None) in boxes):
            return boxes.get((t, idx)) or boxes.get((t, None))
    return None


def _notes(z, notes_path):
    out = []
    if not notes_path:
        return out
    for sp in etree.fromstring(z.read(notes_path)).iter(p("sp")):
        ph = sp.find(f".//{p('ph')}")
        if ph is not None and ph.get("type") in ("sldImg", "sldNum", "hdr", "dt", "ftr"):
            continue
        out += [t for t in para_texts(sp.find(p("txBody"))) if t.strip()]
    return out


def load(path) -> list:
    z = zipfile.ZipFile(path)
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    sz = pres.find(p("sldSz"))
    size = (int(sz.get("cx")), int(sz.get("cy")))
    prels = _rels(z, "ppt/presentation.xml")
    slides = []
    for i, sid in enumerate(pres.find(p("sldIdLst")), 1):
        sp_path = prels[sid.get(r("id"))][1]
        root = etree.fromstring(z.read(sp_path))
        rels = _rels(z, sp_path)
        layout = next((t for k, t in rels.values() if k == "slideLayout"), None)
        notes = next((t for k, t in rels.values() if k == "notesSlide"), None)
        w = _Walker(_layout_boxes(z, layout), rels)
        w.walk(root.find(f"{p('cSld')}/{p('spTree')}"), (0, 0, 1, 1), [])
        slides.append(Slide(i, sp_path, root.get("show") == "0", w.shapes, _notes(z, notes), size, rels))
    return slides


def inch(v):
    return round(v / EMU_IN, 2)


def is_arrow_geom(prst: str) -> bool:
    return bool(re.search(r"[Aa]rrow", prst)) and "Callout" not in prst
