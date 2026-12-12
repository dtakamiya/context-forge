"""pdf の忠実MD化: 描画結果のテキスト層を、ページ単位・座標つき描画行として出す。

正本の定義と限界は DESIGN.md「pdf: 描画結果を正本とする」。要点:
- PDF に段落・表・読み順の正本は無い。pdfminer.six のレイアウト推定は使わず、
  文字（LTChar）を直接集めて幾何で束ねる決定的方式（上から下、行内は左から右）。
  表のセル・見出し・ヘッダー/フッターの区別は捏造しない。多段組みは行ごとに混ざる。
- 文字・座標・画像配置・ベクタは pdfminer.six、構造（文書情報・しおり・注釈・
  リンク・フォーム・添付等）は pypdf。検証器のページ文字は pypdf の別経路。
- ToUnicode で対応付けられない文字は U+FFFD＋喪失レポート。スキャン（全ページ
  テキスト層なし）は MD（抽出できる画像があれば画像も）は書くが失敗として扱う（forge_md.py）。
  パスワードが要る PDF は開かない。JavaScript は実行せず、添付は展開せず、
  外部参照・リンク先は辿らない。
"""
from __future__ import annotations

import hashlib
import io
import logging
import math
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

from pdfminer.converter import PDFPageAggregator
from pdfminer.layout import LTChar, LTCurve, LTFigure, LTImage, LTLine, LTRect
from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
from pdfminer.pdfpage import PDFPage
from pdfminer.pdftypes import resolve1
from pypdf import PdfReader

from .markup import front_matter, note, one_line, src, struct_heading

MAX_BYTES = 256 * 1024 * 1024
MAX_PAGES = 2000
MAX_CHARS = 5_000_000
MAX_IMAGE_PIXELS = 64_000_000
MAX_IMAGE_BYTES = 128 * 1024 * 1024
SEGMENT_GAP_EM = 0.75       # これ超（かつ4pt超）の横の隙間で断片を分ける
SPACE_GAP_EM = 0.18         # これ超の隙間には半角空白を補う（近似。検証は空白を見ない）


class PasswordProtectedError(Exception):
    """空パスワードで開けない暗号化 PDF。パスワードは受け付けない・探さない。"""


class PdfLimitError(Exception):
    """サイズ・ページ数・文字数の上限超過。切り捨てず失敗にする。"""


@dataclass
class PdfStats:
    pages: int = 0
    chars: int = 0
    lines: int = 0
    encrypted_empty_password: bool = False
    textless_pages: list = field(default_factory=list)
    undefined: Counter = field(default_factory=Counter)   # フォント名 -> ToUnicode で対応付けられない文字数
    control_chars: int = 0
    private_use_chars: int = 0
    white_chars: int = 0
    invisible_chars: int = 0
    outside_chars: int = 0
    vertical_chars: int = 0
    rotated_chars: int = 0
    vectors: Counter = field(default_factory=Counter)
    images: list = field(default_factory=list)             # 配置ごとの辞書
    annotations: int = 0
    annotation_appearances: int = 0
    links: int = 0
    outlines: int = 0
    fields: int = 0
    signatures: int = 0
    xfa: bool = False
    attachments: list = field(default_factory=list)
    javascript: int = 0
    actions: int = 0
    layers: int = 0
    xmp: bool = False
    struct_tree: bool = False
    metadata_keys: list = field(default_factory=list)
    parse_warnings: list = field(default_factory=list)
    structure_errors: list = field(default_factory=list)

    @property
    def no_text_layer(self) -> bool:
        return self.pages > 0 and len(self.textless_pages) == self.pages


class _Device(PDFPageAggregator):
    """LTChar に、pdfminer が捨てる事実（縦書き・描画モード・対応付け不能）を付ける。"""

    interpreter = None
    _undefined = False

    def handle_undefined_char(self, font, cid):
        self._undefined = True
        return "�"      # pdfminer 既定の (cid:N) を原文のように混ぜない

    def render_char(self, matrix, font, fontsize, scaling, rise, cid, ncs, graphicstate):
        self._undefined = False
        adv = super().render_char(matrix, font, fontsize, scaling, rise, cid, ncs, graphicstate)
        item = self.cur_item._objs[-1]
        item.cf_vertical = font.is_vertical()
        item.cf_undefined = self._undefined
        textstate = getattr(self.interpreter, "textstate", None)
        item.cf_render_mode = getattr(textstate, "render", 0)
        return adv


class _WarningCapture(logging.Handler):
    def __init__(self, sink):
        super().__init__(level=logging.WARNING)
        self.sink = sink

    def emit(self, record):
        self.sink.append(f"{record.name}: {record.getMessage()}"[:200])


def _f(v) -> str:
    return f"{float(v):.1f}"


def _escape(text: str) -> str:
    """描画行の固定構文用。\\ と | と < を逃がし（原文の <br> や <!-- を構文と混ぜない）、改行は <br>。"""
    return (text.replace("\\", "\\\\").replace("|", "\\|").replace("<", "\\<")
            .replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>"))


def _quote(text) -> str:
    """補助テキストの原文引用（1行）。\\ と < を逃がしてから改行を <br> にする。

    逃がさないと原文の literal な <br> や <!-- が改行印・HTMLコメントと混ざり、
    原文が MD にあるのに検証器が補助テキスト欠落と誤判定する（独立検証で実証）。
    | は引用行では構文ではないのでそのまま出す。
    """
    return "> " + one_line(str(text).replace("\\", "\\\\").replace("<", "\\<"))


def _is_white(c) -> bool:
    name = getattr(c.ncs, "name", "") if c.ncs else ""
    color = c.graphicstate.ncolor if c.graphicstate else None
    if name == "DeviceGray":
        return color == 1 or color == (1,) or color == [1]
    if name == "DeviceRGB" and isinstance(color, (tuple, list)):
        return len(color) == 3 and all(v == 1 for v in color)
    if name == "DeviceCMYK" and isinstance(color, (tuple, list)):
        return len(color) == 4 and all(v == 0 for v in color)
    return False


def _angle(c) -> float:
    a, b = c.matrix[0], c.matrix[1]
    return math.degrees(math.atan2(b, a)) if (a or b) else 0.0


def _clean(c, stats: PdfStats) -> str:
    out = []
    for ch in c.get_text():
        if (ord(ch) < 32 and ch not in "\t\n") or ord(ch) == 127:
            stats.control_chars += 1
            out.append("�")
        else:
            if 0xE000 <= ord(ch) <= 0xF8FF:
                stats.private_use_chars += 1
            out.append(ch)
    return "".join(out)


def _overlap(a0, a1, b0, b1) -> float:
    return max(0.0, min(a1, b1) - max(a0, b0))


def _cluster(chars, axis: str):
    """axis='y' なら高さの重なりで横行に、'x' なら横の重なりで縦の列に束ねる。

    行の基準区間は最初の文字の区間（広げていくと隣の行を鎖で飲み込むため）。
    重なり 0.25 は実物合わせ（0.35 ではスライドの表でフォントの違う数字だけ行が割れた）。
    """
    lo, hi = (lambda c: c.y0, lambda c: c.y1) if axis == "y" else (lambda c: c.x0, lambda c: c.x1)
    lines = []
    for c in chars:
        for line in lines:
            a0, a1 = line[0]
            if _overlap(a0, a1, lo(c), hi(c)) >= 0.25 * max(0.1, min(a1 - a0, hi(c) - lo(c))):
                line[1].append(c)
                break
        else:
            lines.append(((lo(c), hi(c)), [c]))
    return [cs for _, cs in lines]


def _segments(chars, pos, end):
    """進行方向の隙間で断片に分ける。pos/end は文字の開始/終了位置。"""
    segs, cur, prev = [], [], None
    for c in chars:
        if prev is not None:
            gap = pos(c) - end(prev)
            if gap > SEGMENT_GAP_EM * max(prev.size, c.size, 1) and gap > 4:
                segs.append(cur)
                cur = []
        cur.append(c)
        prev = c if prev is None or end(c) >= end(prev) else prev
    if cur:
        segs.append(cur)
    return segs


def _seg_text(chars, pos, end, texts) -> str:
    out, prev = [], None
    for c in chars:
        t = texts[id(c)]
        if prev is not None and pos(c) - end(prev) > SPACE_GAP_EM * max(prev.size, c.size, 1) \
                and out and not out[-1].endswith((" ", "　")) and not t.startswith((" ", "　")):
            out.append(" ")
        out.append(t)
        prev = c if prev is None or end(c) >= end(prev) else prev
    return "".join(out)


def _tags(chars, page_w, page_h) -> str:
    tags = []
    if all(_is_white(c) for c in chars):
        tags.append("白文字")
    elif any(_is_white(c) for c in chars):
        tags.append("白文字含む")
    if all(getattr(c, "cf_render_mode", 0) == 3 for c in chars):
        tags.append("不可視")
    elif any(getattr(c, "cf_render_mode", 0) == 3 for c in chars):
        tags.append("不可視含む")
    if all(c.x1 < 0 or c.x0 > page_w or c.y1 < 0 or c.y0 > page_h for c in chars):
        tags.append("ページ外")
    sizes = [c.size for c in chars if c.size]
    size = ""
    if sizes:
        lo, hi = min(sizes), max(sizes)
        size = f"{lo:.0f}pt" if round(lo) == round(hi) else f"{lo:.0f}-{hi:.0f}pt"
    return " ".join(x for x in [size] + tags if x)


def _page_lines(chars, page_w, page_h, texts):
    """描画行の文字列一覧（横書き→縦書き→回転の順。各向きの中は幾何順）。"""
    horiz = [c for c in chars if not getattr(c, "cf_vertical", False) and abs(_angle(c)) < 2]
    vert = [c for c in chars if getattr(c, "cf_vertical", False)]
    done = {id(c) for c in horiz + vert}
    rest = [c for c in chars if id(c) not in done]
    out = []
    horiz.sort(key=lambda c: (-(c.y0 + c.y1) / 2, c.x0))
    lines = _cluster(horiz, "y")
    lines.sort(key=lambda cs: -max(c.y1 for c in cs))
    for cs in lines:
        cs.sort(key=lambda c: (c.x0, -c.y1))
        parts = []
        for seg in _segments(cs, lambda c: c.x0, lambda c: c.x1):
            t = _seg_text(seg, lambda c: c.x0, lambda c: c.x1, texts)
            if t.strip():
                tag = _tags(seg, page_w, page_h)
                parts.append(f"[x={_f(min(c.x0 for c in seg))}-{_f(max(c.x1 for c in seg))}"
                             + (f" {tag}" if tag else "") + f"] {_escape(t)}")
        if parts:
            out.append(f"- y={_f(page_h - max(c.y1 for c in cs))}-{_f(page_h - min(c.y0 for c in cs))}: "
                       + " | ".join(parts))
    vert.sort(key=lambda c: (-(c.x0 + c.x1) / 2, -c.y1))
    cols = _cluster(vert, "x")
    cols.sort(key=lambda cs: -max(c.x1 for c in cs))     # 縦書きの列は右から
    for cs in cols:
        cs.sort(key=lambda c: -c.y1)
        parts = []
        for seg in _segments(cs, lambda c: -c.y1, lambda c: -c.y0):
            t = _seg_text(seg, lambda c: -c.y1, lambda c: -c.y0, texts)
            if t.strip():
                tag = _tags(seg, page_w, page_h)
                parts.append(f"[y={_f(page_h - max(c.y1 for c in seg))}-{_f(page_h - min(c.y0 for c in seg))}"
                             + (f" {tag}" if tag else "") + f"] {_escape(t)}")
        if parts:
            out.append(f"- 縦書き x={_f(min(c.x0 for c in cs))}-{_f(max(c.x1 for c in cs))}: "
                       + " | ".join(parts))
    by_angle = {}
    for c in rest:
        by_angle.setdefault(round(_angle(c) / 5) * 5, []).append(c)
    for ang in sorted(by_angle):
        cs = by_angle[ang]
        th = math.radians(ang)
        u = lambda c: ((c.x0 + c.x1) / 2) * math.cos(th) + ((c.y0 + c.y1) / 2) * math.sin(th)
        v = lambda c: -((c.x0 + c.x1) / 2) * math.sin(th) + ((c.y0 + c.y1) / 2) * math.cos(th)
        cs.sort(key=lambda c: (-v(c), u(c)))
        groups = []
        for c in cs:
            for g in groups:
                if abs(v(g[0]) - v(c)) <= max(2.0, 0.35 * max(g[0].size, c.size, 1)):
                    g.append(c)
                    break
            else:
                groups.append([c])
        def u_lo(c):
            return min(x * math.cos(th) + y * math.sin(th)
                       for x in (c.x0, c.x1) for y in (c.y0, c.y1))
        def u_hi(c):
            return max(x * math.cos(th) + y * math.sin(th)
                       for x in (c.x0, c.x1) for y in (c.y0, c.y1))
        for g in groups:
            g.sort(key=u)
            parts = []
            for seg in _segments(g, u_lo, u_hi):
                t = _seg_text(seg, u_lo, u_hi, texts)
                if t.strip():
                    tag = _tags(seg, page_w, page_h)
                    parts.append(f"[x={_f(min(c.x0 for c in seg))}-{_f(max(c.x1 for c in seg))} "
                                 f"y={_f(page_h - max(c.y1 for c in seg))}-{_f(page_h - min(c.y0 for c in seg))}"
                                 + (f" {tag}" if tag else "") + f"] {_escape(t)}")
            if parts:
                out.append(f"- 回転{ang}度 y={_f(page_h - max(c.y1 for c in g))}-{_f(page_h - min(c.y0 for c in g))}: "
                           + " | ".join(parts))
    return out


# ------------------------------------------------------------------ 画像
def _filter_names(stream) -> list:
    names = []
    for f in stream.get_filters() or []:
        f = f[0] if isinstance(f, (tuple, list)) else f
        n = str(getattr(f, "name", f)).lstrip("/")
        names.append({"AHx": "ASCIIHexDecode", "A85": "ASCII85Decode", "LZW": "LZWDecode",
                      "Fl": "FlateDecode", "RL": "RunLengthDecode", "CCF": "CCITTFaxDecode",
                      "DCT": "DCTDecode"}.get(n, n))   # インライン画像の略記
    return names


def _cs_name(v) -> str:
    name = str(getattr(v, "name", v)).lstrip("/")
    # インライン画像の略記（/CS /RGB 等。2026-12-12 独立検証で未抽出になっていた）
    return {"G": "DeviceGray", "RGB": "DeviceRGB", "CMYK": "DeviceCMYK",
            "I": "Indexed"}.get(name, name)


def _image_bytes(img: LTImage):
    """(バイト列, 拡張子) か (None, 未抽出の理由)。再現を保証できないものは出さない。"""
    w, h = img.srcsize
    if not w or not h:
        return None, "画素数が不明"
    if w * h > MAX_IMAGE_PIXELS:
        return None, f"画素数の上限超過（{w}x{h}）"
    filters = _filter_names(img.stream)
    if filters == ["DCTDecode"]:
        try:
            raw = img.stream.get_data()   # 復号済み（get_rawdata は暗号化 PDF では暗号文）
        except Exception:
            raw = None
        if raw and len(raw) > MAX_IMAGE_BYTES:
            return None, f"画像バイト数の上限超過（{len(raw)} バイト）"
        if raw and raw[:2] == b"\xff\xd8":
            return raw, ".jpg"      # JPEG のまま（色空間・マスクの合成はしない）
        return None, "DCTDecode だが JPEG として取り出せない"
    if img.imagemask:
        return None, "画像マスク（塗り色と合成しないと絵にならない）"
    if any(f in ("JBIG2Decode", "JPXDecode", "CCITTFaxDecode", "DCTDecode") for f in filters):
        return None, f"フィルタ {'/'.join(filters)} は未対応"
    cs = img.colorspace
    cs = resolve1(cs[0]) if len(cs) == 1 else cs
    decode = resolve1(img.stream.attrs.get("Decode")) if hasattr(img.stream, "attrs") else None
    from PIL import Image

    def data_of(nbytes):
        if nbytes > MAX_IMAGE_BYTES:
            return None
        try:
            d = img.stream.get_data()
        except Exception:
            return None
        return d if len(d) >= nbytes else None

    if isinstance(cs, (list, tuple)) and cs and _cs_name(cs[0]) == "Indexed":
        # 業務フロー図の画像で多い（実物では配置の大半）。パレット＋詰めた添字をほどく
        base = _cs_name(resolve1(cs[1])) if len(cs) > 1 else ""
        if base not in ("DeviceRGB", "DeviceGray") or img.bits not in (1, 2, 4, 8) or decode:
            return None, f"Indexed（基底 {base or '不明'}、{img.bits}bit、Decode={bool(decode)}）は未対応"
        lookup = resolve1(cs[3]) if len(cs) > 3 else None
        palette = lookup.get_data() if hasattr(lookup, "get_data") else lookup
        if not isinstance(palette, (bytes, bytearray)):
            return None, "Indexed のパレットを読めない"
        row = (w * img.bits + 7) // 8
        data = data_of(row * h)
        if data is None:
            return None, "展開できないか短い、または上限超過"
        per = 8 // img.bits
        mask = (1 << img.bits) - 1
        table = [bytes((b >> (8 - img.bits * (k + 1))) & mask for k in range(per)) for b in range(256)]
        idx = b"".join(b"".join(table[b] for b in data[y * row:(y + 1) * row])[:w] for y in range(h))
        im = Image.frombytes("P", (w, h), idx)
        pal = list(palette) if base == "DeviceRGB" else [v for v in palette for _ in range(3)]
        im.putpalette(pal[:768] + [0] * max(0, 768 - len(pal)))
        im = im.convert("RGB")
    else:
        comps = {"DeviceGray": ("L", 1), "DeviceRGB": ("RGB", 3), "DeviceCMYK": ("CMYK", 4)}
        name = _cs_name(cs) if not isinstance(cs, (list, tuple)) else "/".join(_cs_name(x) for x in cs[:2])
        if name not in comps:
            return None, f"色空間 {name or '不明'} は再現を保証できない"
        if img.bits != 8:
            return None, f"BitsPerComponent={img.bits} は未対応"
        if decode and [float(v) for v in decode] not in ([0.0, 1.0] * comps[name][1], [1.0, 0.0]):
            return None, "Decode 配列が標準でない"
        mode, n = comps[name]
        data = data_of(w * h * n)
        if data is None:
            return None, "展開できないか短い、または上限超過"
        im = Image.frombytes(mode, (w, h), data[:w * h * n])
        if decode and [float(v) for v in decode] == [1.0, 0.0]:
            from PIL import ImageOps
            im = ImageOps.invert(im)
        if mode == "CMYK":
            im = im.convert("RGB")  # 近似（Adobe CMYK の反転等は判定しない。limitations 参照）
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue(), ".png"

def _walk(el):
    yield el
    if isinstance(el, LTFigure):
        for x in el:
            yield from _walk(x)


# ------------------------------------------------------------------ 構造（pypdf）
def _obj(v):
    return v.get_object() if hasattr(v, "get_object") else v


def _dest_page(reader, dest, page_ids):
    dest = _obj(dest)
    if isinstance(dest, dict):
        dest = _obj(dest.get("/D"))
    if isinstance(dest, (list, tuple)) and dest:
        ref = dest[0]
        if hasattr(ref, "idnum"):
            return page_ids.get(ref.idnum)
        if isinstance(ref, int):
            return ref + 1
    if isinstance(dest, str):
        named = reader.named_destinations.get(dest)
        if named is not None:
            try:
                return reader.get_destination_page_number(named) + 1
            except Exception:
                return None
    return None


def _name_tree(node, out, depth=0):
    node = _obj(node)
    if not isinstance(node, dict) or depth > 20:
        return
    names = _obj(node.get("/Names")) or []
    for i in range(0, len(names) - 1, 2):
        out.append((str(names[i]), _obj(names[i + 1])))
    for kid in _obj(node.get("/Kids")) or []:
        _name_tree(kid, out, depth + 1)


def _structure(reader, stats: PdfStats):
    """(冒頭の行, ページごとの注釈行, 末尾の行)。読めない部分は理由を残して続行する。"""
    head, tail, per_page = [], [], {}
    page_ids = {}
    for i, p in enumerate(reader.pages):
        ref = getattr(p, "indirect_reference", None)
        if ref is not None:
            page_ids[ref.idnum] = i + 1
    root = _obj(reader.trailer.get("/Root")) or {}

    def guard(label, fn):
        try:
            fn()
        except Exception as ex:
            stats.structure_errors.append(f"{label}: {type(ex).__name__}: {ex}"[:200])

    def metadata():
        md = reader.metadata or {}
        items = [(str(k).lstrip("/"), str(v)) for k, v in md.items() if v is not None and str(v) != ""]
        stats.metadata_keys = [k for k, _ in items]
        stats.xmp = "/Metadata" in root
        stats.struct_tree = "/StructTreeRoot" in root
        if items or stats.xmp or stats.struct_tree:
            head.append(struct_heading("文書情報", 2))
            head.append(note("文書情報辞書の値（作成者等、見た目より多くの情報が出る）。"
                             + ("XMP メタデータあり（中身は出さない）。" if stats.xmp else "")
                             + ("構造ツリー（タグ）あり（読み順の骨格には使っていない）。" if stats.struct_tree else "")))
            for k, v in items:
                head.append(note(f"文書情報 {k}（次行に原文）"))
                head.append(_quote(v))
    guard("文書情報", metadata)

    def outlines():
        rows = []

        def visit(items, depth):
            for it in items:
                if isinstance(it, list):
                    visit(it, depth + 1)
                else:
                    try:
                        page = reader.get_destination_page_number(it) + 1
                    except Exception:
                        page = None
                    rows.append((depth, page, str(getattr(it, "title", it))))
        visit(reader.outline or [], 1)
        stats.outlines = len(rows)
        if rows:
            head.append(struct_heading("しおり", 2))
            for depth, page, title in rows:
                head.append(note(f"しおり 深さ{depth} 行き先={'ページ' + str(page) if page else '不明'}（次行に原文）"))
                head.append(_quote(title))
    guard("しおり", outlines)

    def annots():
        for i, page in enumerate(reader.pages):
            lines = []
            for ref in _obj(page.get("/Annots")) or []:
                a = _obj(ref)
                if not isinstance(a, dict):
                    continue
                subtype = str(a.get("/Subtype", "")).lstrip("/")
                if subtype == "Widget":
                    continue        # フォームの節で出す
                stats.annotations += 1
                if "/AP" in a:
                    stats.annotation_appearances += 1
                flags = int(a.get("/F", 0) or 0)
                states = [s for bit, s in ((1, "不可視"), (2, "非表示"), (32, "画面表示なし")) if flags & bit]
                rect = _obj(a.get("/Rect")) or []
                desc = f"注釈 {subtype or '種類不明'}"
                if len(rect) == 4:
                    desc += " 矩形=[" + ", ".join(_f(v) for v in rect) + "]（PDF座標、左下原点）"
                if states:
                    desc += " " + "・".join(states)
                if subtype == "Link":
                    stats.links += 1
                    action = _obj(a.get("/A")) or {}
                    uri = action.get("/URI") if isinstance(action, dict) else None
                    dest = _dest_page(reader, a.get("/Dest") or (action.get("/D") if isinstance(action, dict) else None), page_ids)
                    if uri:
                        lines.append(note(desc + " リンク先URI（辿っていない。次行に原文）"))
                        lines.append(_quote(uri))
                    else:
                        lines.append(note(desc + f" リンク行き先={'ページ' + str(dest) if dest else '不明'}"))
                else:
                    lines.append(note(desc))
                for key, label in (("/T", "作者"), ("/Subj", "件名"), ("/Contents", "本文")):
                    if a.get(key):
                        lines.append(note(f"注釈の{label}（次行に原文）"))
                        lines.append(_quote(a[key]))
            if lines:
                per_page[i + 1] = lines
    guard("注釈", annots)

    def forms():
        acro = _obj(root.get("/AcroForm")) or {}
        stats.xfa = "/XFA" in acro
        fields = reader.get_fields() or {}
        stats.fields = len(fields)
        stats.signatures = sum(1 for f in fields.values() if str(f.get("/FT", "")) == "/Sig")
        if fields or stats.xfa:
            tail.append(struct_heading("フォーム", 2))
            tail.append(note("AcroForm のフィールド名・型・値。見た目（AP）の文字はページ本文に無い。"
                             + ("XFA あり（中身は出さない）。" if stats.xfa else "")
                             + (f"署名フィールド{stats.signatures}件（検証はしていない）。" if stats.signatures else "")))
            for name, f in fields.items():
                tail.append(note(f"フィールド 型={str(f.get('/FT', '不明')).lstrip('/')} 名前（次行に原文）"))
                tail.append(_quote(name))
                if f.get("/TU"):
                    tail.append(note("フィールドの説明（次行に原文）"))
                    tail.append(_quote(f["/TU"]))
                if f.get("/V") is not None and str(f["/V"]) != "":
                    tail.append(note("フィールドの値（次行に原文）"))
                    tail.append(_quote(f["/V"]))
    guard("フォーム", forms)

    def attachments():
        names = _obj(root.get("/Names")) or {}
        found = []
        _name_tree(names.get("/EmbeddedFiles"), found)
        js = []
        _name_tree(names.get("/JavaScript"), js)
        stats.javascript = len(js)
        stats.actions = sum(1 for k in ("/OpenAction", "/AA") if k in root)
        stats.layers = len(_obj((_obj(root.get("/OCProperties")) or {}).get("/OCGs")) or [])
        for name, spec in found:
            size = None
            if isinstance(spec, dict):
                ef = _obj(spec.get("/EF")) or {}
                stream = _obj(ef.get("/F") or ef.get("/UF"))
                if isinstance(stream, dict):
                    params = _obj(stream.get("/Params")) or {}
                    size = params.get("/Size") or stream.get("/Length")
                name = str(spec.get("/UF") or spec.get("/F") or name)
            stats.attachments.append({"name": name, "bytes": int(size) if size else None})
        if stats.attachments or stats.javascript or stats.actions or stats.layers:
            tail.append(struct_heading("添付・スクリプト・レイヤー", 2))
            tail.append(note(f"添付{len(stats.attachments)}件（展開していない）、JavaScript {stats.javascript}件・"
                             f"自動実行アクション{stats.actions}件（実行していない）、"
                             f"任意コンテンツ（レイヤー）{stats.layers}件（表示状態は解釈していない）。"))
            for a in stats.attachments:
                tail.append(note(f"添付 バイト数={a['bytes'] if a['bytes'] is not None else '不明'} 名前（次行に原文）"))
                tail.append(_quote(a["name"]))
    guard("添付等", attachments)
    return head, per_page, tail


# ------------------------------------------------------------------ 本体
def convert_with_stats(path: Path, media_dir: Path = None, rel: str = None):
    stats = PdfStats()
    size = path.stat().st_size
    if size > MAX_BYTES:
        raise PdfLimitError(f"ファイルが上限 {MAX_BYTES // (1024 * 1024)}MiB を超えます（{size} バイト）")
    handler = _WarningCapture(stats.parse_warnings)
    loggers = [logging.getLogger(n) for n in ("pdfminer", "pypdf")]
    for lg in loggers:
        lg.addHandler(handler)
        lg.propagate = False
    try:
        return _convert(path, media_dir, stats, rel)
    finally:
        for lg in loggers:
            lg.removeHandler(handler)
            lg.propagate = True


def _convert(path: Path, media_dir, stats: PdfStats, rel: str = None):
    reader = PdfReader(str(path))
    if reader.is_encrypted:
        if reader.decrypt("") == 0:
            raise PasswordProtectedError(
                "パスワードが要る暗号化 PDF です（パスワードは受け付けません。"
                "人間が解除した写しを用意して再変換してください）")
        stats.encrypted_empty_password = True
    stats.pages = len(reader.pages)
    if stats.pages > MAX_PAGES:
        raise PdfLimitError(f"ページ数が上限 {MAX_PAGES} を超えます（{stats.pages}）")
    if not stats.pages:
        raise ValueError("ページがありません")
    try:
        labels = reader.page_labels
    except Exception:
        labels = []
    head, per_page, tail = _structure(reader, stats)

    rm = PDFResourceManager()
    device = _Device(rm, laparams=None)
    interpreter = PDFPageInterpreter(rm, device)
    device.interpreter = interpreter
    layouts, miner_pages = [], []
    # 画像ストリームの展開はページ走査の後なので、ファイルはメモリに持つ（上限256MiB）
    fh = io.BytesIO(path.read_bytes())
    for page in PDFPage.get_pages(fh, password=""):
        interpreter.process_page(page)
        layouts.append(device.get_result())
        miner_pages.append(page)
    if len(layouts) != stats.pages:
        raise ValueError(f"ページ数が抽出器で食い違います（pypdf {stats.pages} / pdfminer {len(layouts)}）")

    out = front_matter(path, "pdf", rel)
    out.append(note("PDF は描画結果で、段落・表・読み順の正本はファイル内に無い。以下はページごとに、"
                    "テキスト層の文字を幾何で束ねた座標つき描画行（上から下、行内は左から右。"
                    "座標は pt、左上原点）。表のセル・見出し・ヘッダー/フッターの区別はしていない。"
                    "多段組みは行ごとに段が混ざる。空白の補いと行の束ね方は近似で、"
                    "対応付けられない文字は �。画像内の文字・ベクタ図形（罫線・矢印）は文字ではない。"
                    "描画行の座標・タグは変換器の記述で、原文はタグの後ろ。"))
    if stats.encrypted_empty_password:
        out.append(note("暗号化 PDF だが空パスワードで開けた（権限設定の解釈はしていない）。"))
    out += head
    extracted = {}      # sha16 -> (相対パス, 転記相対パス, 転記済みか)
    for i, (layout, mpage) in enumerate(zip(layouts, miner_pages), 1):
        els = [e for top in layout for e in _walk(top)]
        chars = [e for e in els if isinstance(e, LTChar)]
        stats.chars += len(chars)
        if stats.chars > MAX_CHARS:
            raise PdfLimitError(f"文字数が上限 {MAX_CHARS} を超えます")
        for e in els:
            if isinstance(e, (LTLine, LTRect, LTCurve)):
                stats.vectors[type(e).__name__[2:].lower()] += 1
        texts = {}
        for c in chars:
            texts[id(c)] = _clean(c, stats)
            if getattr(c, "cf_undefined", False):
                stats.undefined[str(c.fontname)] += 1
            stats.white_chars += _is_white(c)
            stats.invisible_chars += getattr(c, "cf_render_mode", 0) == 3
            stats.outside_chars += bool(c.x1 < 0 or c.x0 > layout.width or c.y1 < 0 or c.y0 > layout.height)
            stats.vertical_chars += bool(getattr(c, "cf_vertical", False))
            stats.rotated_chars += bool(not getattr(c, "cf_vertical", False) and abs(_angle(c)) >= 2)
        page = reader.pages[i - 1]
        label = labels[i - 1] if i - 1 < len(labels) else None
        out.append("")
        out.append(struct_heading(f"ページ {i}", 2))
        out.append(src(path.name, f"ページ{i}"))
        facts = (f"大きさ {_f(layout.width)}x{_f(layout.height)}pt、回転 {mpage.rotate}度、"
                 f"MediaBox {[float(v) for v in page.mediabox]}、CropBox {[float(v) for v in page.cropbox]}")
        if label and str(label) != str(i):
            facts += f"、ページラベル {label}"
        out.append(note(facts))
        out.append(struct_heading("描画行", 3))
        lines = _page_lines(chars, layout.width, layout.height, texts)
        stats.lines += len(lines)
        if not any(t.strip() for t in texts.values()):
            stats.textless_pages.append(i)
            out.append(note("このページにテキスト層の文字は無い（白紙か、スキャン・全面画像・"
                            "輪郭化された文字。画像があれば下の画像一覧から転記する）。"))
        out += lines
        images = [e for e in els if isinstance(e, LTImage)]
        if images:
            out.append(struct_heading("画像", 3))
            for img in images:
                data, kind = _image_bytes(img)
                rec = {"page": i, "pixels": list(img.srcsize), "filters": _filter_names(img.stream),
                       "extracted": None, "reason": None, "transcribed": None,
                       # 以下は転記優先順位表（image_priority.py）の材料。座標は pt、左上原点
                       "rect_pt": [img.x0, layout.height - img.y1, img.x1, layout.height - img.y0],
                       "page_pt": [layout.width, layout.height],
                       "sha16": None, "transcript": None, "size_bytes": None, "ext": None}
                desc = (f"画像 配置 x={_f(img.x0)}-{_f(img.x1)} y={_f(layout.height - img.y1)}-"
                        f"{_f(layout.height - img.y0)}pt、{img.srcsize[0]}x{img.srcsize[1]}画素、"
                        f"フィルタ {'/'.join(rec['filters']) or 'なし'}")
                if data is None:
                    rec["reason"] = kind
                    out.append(note(desc + f"。未抽出（{kind}）。画像内の文字は写っていない。"))
                elif media_dir is None:
                    out.append(note(desc + "。出力先未指定のため未抽出。"))
                else:
                    sha = hashlib.sha256(data).hexdigest()[:16]
                    if sha not in extracted:
                        media_dir.mkdir(parents=True, exist_ok=True)
                        dest = media_dir / (sha + kind)
                        if not dest.exists() or dest.read_bytes() != data:
                            dest.write_bytes(data)   # ハッシュ名でも中身が違えば（壊れた既存等）書き直す
                        tr = media_dir / (sha + ".transcript.md")
                        extracted[sha] = (f"media/{media_dir.name}/{sha}{kind}",
                                          f"media/{media_dir.name}/{sha}.transcript.md",
                                          tr.is_file() and bool(tr.read_text(encoding="utf-8", errors="replace").strip()))
                    rel, tr_rel, done = extracted[sha]
                    rec["extracted"], rec["transcribed"] = rel, done
                    rec.update(sha16=sha, transcript=tr_rel, size_bytes=len(data), ext=kind)
                    out.append(note(desc + f"。抽出先 {rel}、転記 {'済み' if done else '未了'}（{tr_rel}）。"
                                    "転記は正本に取り込まない。"))
                stats.images.append(rec)
        if i in per_page:
            out.append(struct_heading("注釈・リンク", 3))
            out += per_page[i]
    if stats.images:
        uniq = {r["extracted"] for r in stats.images if r["extracted"]}
        un = sum(1 for r in stats.images if r["reason"])
        out += ["", struct_heading("画像の件数", 2),
                note(f"画像の件数: 配置{len(stats.images)}件／抽出できた一意バイト列{len(uniq)}件／"
                     f"未抽出の配置{un}件。ページごとの配置注記の出現回数を一意画像数と"
                     "読まないこと（同じバイト列が複数ページ・複数箇所に出ることがある。"
                     "出力先未指定では一意バイト列は0と数える）。")]
    if tail:
        out.append("")
        out += tail
    if stats.no_text_layer:
        out.append(note("全ページにテキスト層の文字が無い（スキャン等）。この MD は本文の文字起こしでは"
                        "なく、ページと画像の一覧である。変換は失敗として数える。"))
    return "\n".join(out) + "\n", stats


def convert(path: Path, media_dir: Path = None) -> str:
    return convert_with_stats(path, media_dir)[0]
