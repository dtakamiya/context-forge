"""xlsx の XML 直読み（openpyxl が落とす/丸める事実の補完）。

openpyxl は結合内セルの書式を捨て、テーマ色の tint を float に丸め、空文字列セルと
値の無いセルの区別も出力側で扱いにくい。よって書式（solid 塗り）・テーマ色・
データ検証・条件付き書式・定義名は zip 内 XML から直接読む。セルの値・結合・
コメントは従来どおり openpyxl（xlsx_md.py）。

テーマ色の RRGGBB は近似: theme XML の基準色に HLS 輝度の tint/shade 計算
（tint<0: L*(1+tint)、tint>0: L*(1-tint)+tint）を連続値で適用する。Excel の
内部丸め（HLS の量子化）とは各チャネル1程度ずれることがあるため、出力には
元の theme 番号と tint の文字列を必ず併記する。
"""
from __future__ import annotations

import colorsys
import math
import posixpath
import re
import zipfile
from pathlib import Path
from typing import Dict, List, Optional

from lxml import etree
from openpyxl.styles.colors import COLOR_INDEX

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
# セル色の theme 番号 -> theme XML の clrScheme 要素名（先頭4色は XML の並びと対で入れ替わる）
THEME_ORDER = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
               "accent4", "accent5", "accent6", "hlink", "folHlink"]
_OOXML_ESC = re.compile(r"_x([0-9A-Fa-f]{4})_")


def q(tag: str) -> str:
    return f"{{{S}}}{tag}"


def decode_ooxml(text: Optional[str]) -> str:
    """`_x000a_` 形式の OOXML 文字エスケープを戻す（属性値の改行等）。

    re.sub の単一走査なので `_x005F_x000a_`（リテラルの `_x000a_`）は二重に解けない。
    """
    return _OOXML_ESC.sub(lambda m: chr(int(m.group(1), 16)), text or "")


def apply_tint(rrggbb: str, tint: float) -> str:
    """基準色に tint（負=shade）を HLS 輝度で適用した近似 RRGGBB（モジュール冒頭参照）。"""
    r, g, b = (int(rrggbb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, lum, sat = colorsys.rgb_to_hls(r, g, b)
    tint = max(-1.0, min(1.0, tint))
    lum = lum * (1 + tint) if tint < 0 else lum * (1 - tint) + tint
    return "".join(f"{math.floor(c * 255 + 0.5):02X}" for c in colorsys.hls_to_rgb(h, lum, sat))


class BookXml:
    def __init__(self, path: Path):
        self.zip = zipfile.ZipFile(path)
        z = self.zip
        wb = etree.fromstring(z.read("xl/workbook.xml"))
        rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        tgt = {r.get("Id"): r.get("Target") for r in rels}
        self.titles: List[str] = []
        self.sheets: Dict[str, etree._Element] = {}
        self.sheet_parts: Dict[str, str] = {}
        for sh in wb.iter(q("sheet")):
            t = tgt.get(sh.get(f"{{{R}}}id"), "")
            part = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join("xl", t))
            self.titles.append(sh.get("name"))
            if part in z.namelist():
                self.sheets[sh.get("name")] = etree.fromstring(z.read(part))
                self.sheet_parts[sh.get("name")] = part
        self.defined_names = [{
            "name": d.get("name"), "text": d.text or "",
            "local": int(d.get("localSheetId")) if d.get("localSheetId") is not None else None,
            "hidden": d.get("hidden") in ("1", "true"),
        } for d in wb.iter(q("definedName"))]
        self.sst = self._shared_strings()
        self.theme = self._theme_palette()
        self.sst_runs = []   # indexed 色の解決に styles が要るため、末尾で埋める
        styles = etree.fromstring(z.read("xl/styles.xml")) if "xl/styles.xml" in z.namelist() else None
        self.fills = list(styles.find(q("fills"))) if styles is not None and styles.find(q("fills")) is not None else []
        xfs = styles.find(q("cellXfs")) if styles is not None else None
        self.cell_xfs = list(xfs) if xfs is not None else []
        fonts = styles.find(q("fonts")) if styles is not None else None
        self.fonts = list(fonts) if fonts is not None else []
        dxfs = styles.find(q("dxfs")) if styles is not None else None
        self.dxfs = list(dxfs) if dxfs is not None else []
        self.indexed = self._indexed_colors(styles)
        if "xl/sharedStrings.xml" in z.namelist():
            self.sst_runs = [[self._run_color(r) for r in si.findall(q("r"))]
                             for si in etree.fromstring(z.read("xl/sharedStrings.xml")).iter(q("si"))]

    def _shared_strings(self) -> List[str]:
        if "xl/sharedStrings.xml" not in self.zip.namelist():
            return []
        out = []
        for si in etree.fromstring(self.zip.read("xl/sharedStrings.xml")).iter(q("si")):
            # ふりがな(rPh)は表示文字ではないので si/t と si/r/t だけ
            parts = list(si.findall(q("t"))) + [t for r in si.findall(q("r")) for t in r.findall(q("t"))]
            out.append("".join(t.text or "" for t in parts))
        return out

    def _theme_palette(self) -> Dict[str, str]:
        names = sorted(n for n in self.zip.namelist() if re.match(r"xl/theme/theme\d+\.xml$", n))
        if not names:
            return {}
        cs = etree.fromstring(self.zip.read(names[0])).find(f".//{{{A}}}clrScheme")
        out = {}
        for el in cs if cs is not None else []:
            for ch in el:
                val = ch.get("lastClr") if ch.tag == f"{{{A}}}sysClr" else ch.get("val")
                if ch.tag in (f"{{{A}}}sysClr", f"{{{A}}}srgbClr") and val and len(val) == 6:
                    out[el.tag.split("}")[1]] = val.upper()
        return out

    @staticmethod
    def _indexed_colors(styles) -> List[str]:
        out = [c[2:] if len(c) == 8 else c for c in COLOR_INDEX]
        el = styles.find(f"{q('colors')}/{q('indexedColors')}") if styles is not None else None
        for i, c in enumerate(el if el is not None else []):
            rgb = c.get("rgb") or ""
            if i < len(out) and len(rgb) == 8:
                out[i] = rgb[2:].upper()
        return out

    # -------------------------------------------------------------- 色
    def color_token(self, el) -> str:
        """<fgColor>/<color> 等 -> 『RRGGBB』または『RRGGBB(theme8 tint=元の値)』。

        解決できない色も黙って落とさず、元の指定と『解決不能』を残す。
        """
        if el is None:
            return "色指定なし"
        if el.get("rgb"):
            rgb = el.get("rgb").upper()
            if len(rgb) == 8:
                # アルファは Excel のセル色では効かない。00/FF 以外のときだけ元の ARGB を残す
                return rgb[2:] if rgb[:2] in ("00", "FF") else f"{rgb[2:]}(ARGB={rgb})"
            return rgb
        if el.get("theme") is not None:
            n, tint = el.get("theme"), el.get("tint")
            orig = f"theme{n}" + (f" tint={tint}" if tint is not None else "")
            base = self.theme.get(THEME_ORDER[int(n)]) if n.isdigit() and int(n) < len(THEME_ORDER) else None
            if base is None:
                return f"{orig}（RRGGBB解決不能）"
            try:
                return f"{apply_tint(base, float(tint or 0))}({orig})"
            except ValueError:
                return f"{orig}（RRGGBB解決不能）"
        if el.get("indexed") is not None:
            n = el.get("indexed")
            if n.isdigit() and int(n) < len(self.indexed):
                return f"{self.indexed[int(n)]}(indexed{n})"
            return f"indexed{n}（システム色。RRGGBB解決不能）"
        if el.get("auto") in ("1", "true"):
            return "auto"
        return "色指定なし"

    def solid_fill_token(self, cell_el) -> Optional[str]:
        """明示セル要素が solid 塗りなら色トークン、それ以外は None。

        対象は XML に c 要素のあるセルだけ。行・列の既定書式だけで塗られて
        見えるセル（c 要素なし）は数えない（範囲がシート全体に広がりうるため。
        喪失レポートに既定書式の数を別に数える）。applyFill は見ない
        （openpyxl 等は付けずに書き、Excel は fillId どおり描画する）。
        """
        pf = self._pattern_fill(cell_el)
        if pf is None or pf.get("patternType") != "solid":
            return None
        return self.color_token(pf.find(q("fgColor")))

    def _pattern_fill(self, cell_el):
        s = cell_el.get("s")
        if s is None or not s.isdigit() or int(s) >= len(self.cell_xfs):
            return None
        fid = self.cell_xfs[int(s)].get("fillId", "0")
        return self.fills[int(fid)].find(q("patternFill")) if fid.isdigit() and int(fid) < len(self.fills) else None

    def fill_pattern(self, cell_el) -> Optional[str]:
        pf = self._pattern_fill(cell_el)
        return pf.get("patternType") if pf is not None else None

    def default_solid_styles(self, root) -> int:
        """行・列の既定書式のうち solid 塗りの数（c 要素の無いセルへの塗りは未出力）。"""
        n = 0
        for el, attr in [(c, "style") for c in root.iter(q("col"))] + \
                        [(r, "s") for r in root.iter(q("row")) if r.get("customFormat") in ("1", "true")]:
            probe = etree.Element(q("c"))
            if el.get(attr) is not None:
                probe.set("s", el.get(attr))
                n += self.solid_fill_token(probe) is not None
        return n

    # -------------------------------------------------------------- 文字色
    def _font_color(self, xf) -> Optional[str]:
        fid = xf.get("fontId", "0") if xf is not None else "0"
        if not fid.isdigit() or int(fid) >= len(self.fonts):
            return None
        color = self.fonts[int(fid)].find(q("color"))
        return self.color_token(color) if color is not None else None

    def default_font_color(self) -> Optional[str]:
        """cellXfs[0] の文字色。セルごとのタグはこれと違うときだけ付ける（冒頭に1回明記）。"""
        return self._font_color(self.cell_xfs[0]) if self.cell_xfs else None

    def font_color_token(self, cell_el) -> Optional[str]:
        """明示セルの文字色が既定（cellXfs[0]）と違うときだけ色トークン。

        凡例で意味を持つ赤字・白文字を落とさないためのもので、色の意味は解釈しない。
        太字・下線・取り消し線等の他の文字書式は対象外（docs/limitations.md）。
        """
        s = cell_el.get("s")
        xf = self.cell_xfs[int(s)] if s is not None and s.isdigit() and int(s) < len(self.cell_xfs) else None
        token = self._font_color(xf) if xf is not None else None
        return token if token and token != self.default_font_color() else None

    def rich_color_runs(self, cell_el) -> list:
        """部分書式（sharedStrings / inlineStr の r）のうち文字色のある [(文字, 色)]。

        セル全体の文字色とは別。色指定の無い run は出さない（セル側の書式に従う）。
        """
        runs = []
        if cell_el.get("t") == "s":
            v = cell_el.find(q("v"))
            idx = int(v.text) if v is not None and (v.text or "").isdigit() else -1
            runs = self.sst_runs[idx] if 0 <= idx < len(self.sst_runs) else []
            return [(t, c) for t, c in runs if c and t]
        if cell_el.get("t") == "inlineStr":
            is_el = cell_el.find(q("is"))
            for r in is_el.findall(q("r")) if is_el is not None else []:
                runs.append(self._run_color(r))
        return [(t, c) for t, c in runs if c and t]

    def _run_color(self, r):
        color = r.find(f"{q('rPr')}/{q('color')}")
        return ("".join(t.text or "" for t in r.findall(q("t"))),
                self.color_token(color) if color is not None else None)

    # -------------------------------------------------------------- セル
    @staticmethod
    def cells(root) -> Dict[str, etree._Element]:
        return {c.get("r"): c for c in root.iter(q("c")) if c.get("r")}

    def is_empty(self, c) -> bool:
        """値が無いか空文字列か。数式のあるセルは（保存結果が空でも）空ではない。

        空文字列セルは実物に多い（wbs.xlsx で778件）。v 要素の有無だけで
        数えると空セル塗りを大きく数え落とす。
        """
        if c.find(q("f")) is not None:
            return False
        t, v = c.get("t"), c.find(q("v"))
        if t == "inlineStr":
            return "".join(x.text or "" for x in c.iter(q("t"))) == ""
        if v is None or not (v.text or ""):
            return True
        if t == "s":
            i = int(v.text) if (v.text or "").isdigit() else -1
            return not (0 <= i < len(self.sst)) or self.sst[i] == ""
        if t in ("str", "e"):
            return (v.text or "") == ""
        return False  # 数値・真偽値（0 や FALSE も値）

    # -------------------------------------------------------------- 条件付き書式の dxf
    def dxf_text(self, dxf_id: Optional[str]) -> str:
        """dxf の塗り・文字色・太字/斜体を事実として。罫線等の詳細は要素名だけ残す。"""
        if dxf_id is None or not dxf_id.isdigit() or int(dxf_id) >= len(self.dxfs):
            return ""
        dxf = self.dxfs[int(dxf_id)]
        parts = []
        pf = dxf.find(f"{q('fill')}/{q('patternFill')}")
        if pf is not None:
            # dxf の塗りは patternType 無しで bgColor が実色のことが多い（Excel の書き方）
            fg, bg = pf.find(q("fgColor")), pf.find(q("bgColor"))
            if pf.get("patternType") == "solid" and fg is not None:
                parts.append(f"塗り={self.color_token(fg)}")
            elif bg is not None:
                parts.append(f"塗り={self.color_token(bg)}（dxf bgColor"
                             + (f", patternType={pf.get('patternType')}" if pf.get("patternType") else "") + "）")
            elif fg is not None:
                parts.append(f"塗りfgColor={self.color_token(fg)}（patternType={pf.get('patternType')}）")
        font = dxf.find(q("font"))
        if font is not None:
            if font.find(q("color")) is not None:
                parts.append(f"文字色={self.color_token(font.find(q('color')))}")
            parts += [label for tag, label in (("b", "太字"), ("i", "斜体"), ("strike", "取り消し線"))
                      if (e := font.find(q(tag))) is not None and e.get("val") not in ("0", "false")]
        rest = [e.tag.split("}")[1] for e in dxf if e.tag not in (q("fill"), q("font"))]
        if rest:
            parts.append("dxf内の他要素=" + ",".join(rest) + "（詳細は未展開）")
        return "; ".join(parts)
