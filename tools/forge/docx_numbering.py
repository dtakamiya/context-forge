"""docx 自動採番の再現: numbering.xml と styles.xml を解き、文書順のカウンタで段落ごとのラベルを作る。

方針（DESIGN.md「docx: 自動採番とコメントのアンカー」）:
- 段落の採番は「直接 numPr」>「スタイル（pStyle → basedOn 連鎖）の numPr」の順に決める。
  直接 numPr に ilvl が無ければスタイル側 → 抽象定義で pStyle が一致するレベル → 0 の順。
  numId=0 は採番なし。numStyleLink / styleLink（採番スタイル経由の参照）も解く。
- カウンタは抽象定義(abstractNum)単位で持つ。同じ抽象定義を参照する num は番号を引き継ぐ。
  num の startOverride は、その numId が初めて使われた時に該当レベルのカウンタを開始値へ戻す。
  lvlOverride 内の w:lvl はそのレベル定義を置き換える。
- あるレベルを使うと、それより深いレベルは lvlRestart に従ってリセット
  （既定: 上位レベルが使われたらリセット。lvlRestart=0 はリセットしない）。
- 一度も使われていない上位レベルを %N で参照したときは、そのレベルの開始値を表示する（近似）。
- ラベル = lvlText の %N を各レベルの書式で置換したもの。isLgl なら全レベルを 10 進で出す。
  参照先レベルの書式が none なら空文字。
- Numberer は 1 インスタンス = 1 つのカウンタ列。本文・本文テキストボックス・各付随パーツで
  別インスタンスを使う（呼び出し側の責務）。
"""
from __future__ import annotations

import json
import re
import zipfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _val(el, tag: str) -> Optional[str]:
    if el is None:
        return None
    c = el.find(_q(tag))
    return None if c is None else c.get(_q("val"))


# ------------------------------------------------------------------ 書式
_AIUEO_FULL = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン"
_AIUEO_HALF = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ"
_IROHA_FULL = "イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス"
_IROHA_HALF = "ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳｲﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼｴﾋﾓｾｽ"
_KANJI = "〇一二三四五六七八九"
_ROMAN = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
          (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]


def _roman(n: int) -> Optional[str]:
    if not 0 < n < 4000:
        return None
    out = []
    for v, s in _ROMAN:
        while n >= v:
            out.append(s)
            n -= v
    return "".join(out)


def _letter(n: int) -> Optional[str]:
    # Word の英字採番: A..Z, AA, BB, ..., ZZ, AAA ...（同じ文字の繰り返し）
    if n < 1:
        return None
    return chr(ord("A") + (n - 1) % 26) * ((n - 1) // 26 + 1)


def _seq(chars: str):
    return lambda n: chars[n - 1] if 1 <= n <= len(chars) else None


def _kanji_counting(n: int) -> Optional[str]:
    if not 1 <= n <= 99:
        return None
    tens, ones = divmod(n, 10)
    head = "" if tens == 0 else ("十" if tens == 1 else _KANJI[tens] + "十")
    return head + ("" if ones == 0 else _KANJI[ones])


def _enclosed_circle(n: int) -> Optional[str]:
    return chr(0x2460 + n - 1) if 1 <= n <= 20 else None


def _full_width(n: int) -> Optional[str]:
    return "".join(chr(ord(c) + 0xFEE0) for c in str(n)) if n >= 0 else None


# 書式名 -> 整数をラベル文字列にする関数（範囲外は None = 再現できない）
FORMATTERS = {
    "decimal": lambda n: str(n),
    "decimalHalfWidth": lambda n: str(n),
    "decimalZero": lambda n: f"{n:02d}" if n >= 0 else None,
    "decimalFullWidth": _full_width,
    "decimalFullWidth2": _full_width,
    "decimalEnclosedCircle": _enclosed_circle,
    "decimalEnclosedCircleChinese": _enclosed_circle,
    "upperRoman": _roman,
    "lowerRoman": lambda n: (_roman(n) or "").lower() or None,
    "upperLetter": _letter,
    "lowerLetter": lambda n: (_letter(n) or "").lower() or None,
    "aiueo": _seq(_AIUEO_HALF),
    "aiueoFullWidth": _seq(_AIUEO_FULL),
    "iroha": _seq(_IROHA_HALF),
    "irohaFullWidth": _seq(_IROHA_FULL),
    "japaneseCounting": _kanji_counting,
    "none": lambda n: "",
}
SUPPORTED_FORMATS = sorted(FORMATTERS) + ["bullet"]


# ------------------------------------------------------------------ 定義
@dataclass(frozen=True)
class Level:
    fmt: str
    text: str
    start: int
    restart: Optional[int]   # lvlRestart の値（None=既定）
    is_lgl: bool
    suff: str                # tab / space / nothing
    pstyle: Optional[str]


@dataclass(frozen=True)
class Result:
    """1段落の採番結果。kind: number / bullet / unsupported / empty"""
    kind: str
    label: str
    num_id: str
    ilvl: int
    fmt: str
    suffix: str              # 本文との区切り（tab と space は 1 空白、nothing は空）

    def declaration(self, pos: str) -> Optional[str]:
        """出所コメントに書く申告。verify_fidelity.py がこの形式を読む。"""
        base = f"numId={self.num_id} ilvl={self.ilvl} @{pos}"
        if self.kind == "number":
            return f"num={_quote(self.label)} {base}"
        if self.kind == "bullet":
            return f"bullet={json.dumps(self.label)} {base}"
        if self.kind == "unsupported":
            return f"num?={self.fmt} {base}"
        return None   # empty（書式 none 等で描画される番号が無い）は申告しない


def _quote(s: str) -> str:
    # JSON 文字列として引用（| や空白を含んでも区切りが壊れない）。HTML コメントを閉じないよう > も逃がす
    return json.dumps(s, ensure_ascii=False).replace(">", "\\u003e").replace("--", "-\\u002d")


def _level(lvl) -> Level:
    def iv(tag, default):
        v = _val(lvl, tag)
        try:
            return int(v) if v is not None else default
        except ValueError:
            return default
    lgl = lvl.find(_q("isLgl"))
    return Level(
        fmt=_val(lvl, "numFmt") or "decimal",
        text=_val(lvl, "lvlText") or "",
        start=iv("start", 0),
        restart=iv("lvlRestart", None),
        is_lgl=lgl is not None and lgl.get(_q("val"), "1") not in ("0", "false"),
        suff=_val(lvl, "suff") or "tab",
        pstyle=_val(lvl, "pStyle"),
    )


class Definitions:
    """numbering.xml と styles.xml から読んだ採番定義（不変）。"""

    def __init__(self, numbering_xml: Optional[bytes], styles_xml: Optional[bytes]):
        self.abstract: Dict[str, Dict[int, Level]] = {}
        self.abstract_link: Dict[str, str] = {}      # abstractNumId -> numStyleLink の styleId
        self.nums: Dict[str, Tuple[str, Dict[int, Level], Dict[int, int]]] = {}
        self.style_num: Dict[str, Tuple[Optional[str], Optional[int]]] = {}
        self.style_based: Dict[str, str] = {}
        self.default_pstyle: Optional[str] = None
        if numbering_xml:
            self._read_numbering(etree.fromstring(numbering_xml))
        if styles_xml:
            self._read_styles(etree.fromstring(styles_xml))

    def _read_numbering(self, root):
        for a in root.findall(_q("abstractNum")):
            aid = a.get(_q("abstractNumId"))
            self.abstract[aid] = {int(l.get(_q("ilvl"), "0")): _level(l) for l in a.findall(_q("lvl"))}
            link = _val(a, "numStyleLink")
            if link:
                self.abstract_link[aid] = link
        for n in root.findall(_q("num")):
            nid = n.get(_q("numId"))
            aid = _val(n, "abstractNumId")
            lvls, starts = {}, {}
            for ov in n.findall(_q("lvlOverride")):
                il = int(ov.get(_q("ilvl"), "0"))
                so = _val(ov, "startOverride")
                if so is not None and so.lstrip("-").isdigit():
                    starts[il] = int(so)
                lv = ov.find(_q("lvl"))
                if lv is not None:
                    lvls[il] = _level(lv)
            self.nums[nid] = (aid, lvls, starts)

    def _read_styles(self, root):
        for s in root.findall(_q("style")):
            sid = s.get(_q("styleId"))
            np_ = s.find(f"{_q('pPr')}/{_q('numPr')}")
            if np_ is not None:
                il = _val(np_, "ilvl")
                self.style_num[sid] = (_val(np_, "numId"), int(il) if il and il.isdigit() else None)
            based = _val(s, "basedOn")
            if based:
                self.style_based[sid] = based
            if s.get(_q("type")) == "paragraph" and s.get(_q("default")) in ("1", "true"):
                self.default_pstyle = sid

    def abstract_of(self, num_id: str, depth: int = 0) -> Optional[str]:
        """num の実体の abstractNumId（numStyleLink を採番スタイル経由で辿る）。"""
        if num_id not in self.nums or depth > 5:
            return None
        aid = self.nums[num_id][0]
        link = self.abstract_link.get(aid)
        if link and link in self.style_num and self.style_num[link][0]:
            return self.abstract_of(self.style_num[link][0], depth + 1) or aid
        return aid

    def level(self, num_id: str, ilvl: int) -> Optional[Level]:
        _, overrides, _ = self.nums.get(num_id, (None, {}, {}))
        if ilvl in overrides:
            return overrides[ilvl]
        aid = self.abstract_of(num_id)
        return self.abstract.get(aid, {}).get(ilvl) if aid else None

    def resolve(self, p) -> Optional[Tuple[str, int]]:
        """段落の (numId, ilvl)。採番なしは None。"""
        ppr = p.find(_q("pPr"))
        direct = ppr.find(_q("numPr")) if ppr is not None else None
        d_num, d_il = _val(direct, "numId"), _val(direct, "ilvl")
        sid = _val(ppr, "pStyle") or self.default_pstyle
        s_num, s_il, s_id = self._style_chain(sid)
        num_id = d_num if d_num is not None else s_num
        if num_id is None or num_id == "0" or num_id not in self.nums:
            return None
        if d_il is not None and d_il.isdigit():
            return num_id, int(d_il)
        if s_il is not None:
            return num_id, s_il
        aid = self.abstract_of(num_id)
        for il, lv in sorted(self.abstract.get(aid, {}).items()):
            if lv.pstyle and lv.pstyle in (sid, s_id):
                return num_id, il
        return num_id, 0

    def _style_chain(self, sid):
        seen = set()
        while sid and sid not in seen:
            seen.add(sid)
            if sid in self.style_num:
                n, il = self.style_num[sid]
                return n, il, sid
            sid = self.style_based.get(sid)
        return None, None, None


def load(z: zipfile.ZipFile) -> Definitions:
    names = set(z.namelist())
    get = lambda n: z.read(n) if n in names else None
    return Definitions(get("word/numbering.xml"), get("word/styles.xml"))


class Numberer:
    """1 つのカウンタ列（本文・テキストボックス群・付随パーツごとに別インスタンス）。"""

    def __init__(self, defs: Definitions):
        self.defs = defs
        self.counters: Dict[str, Dict[int, int]] = {}
        self.used_nums: set = set()

    def next(self, p) -> Optional[Result]:
        """段落 p の採番を進めて結果を返す。採番なしは None。空段落でも呼ぶこと（カウンタは進む）。"""
        r = self.defs.resolve(p)
        if r is None:
            return None
        num_id, ilvl = r
        lv = self.defs.level(num_id, ilvl)
        if lv is None:
            return None
        aid = self.defs.abstract_of(num_id) or f"num{num_id}"
        cnt = self.counters.setdefault(aid, {})
        _, overrides, starts = self.defs.nums[num_id]
        if num_id not in self.used_nums:
            self.used_nums.add(num_id)
            for il in overrides:          # lvlOverride で定義し直したレベルは、その開始値から数え直す
                cnt.pop(il, None)
            for il, start in starts.items():
                cnt[il] = start - 1
        self._restart_deeper(num_id, cnt, ilvl)
        start = starts.get(ilvl, lv.start)   # リセット後の再開も num の startOverride を使う
        cnt[ilvl] = cnt.get(ilvl, start - 1) + 1
        suffix = {"tab": " ", "space": " "}.get(lv.suff, "")
        if lv.fmt == "bullet":
            return Result("bullet", lv.text, num_id, ilvl, lv.fmt, suffix)
        label = self._render(num_id, lv, cnt)
        if label is None:
            return Result("unsupported", "", num_id, ilvl, self._bad_fmt(num_id, lv), suffix)
        return Result("number" if label else "empty", label, num_id, ilvl, lv.fmt, suffix)

    def _restart_deeper(self, num_id, cnt, ilvl):
        for j in [k for k in cnt if k > ilvl]:
            lvj = self.defs.level(num_id, j)
            limit = j if lvj is None or lvj.restart is None else lvj.restart
            if limit != 0 and ilvl < limit:
                del cnt[j]

    def _refs(self, lv: Level) -> List[int]:
        return [int(m) - 1 for m in re.findall(r"%([1-9])", lv.text)]

    def _render(self, num_id, lv: Level, cnt) -> Optional[str]:
        def sub(m):
            j = int(m.group(1)) - 1
            lj = self.defs.level(num_id, j)
            if lj is None:
                return ""
            n = cnt.get(j, lj.start)
            fmt = "decimal" if lv.is_lgl and lj.fmt not in ("none", "bullet") else lj.fmt
            f = FORMATTERS.get(fmt)
            out = f(n) if f else None
            if out is None:
                raise _Unsupported()
            return out
        try:
            return re.sub(r"%([1-9])", sub, lv.text)
        except _Unsupported:
            return None

    def _bad_fmt(self, num_id, lv: Level) -> str:
        for j in self._refs(lv):
            lj = self.defs.level(num_id, j)
            if lj is not None and lj.fmt not in FORMATTERS:
                return lj.fmt
        return f"{lv.fmt}(範囲外)"


class _Unsupported(Exception):
    pass
