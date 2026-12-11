"""docx の変更履歴ガード: 未確定の変更履歴がある資料を変換も検証もしない。

ユーザー決定（2026-12-12）「検出して停止・警告」。承諾/却下の自動適用はしない。
変更履歴つきのまま変換すると、削除（w:delText）が黙って落ち、挿入が通常本文と
区別なく出て、検証も欠落0・喪失0になりうる（2026-12-12 実証）。承諾/却下は
人間が決めて履歴を解消してから再変換する。

共有の理由: 検証器（verify_fidelity.py）のテキスト抽出は変換器と独立のままだが、
「何を変更履歴とみなすか」と走査範囲は、対象ファイルの列挙（forge_tree.py）と
同じく1つに保つ。別々に書くと、変換器が止めた資料を検証器が欠落0で通す（または
その逆の）ずれが起きるため。代償として、この一覧の死角は変換器と検証器で共通になる
（docs/limitations.md）。標準ライブラリ（zipfile + xml.etree）だけで書き、
forge/ には依存しない。

検出する要素（ECMA-376 Part 1 §17.13.5 の変更履歴と、MS-DOCX の競合拡張）:
- 内容: w:ins / w:del / w:moveFrom / w:moveTo と移動範囲の開始・終了マーカー。
  w:ins / w:del / w:moveFrom / w:moveTo は置かれた場所で意味が変わるが
  （本文の挿入・削除、段落マーク w:pPr/w:rPr、表の行 w:trPr、採番 w:numPr 等）、
  どれも未確定の変更なので場所を問わず止める。
- 孤立した w:delText / w:delInstrText（w:del の外。規格上は不正だが、
  黙って落ちる文字なので履歴の証拠として止める。w:del の中は二重に数えない）。
- customXml の挿入・削除・移動範囲マーカー8種。
- 表のセル: w:cellIns / w:cellDel / w:cellMerge。
- プロパティ変更: w:rPrChange / w:pPrChange / w:tblPrChange / w:tblPrExChange /
  w:tblGridChange / w:trPrChange / w:tcPrChange / w:sectPrChange / w:numberingChange。
  書式だけに見えても、pPrChange はスタイル・採番、tcPrChange は結合、
  numberingChange は番号を変えうるため、選り分けずに止める。
  中の「変更前のプロパティ」の写しは別個の履歴ではないので中は数えない。
- 競合（w14:conflictIns / conflictDel と customXml 競合範囲マーカー4種。MS-DOCX）。

検出しないもの: w:rsid* 属性（編集セッションの印で履歴ではない）、コメント、
非表示文字（w:vanish）、校正・範囲権限のマーカー。mc:Fallback の中も数えない
（mc:Choice と同内容の互換用コピーで、変換器も検証器も読まないため）。

走査するパーツ: word/*.xml と word/glossary/*.xml（本文・ヘッダー/フッター・
脚注・文末脚注・コメント・styles・numbering・settings 等、定型でない名前の
直下パーツも含む）。走査しないのは、グラフ/図表/テーマ（DrawingML で
WordprocessingML の変更履歴の意味を持たない）、customXml/ のデータ、
docProps、word/drawings/*.vml 等の非ストーリーパーツ、埋め込みファイル
（OLE の中身。ただし word/*.xml 直下の altChunk は走査対象に入る）、外部参照の先。
関係（rels）は辿らないので、定型外の場所に置かれたストーリーパーツは
変換対象でも検出対象でもない（docs/limitations.md）。
走査対象の XML が読めない場合は「履歴が無いと確認できない」として止める
（黙って通さない）。

settings.xml の w:trackRevisions が ON なだけで履歴の実体が無い資料は止めない。
「今後の編集を記録する」という設定であって、未確定の変更の存在ではないため
（承諾済みで設定だけ残った資料を誤って止めない）。ただし設定が ON であることは
警告とレポートに残す。

報告に入れるのは要素名・件数・パーツ名だけ。本文・作者名・日時は出さない。
件数は要素の数で、Word の「変更の件数」ではない（範囲マーカーは開始と終了で2つ、
1つの変更が複数の要素に分かれることもある）。
"""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

# 名前空間 -> 報告用の接頭辞。w は移行版と Strict の両方。w14 以降は Word 拡張
# （競合要素は w14 だが、同じ要素名を別の Word 拡張名前空間に置く生成器も拾う）。
NAMESPACES = {
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
    "http://purl.oclc.org/ooxml/wordprocessingml/main": "w",
    "http://schemas.microsoft.com/office/word/2010/wordml": "w14",
    "http://schemas.microsoft.com/office/word/2012/wordml": "w15",
    "http://schemas.microsoft.com/office/word/2018/wordml": "w16",
}
MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"

CONTENT = ("ins", "del", "moveFrom", "moveTo",
           "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd")
DELETED_TEXT = ("delText", "delInstrText")          # w:del の外にあるときだけ数える
CUSTOM_XML = tuple(f"customXml{k}Range{e}" for k in ("Ins", "Del", "MoveFrom", "MoveTo")
                   for e in ("Start", "End"))
TABLE_CELL = ("cellIns", "cellDel", "cellMerge")
PROPERTY = ("rPrChange", "pPrChange", "tblPrChange", "tblPrExChange", "tblGridChange",
            "trPrChange", "tcPrChange", "sectPrChange", "numberingChange")
CONFLICT = ("conflictIns", "conflictDel",
            "customXmlConflictInsRangeStart", "customXmlConflictInsRangeEnd",
            "customXmlConflictDelRangeStart", "customXmlConflictDelRangeEnd")
REVISION_ELEMENTS = frozenset(CONTENT + DELETED_TEXT + CUSTOM_XML + TABLE_CELL + PROPERTY + CONFLICT)
_DELETED_PARENTS = frozenset(("del", "conflictDel", "moveFrom"))

PART_RE = re.compile(r"word/(?:glossary/)?[^/]+\.xml$")
SETTINGS = "word/settings.xml"
_FALSE = ("0", "false", "off", "no")


@dataclass
class RevisionScan:
    counts: Counter = field(default_factory=Counter)   # "w:ins" -> 要素数
    by_part: dict = field(default_factory=dict)         # パーツ名 -> {"w:ins": 要素数}
    track_revisions: bool = False                       # settings.xml の設定が ON

    @property
    def total(self) -> int:
        return sum(self.counts.values())

    def as_dict(self) -> dict:
        return {"total_elements": self.total,
                "counts": dict(sorted(self.counts.items())),
                "by_part": {p: dict(sorted(c.items())) for p, c in sorted(self.by_part.items())},
                "track_revisions_setting": self.track_revisions}

    def message(self) -> str:
        kinds = ", ".join(f"{k}={v}" for k, v in sorted(self.counts.items()))
        parts = ", ".join(f"{p}={sum(c.values())}" for p, c in sorted(self.by_part.items()))
        return (f"未確定の変更履歴があります（履歴要素{self.total}件: {kinds} / パーツ: {parts}。"
                "要素の数で Word の変更件数ではない）。承諾/却下を人間が決めて履歴を解消してから"
                "再変換してください（変換器は自動で承諾/却下しない）。")


class TrackedChangesError(ValueError):
    """未確定の変更履歴がある。scan に要素名・件数・パーツ名だけを持つ（本文・作者は持たない）。"""

    def __init__(self, scan: RevisionScan):
        super().__init__(scan.message())
        self.scan = scan


def _split(tag: str):
    """(報告用接頭辞 or None, ローカル名)。WordprocessingML 系でない名前空間は None。"""
    if not isinstance(tag, str) or not tag.startswith("{"):
        return None, tag if isinstance(tag, str) else ""
    ns, _, local = tag[1:].partition("}")
    return NAMESPACES.get(ns), local


def _walk(el, part: str, scan: RevisionScan, ancestors: tuple = ()) -> None:
    if el.tag == MC_FALLBACK:
        return
    prefix, local = _split(el.tag)
    if prefix and local in REVISION_ELEMENTS:
        if local not in DELETED_TEXT or not _DELETED_PARENTS.intersection(ancestors):
            name = f"{prefix}:{local}"
            scan.counts[name] += 1
            scan.by_part.setdefault(part, Counter())[name] += 1
        if local in PROPERTY:
            return      # 中身は「変更前のプロパティ」の写し。別個の履歴として数えない
    for ch in el:
        _walk(ch, part, scan, ancestors + ((local,) if prefix else ()))


def _track_revisions_on(root) -> bool:
    for el in root.iter():
        prefix, local = _split(el.tag)
        if prefix == "w" and local == "trackRevisions":
            val = next((v for k, v in el.attrib.items() if _split(k)[1] == "val"), None)
            return (val or "").strip().lower() not in _FALSE   # 属性なしの OnOff は ON
    return False


def scan_docx(path: Path) -> RevisionScan:
    """docx の変更履歴要素と trackRevisions 設定を数える（本文・作者名は読まない）。

    走査対象パーツの XML が壊れていれば ValueError（履歴が無いと確認できないため止める）。
    zip 自体が読めない場合の例外はそのまま上げる（壊れた資料として呼び出し側が報告する）。
    """
    scan = RevisionScan()
    with zipfile.ZipFile(path) as z:
        for part in sorted({n for n in z.namelist() if PART_RE.match(n)}):
            try:
                root = ET.fromstring(z.read(part))
            except ET.ParseError as ex:
                raise ValueError(f"{part} のXMLを読めないため変更履歴の有無を確認できません"
                                 f"（{type(ex).__name__}: {ex}）") from ex
            if part == SETTINGS:
                scan.track_revisions = _track_revisions_on(root)
            _walk(root, part, scan)
    return scan


def ensure_no_tracked_changes(path: Path) -> RevisionScan:
    """変更履歴があれば TrackedChangesError。無ければ走査結果（設定 ON の有無を含む）。"""
    scan = scan_docx(path)
    if scan.total:
        raise TrackedChangesError(scan)
    return scan


TRACK_REVISIONS_WARNING = ("変更履歴の実体は無いが、settings.xml の変更履歴の記録"
                           "（w:trackRevisions）が ON のままです。変換・検証はそのまま行います"
                           "（設定だけでは未確定の変更ではないため）")
