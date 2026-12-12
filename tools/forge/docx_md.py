"""docx -> 忠実MD。本文を文書順に、見出し階層・段落・表・ヘッダ/フッタ・脚注・コメントを保持する。

自動採番（docx_numbering.py で再現）:
- 採番ラベルは段落本文の先頭に描画どおり置く（見出しは `## 3.2 本文`）。ラベルとの区切りは
  suff=tab/space なら半角空白1つ、nothing なら無し。記号箇条書き(bullet)は `- ` とし記号は出所に残す。
- 出所コメントに申告: `num="3.2" numId=5 ilvl=1 @L1`（@L=出所コメント以降のブロック内の行番号、
  表セルは `@L3C2P1` = 行・列・セル内の <br> 区切りの何番目か）。bullet は `bullet="\\uf0b7" …`、未対応書式は `num?=書式 …`。
- カウンタ列: 本文（表セル内を含む）で1本、本文中テキストボックス群で1本、
  コメント本文で1本、付随パーツ（ヘッダ・フッタ・脚注・文末脚注）はパーツごとに1本。
  Word/LibreOffice が別ストーリーをどう数えるかは PDF 照合で確かめる対象（近似）。
コメント: commentReference のある段落（無ければ commentRangeStart の段落）の直後に置く。
  表内の段落なら表の直後（行・列を明記）。特定できないものだけ末尾に「アンカー不明」。
状態の印（2026-12-12 ブラインド検証で、隠し文字が無印で本文化した反省）: 本文の文字自体は
  原文のまま残し、直前の変換器行で状態を名指しする。隠し文字（w:vanish / w:webHidden）・
  白文字（w:color=FFFFFF。直接書式のみ。スタイル継承・テーマ色・背景との組合せは未判定）・
  フィールド（命令と保存された結果。結果は写しで再計算していない）・入れ子表（文字は外側の
  セルに平文化されるため、存在・場所・行列数を表の直後に注記）。箇条書きは ilvl で字下げする（採番はラベル自体が階層を示すため字下げしない）。
画像（2026-12-12 追加。範囲の線引きは office_media.py 冒頭）: 配置の直後に変換器行で
  位置（段落・表のセル・テキストボックス・ヘッダー等）・配置サイズ・代替テキスト・抽出先・
  転記の有無を出し、末尾にメディア単位の画像一覧を置く。文字の無い画像だけの段落も落とさない。
  画像内の文字は正本に抽出せず、転記も取り込まない（pptx と同じ）。
変更履歴: 未確定の変更履歴があれば変換せず TrackedChangesError（tools/docx_revisions.py。
  検証器と共有するガード。承諾/却下の自動適用はしない）。w:trackRevisions が ON なだけで
  履歴の実体が無い資料は変換し、Stats.track_revisions に残す（警告は CLI 側）。
"""
from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional

from lxml import etree

import docx_revisions   # tools/ 直下。検証器と共有する変更履歴ガード（forge_tree と同じ置き方）
from . import docx_numbering as numbering
from . import embedded, office_media
from .markup import cell_text, front_matter, md_table, note, one_line, src, struct_heading

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS = {"w": W, "mc": MC}
FALLBACK = f"{{{MC}}}Fallback"
ANCHOR_TEXT_MAX = 60


def _q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _in_fallback(el) -> bool:
    return any(a.tag == FALLBACK for a in el.iterancestors())


def _in_txbx(el, stop=None) -> bool:
    for a in el.iterancestors():
        if a is stop:
            return False
        if a.tag == _q("txbxContent"):
            return True
    return False


def _own_text(p) -> str:
    """段落自身のテキスト。テキストボックス内・mc:Fallback 内の文字は含めない。"""
    skip = (_q("txbxContent"), FALLBACK)
    out = []
    for el in p.iter(_q("t"), _q("tab"), _q("br")):
        nested = False
        for a in el.iterancestors():
            if a is p:
                break
            if a.tag in skip:
                nested = True
                break
        if nested:
            continue
        out.append((el.text or "") if el.tag == _q("t") else ("\t" if el.tag == _q("tab") else "\n"))
    return "".join(out)


def _paras(el):
    """el 配下の段落。mc:Fallback 内（Choice と同内容の互換用コピー）は除く。"""
    return [p for p in el.iter(_q("p")) if not _in_fallback(p)]


def _textboxes(p):
    return [tb for tb in p.iter(_q("txbxContent"))
            if not _in_fallback(tb)
            and not any(a.tag == _q("txbxContent") for a in tb.iterancestors())]


def _heading_level(p, styles: dict) -> int:
    ppr = p.find(_q("pPr"))
    sid = None
    if ppr is not None and ppr.find(_q("pStyle")) is not None:
        sid = ppr.find(_q("pStyle")).get(_q("val"))
    name = styles.get(sid, sid or "")
    m = re.match(r"(?:heading|見出し)\s*(\d+)$", name, re.I)
    if m:
        return int(m.group(1))
    return 1 if name.lower() == "title" else 0


def _style_names(z: zipfile.ZipFile) -> dict:
    if "word/styles.xml" not in z.namelist():
        return {}
    root = etree.fromstring(z.read("word/styles.xml"))
    return {s.get(_q("styleId")): s.find(_q("name")).get(_q("val"))
            for s in root.iter(_q("style")) if s.find(_q("name")) is not None}


# ------------------------------------------------------------------ 段落の描画と申告
@dataclass
class Stats:
    numbered: int = 0
    bullets: int = 0
    unsupported: List[str] = field(default_factory=list)   # 「書式 @ 位置」
    comments_total: int = 0
    comments_anchored: int = 0
    comments_unanchored: List[str] = field(default_factory=list)
    track_revisions: bool = False   # settings.xml の記録設定が ON（履歴の実体は無い。あれば変換自体を止める）
    hidden_runs: int = 0
    white_runs: int = 0
    fields: int = 0
    nested_tables: int = 0
    registry: object = None         # office_media.Registry（画像配置と転記対応）
    embedded_books: list = field(default_factory=list)   # 埋め込みブックの画像レジストリ
    page_size_in: tuple = None      # 節の用紙サイズが一意なときだけ（優先順位表の面積比用）


@dataclass
class Block:
    """出所コメント1つに続く行の塊。申告(@L..)の行番号はこのブロック内の 1 始まり。"""
    lines: List[str] = field(default_factory=list)
    decls: List[str] = field(default_factory=list)

    def render(self, fname: str, locator: str) -> List[str]:
        loc = locator + (" | " + " ; ".join(self.decls) if self.decls else "")
        return [src(fname, loc)] + self.lines


def _run_text(r) -> str:
    return "".join((e.text or "") if e.tag == _q("t") else ("\t" if e.tag == _q("tab") else "\n")
                   for e in r.iter(_q("t"), _q("tab"), _q("br")))


def _own_runs(p):
    return [r for r in p.iter(_q("r")) if not _in_fallback(r) and not _in_txbx(r, p)]


def _para_fields(p) -> list:
    """段落内のフィールド [(命令, 保存された結果, 段落内で閉じたか)]。

    fldSimple と fldChar begin/separate/end。段落をまたぐフィールドは段落ごとに
    部分として出る（閉じていないことを明記する。命令が別段落なら命令は空になりうる）。
    """
    out, stack = [], []
    for el in p.iter():
        if _in_fallback(el) or _in_txbx(el, p):
            continue
        if el.tag == _q("fldSimple"):
            out.append((el.get(_q("instr")) or "",
                        "".join(t.text or "" for t in el.iter(_q("t"))), True))
        elif el.tag == _q("fldChar"):
            kind = el.get(_q("fldCharType"))
            if kind == "begin":
                stack.append({"instr": "", "sep": False, "result": []})
            elif kind == "separate":
                if not stack:
                    stack.append({"instr": "", "sep": True, "result": []})
                stack[-1]["sep"] = True
            elif kind == "end":
                f = stack.pop() if stack else {"instr": "", "sep": True, "result": []}
                out.append((f["instr"], "".join(f["result"]), True))
        elif el.tag == _q("instrText") and stack:
            stack[-1]["instr"] += el.text or ""
        elif el.tag == _q("t") and stack and stack[-1]["sep"]:
            if not any(a.tag == _q("fldSimple") for a in el.iterancestors()):
                stack[-1]["result"].append(el.text or "")
    out += [(f["instr"], "".join(f["result"]), False) for f in stack]
    return out


def _state_notes(p, stats: Stats, where: str) -> list:
    """隠し文字・白文字・フィールドの変換器行。文字自体は本文に原文のまま残す。"""
    out = []
    for r in _own_runs(p):
        text = _run_text(r)
        if not text.strip():
            continue
        rpr = r.find(_q("rPr"))
        if rpr is None:
            continue
        def on(tag):
            e = rpr.find(_q(tag))
            return e is not None and e.get(_q("val")) not in ("0", "false", "off")
        if on("vanish") or on("webHidden"):
            stats.hidden_runs += 1
            out.append(note(f"隠し文字: {where}中の「{text}」は隠し文字"
                            "（w:vanish/w:webHidden。通常表示では見えない。"
                            "本文に原文のまま残すが、生きている要件として読まないこと）"))
        color = rpr.find(_q("color"))
        if color is not None and (color.get(_q("val")) or "").upper() == "FFFFFF":
            stats.white_runs += 1
            out.append(note(f"白文字: {where}中の「{text}」は白文字"
                            "（w:color=FFFFFF の直接書式。背景が白なら見えない）"))
    for instr, result, closed in _para_fields(p):
        stats.fields += 1
        out.append(note(f"フィールド: {where} 命令=「{instr.strip()}」 結果=「{result}」"
                        "（結果はファイルに保存された写しで、再計算・更新はしていない。"
                        "手打ちの文字ではない" + ("）" if closed else "。この段落内で閉じていない部分）")))
    return out


def _labelled(text: str, res: Optional[numbering.Result]) -> str:
    if res is not None and res.kind == "number":
        return res.label + (res.suffix if text else "") + text
    return text


def _unsupported_note(res: numbering.Result, where: str, stats: Stats) -> str:
    stats.unsupported.append(f"{res.fmt} @ {where}")
    return note(f"採番ラベル未再現: 書式 {res.fmt} は未対応（numId={res.num_id} ilvl={res.ilvl}）。"
                "描画では番号が付くが、このMDには無い")


def _count(res: Optional[numbering.Result], stats: Stats):
    if res is None:
        return
    if res.kind == "number":
        stats.numbered += 1
    elif res.kind == "bullet":
        stats.bullets += 1


def _add_para(block: Block, p, res, stats: Stats, where: str, styles: dict,
              prefix: str = "", headings: bool = True) -> bool:
    """段落を block に追記。出力したら True。空段落でも採番ラベルがあれば出す（描画される文字のため）。"""
    text = _own_text(p).strip()
    if not text and (res is None or res.kind not in ("number", "unsupported")):
        notes = _state_notes(p, stats, "この位置の文字の無い段落")   # 結果の無いフィールド等
        block.lines += notes
        return bool(notes)
    _count(res, stats)
    if res is not None and res.kind == "unsupported":
        block.lines.append(_unsupported_note(res, where, stats))
    block.lines += _state_notes(p, stats, "次の段落")
    lvl = _heading_level(p, styles) if headings else 0
    body = _labelled(text, res)
    indent = "  " * res.ilvl if res is not None and res.kind == "bullet" and not lvl else ""
    if lvl:
        line = f"{'#' * min(lvl, 6)} {body}"
    elif res is not None and res.kind == "bullet":
        line = f"{prefix}{indent}- {body}"
    else:
        line = f"{prefix}{indent}{body}"
    first = sum(l.count("\n") + 1 for l in block.lines) + 1   # 本文に改行があっても印字行で数える
    block.lines.append(line)
    decl = res.declaration(f"L{first}") if res is not None else None
    if decl:
        block.decls.append(decl)
    return True


# ------------------------------------------------------------------ 表
def _table(tbl, num_body, num_tb, stats: Stats, where: str) -> Block:
    block = Block()
    rows, merges, decls, notes = [], [], [], []
    for ri, tr in enumerate(tbl.findall(_q("tr")), 1):
        row = []
        for ci, tc in enumerate(tr.findall(_q("tc")), 1):
            tcpr = tc.find(_q("tcPr"))
            span, vm = 1, None
            if tcpr is not None:
                gs = tcpr.find(_q("gridSpan"))
                span = int(gs.get(_q("val"))) if gs is not None else 1
                v = tcpr.find(_q("vMerge"))
                vm = None if v is None else (v.get(_q("val")) or "continue")
            md_col = len(row) + 1
            line_no = 1 if ri == 1 else ri + 1   # 2行目はGFMの区切り行
            for nt in tc.iter(_q("tbl")):
                if _in_fallback(nt):
                    continue
                stats.nested_tables += 1
                nrows = nt.findall(_q("tr"))
                notes.append(note(f"入れ子表: {where} 行{ri}列{ci} のセル内に入れ子表がある"
                                  f"（{len(nrows)}行×最大{max((len(r.findall(_q('tc'))) for r in nrows), default=0)}列）。"
                                  "文字は外側セルの中に <br> 区切りで平文化されており、"
                                  "入れ子表の行・列の対応はこのMDでは失われている"))
            texts = []
            for p in _paras(tc):
                notes += _state_notes(p, stats, f"{where} 行{ri}列{ci} のセル")
                res = (num_tb if _in_txbx(p, tc) else num_body).next(p)
                text = _own_text(p)
                if text == "" and (res is None or res.kind not in ("number", "unsupported")):
                    continue
                _count(res, stats)
                seg = sum(t.count("\n") + 1 for t in texts) + 1   # セル内で <br> 区切りの何番目から始まるか
                texts.append(_labelled(text, res))
                decl = res.declaration(f"L{line_no}C{md_col}P{seg}") if res is not None else None
                if decl:
                    decls.append(decl)
                if res is not None:
                    if res.kind == "unsupported":
                        notes.append(_unsupported_note(res, f"{where} 行{ri}列{ci}", stats))
            row.append(cell_text("\n".join(texts)))
            if span > 1:
                merges.append(f"行{ri}列{ci}: 横{span}セル結合")
                row += [""] * (span - 1)
            if vm == "restart":
                merges.append(f"行{ri}列{ci}: 縦結合の開始")
            elif vm == "continue":
                merges.append(f"行{ri}列{ci}: 縦結合の続き（空）")
        rows.append(row)
    block.lines += md_table(rows)
    if merges:
        block.lines.append(note("結合セル: " + "; ".join(merges)))
    block.lines += notes
    block.decls = decls
    return block


def _nested_notes(el, stats: Stats, where: str) -> List[str]:
    """段落だけを出す場所（付随パーツ・コメント・テキストボックス）の入れ子表の注記。

    本文の表は _table が注記するが、ここは表の区別自体が未対応で段落の並びになる。
    注記も喪失計数も無いと、検証器（ヘッダ等も数える）が変換直後でも欠けに数え、
    喪失は count=0 で黙った（2026-12-12 独立検証）。
    """
    out = []
    for tbl in el.iter(_q("tbl")):
        if _in_fallback(tbl):
            continue
        nested = False
        for a in tbl.iterancestors():
            if a.tag == _q("tc"):
                nested = True
                break
            if a is el:
                break
        if not nested:
            continue
        stats.nested_tables += 1
        rows = tbl.findall(_q("tr"))
        out.append(note(f"入れ子表: {where} に入れ子表がある"
                        f"（{len(rows)}行×最大{max((len(r.findall(_q('tc'))) for r in rows), default=0)}列）。"
                        "この場所は段落の並びとして出しており、表と入れ子表の行・列の対応は"
                        "このMDでは失われている"))
    return out


def _cell_of(p, tbl) -> str:
    """表 tbl 内の段落 p の位置（行・列。入れ子表は外側の表のセル）。"""
    tc = tr = None
    for a in p.iterancestors():
        if a.tag == _q("tc"):
            tc = a
        elif a.tag == _q("tr"):
            tr = a
        if a is tbl:
            break
    if tc is None or tr is None:
        return ""
    return f"行{list(tbl.findall(_q('tr'))).index(tr) + 1}列{list(tr.findall(_q('tc'))).index(tc) + 1}"


# ------------------------------------------------------------------ コメント
@dataclass
class Comment:
    cid: str
    author: str
    date: str
    paras: list
    anchor_text: str = ""
    el: object = None   # w:comment 要素（入れ子表の注記用）


def _comments(z: zipfile.ZipFile) -> Dict[str, Comment]:
    if "word/comments.xml" not in z.namelist():
        return {}
    root = etree.fromstring(z.read("word/comments.xml"))
    out = {}
    for c in root.findall(_q("comment")):
        cid = c.get(_q("id"))
        out[cid] = Comment(cid, c.get(_q("author")) or "作者不明", c.get(_q("date")) or "日時なし", _paras(c), el=c)
    return out


def _anchor_index(body, comments: Dict[str, Comment]) -> dict:
    """段落要素 -> その段落の直後に置くコメントid列。対象範囲の文字列も comments に記入する。"""
    ref_p, start_p, buf, open_ids = {}, {}, {}, []
    for el in body.iter():
        if _in_fallback(el):
            continue
        tag = el.tag
        if tag == _q("commentRangeStart"):
            cid = el.get(_q("id"))
            open_ids.append(cid)
            buf[cid] = []
            p = next((a for a in el.iterancestors() if a.tag == _q("p")), None)
            if p is not None:
                start_p.setdefault(cid, p)
        elif tag == _q("commentRangeEnd"):
            cid = el.get(_q("id"))
            if cid in open_ids:
                open_ids.remove(cid)
        elif tag == _q("commentReference"):
            p = next((a for a in el.iterancestors() if a.tag == _q("p")), None)
            if p is not None:
                ref_p.setdefault(el.get(_q("id")), p)
        elif tag == _q("p") and open_ids:
            for cid in open_ids:
                if buf[cid]:
                    buf[cid].append("\n")
        elif tag in (_q("t"), _q("tab")) and open_ids:
            s = (el.text or "") if tag == _q("t") else "\t"
            for cid in open_ids:
                buf[cid].append(s)
    index: dict = {}   # キーは段落要素そのもの（lxml のプロキシを生かしておくため id() は使わない）
    for cid, c in comments.items():
        c.anchor_text = "".join(buf.get(cid, []))
        p = ref_p.get(cid)
        if p is None:
            p = start_p.get(cid)
        if p is not None:
            index.setdefault(p, []).append(cid)
    return index


def _comment_block(c: Comment, fname: str, where: str, num: numbering.Numberer,
                   stats: Stats, styles: dict) -> List[str]:
    t = c.anchor_text.strip()
    rng = (t[:ANCHOR_TEXT_MAX] + f"…（全{len(t)}字）") if len(t) > ANCHOR_TEXT_MAX else t
    block = Block()
    span = f"対象範囲=「{one_line(rng)}」" if rng else "対象範囲なし"
    block.lines.append(note(f"コメント id={c.cid} 作者={c.author} 日時={c.date} 対象={where} {span}"
                            "（以下、コメント本文を原文のまま引用）"))
    for p in c.paras:
        _add_para(block, p, num.next(p), stats, f"コメントid={c.cid}", styles, prefix="> ", headings=False)
    if c.el is not None:
        block.lines += _nested_notes(c.el, stats, f"コメントid={c.cid}")
    return block.render(fname, f"word/comments.xml コメントid={c.cid}") + [""]


# ------------------------------------------------------------------ 本文
def _blocks(parent):
    """本文直下の段落・表。コンテンツコントロール(w:sdt: 目次・表紙等)と
    ブロック単位の w:customXml / w:smartTag の中身も文書順に展開する
    （2026-12-12 独立検証: 包まれた段落の本文・画像が落ち、検証で欠落になった）。"""
    for el in parent:
        if el.tag == _q("sdt"):
            content = el.find(_q("sdtContent"))
            if content is not None:
                yield from _blocks(content)
        elif el.tag in (_q("customXml"), _q("smartTag")):
            yield from _blocks(el)
        else:
            yield el


class _Doc:
    def __init__(self, z: zipfile.ZipFile, fname: str, media_dir=None, rel_prefix: str = ""):
        self.z, self.fname = z, fname
        self.registry = office_media.Registry(z, media_dir, rel_prefix)
        self._rels_cache = {}
        self.styles = _style_names(z)
        self.defs = numbering.load(z)
        self.num_body = numbering.Numberer(self.defs)
        self.num_tb = numbering.Numberer(self.defs)
        self.num_cm = numbering.Numberer(self.defs)
        self.stats = Stats()
        self.comments = _comments(z)
        self.stats.comments_total = len(self.comments)
        self.placed: set = set()
        self.n_p = self.n_t = 0
        self.last = "本文先頭"   # 直前に出したブロックの位置（空段落アンカーの説明用）
        self.emitted: set = set()  # 出力した本文段落（要素そのもの）
        self.embedded_done: set = set()  # 出力したグラフ/SmartArt パーツ
        self.stats.registry = self.registry

    def _image_lines(self, el, part: str, locate, flags=(), kind=None) -> List[str]:
        """要素配下の画像配置を登録して変換器行にする。locate(Placement) が位置文字列を返す。"""
        self.registry.scanned_parts.add(part)
        host = self._rels_cache.setdefault(part, office_media.rels(self.z, part))
        registered = []
        for p, refs in office_media.find_placements(el, part, host):
            p.location = locate(p)
            p.flags += list(flags)
            anc = {etree.QName(a).localname for a in p.element.iterancestors()}
            p.flags += [f for f, t in (("textbox", "txbxContent"), ("table", "tc"))
                        if t in anc and f not in p.flags]
            if kind and p.kind != "ole_preview":
                p.kind = kind
            registered.append((p, self.registry.add(p, refs)))
        return office_media.placement_notes(registered)

    def background(self, root) -> List[str]:
        bg = root.find(_q("background"))
        if bg is None:
            return []
        lines = self._image_lines(bg, "word/document.xml",
                                  lambda p: "文書背景（w:background）",
                                  flags=("background",), kind="background")
        return lines + [""] if lines else []

    def other_images(self) -> List[str]:
        """グラフ・SmartArt・描画パーツ内の画像と、範囲外パーツの画像参照の計数。"""
        lines = []
        for part in sorted(self.z.namelist()):
            if part in self.registry.scanned_parts or not part.startswith("word/"):
                continue
            if not part.endswith((".xml", ".vml")) or "/_rels/" in part:
                continue
            try:
                root = etree.fromstring(self.z.read(part))
            except etree.XMLSyntaxError:
                lines.append(note(f"{part} をXMLとして読めないため、画像参照は未走査"))
                continue
            if re.match(r"word/(charts/[^/]+|diagrams/[^/]+|drawings/[^/]+)\.(xml|vml)$", part):
                lines += self._image_lines(root, part, lambda p, part=part: f"{part} 内",
                                           flags=("chart_or_diagram",))
            else:
                n = office_media.count_references(root)
                if n:
                    self.registry.out_of_scope.append((part, n))
        if not lines:
            return []
        return [struct_heading("グラフ・SmartArt・描画パーツ内の画像"),
                note("本文の配置から位置を特定できないパーツ内の画像参照（位置はパーツ名まで。"
                     "グラフの図形塗り・ユーザー図形、SmartArt の描画コピー等）")] + lines + [""]

    def _embedded(self, el, part: str = "word/document.xml") -> List[str]:
        """段落・表の中のグラフ/SmartArt/OLE をその直後に出す（embedded.py）。"""
        host = embedded.rels(self.z, part)
        out = []
        for item in embedded.graphic_items(el, host):
            if item[1] in self.embedded_done:
                out.append(note(f"グラフ/SmartArt {item[1]} は出力済み（同じパーツへの再参照）"))
                continue
            self.embedded_done.add(item[1])
            out.append(src(self.fname, item[1] or "参照先不明のグラフ/SmartArt"))
            out += embedded.render_item(self.z, item, host)
            out.append("")
        for ole in el.iter("{urn:schemas-microsoft-com:office:office}OLEObject"):
            if _in_fallback(ole):
                continue
            rid = ole.get(f"{{{embedded.R}}}id")
            out.append(src(self.fname, f"{part} OLE"))
            out += embedded.ole_lines(self.z, ole.get("ProgID", ""),
                                      host.get(rid, ("", f"unresolved:{rid}"))[1],
                                      "; ".join(f"{k}={ole.get(k)}" for k in ("Type", "DrawAspect", "ShapeID") if ole.get(k)))
            out.append("")
        return out

    def body(self, body) -> List[str]:
        index = _anchor_index(body, self.comments)
        out = []
        for el in _blocks(body):
            if el.tag == _q("p"):
                out += self._paragraph(el)
            elif el.tag == _q("tbl"):
                self.n_t += 1
                where = f"表{self.n_t}"
                out += _table(el, self.num_body, self.num_tb, self.stats, where).render(self.fname, where)
                out.append("")
                self.last = where
            else:
                continue
            out += self._body_images(el)
            out += self._embedded(el)
            for p in _paras(el):
                for cid in index.get(p, []):
                    if cid not in self.placed:
                        out += self._place(cid, self._where(p, el))
        return out

    def _body_images(self, el) -> List[str]:
        def locate(p):
            if el.tag == _q("tbl"):
                para = next((a for a in p.element.iterancestors() if a.tag == _q("p")), None)
                cell = _cell_of(para, el) if para is not None else ""
                where = f"表{self.n_t}" + (f" {cell}" if cell else "")
            elif el in self.emitted:
                where = self.last
            else:
                where = f"文字の無い段落（{self.last}の直後）"
            if any(a.tag == _q("txbxContent") for a in p.element.iterancestors()):
                where += "内のテキストボックス"
            return where
        lines = self._image_lines(el, "word/document.xml", locate)
        return lines + [""] if lines else []

    def _paragraph(self, el) -> List[str]:
        out = []
        block = Block()
        res = self.num_body.next(el)
        if _add_para(block, el, res, self.stats, f"段落{self.n_p + 1}", self.styles):
            self.n_p += 1
            self.emitted.add(el)
            self.last = f"段落{self.n_p}"
            out += block.render(self.fname, self.last) + [""]
        for k, tb in enumerate(_textboxes(el), 1):
            tblock = Block([note("テキストボックス内の文字（本文の流れとは別の図形）")])
            for q in _paras(tb):
                _add_para(tblock, q, self.num_tb.next(q), self.stats,
                          f"段落{self.n_p}内のテキストボックス{k}", self.styles, prefix="> ", headings=False)
            tblock.lines += _nested_notes(tb, self.stats, f"段落{self.n_p}内のテキストボックス{k}")
            out += tblock.render(self.fname, f"段落{self.n_p}内のテキストボックス{k}") + [""]
        return out

    def _where(self, p, top) -> str:
        if top.tag == _q("tbl"):
            return f"表{self.n_t} {_cell_of(p, top)}の段落"
        if p is not top:
            return f"段落{self.n_p}内のテキストボックス"
        if p in self.emitted:
            return self.last
        return f"空段落（{self.last}の直後）"

    def _comment_images(self, cid: str) -> List[str]:
        c = self.comments[cid]
        if c.el is None:
            return []
        lines = self._image_lines(c.el, "word/comments.xml",
                                  lambda p: f"コメントid={cid} 内", flags=("comment",))
        return lines + [""] if lines else []

    def _place(self, cid: str, where: str) -> List[str]:
        self.placed.add(cid)
        self.stats.comments_anchored += 1
        return (_comment_block(self.comments[cid], self.fname, where, self.num_cm, self.stats, self.styles)
                + self._comment_images(cid))

    def unanchored(self) -> List[str]:
        rest = [cid for cid in self.comments if cid not in self.placed]
        if not rest:
            return []
        out = [struct_heading("アンカー不明のコメント")]
        refs = _refs_in_parts(self.z)
        for cid in rest:
            part = refs.get(cid)
            why = f"本文には参照が無く {part} 内に参照あり（付随パーツ内の位置づけは未対応）" if part \
                else "本文・付随パーツのどこにも参照が無い"
            self.stats.comments_unanchored.append(cid)
            out += _comment_block(self.comments[cid], self.fname, f"アンカー不明（{why}）",
                                  self.num_cm, self.stats, self.styles)
            out += self._comment_images(cid)
        return out

    def extras(self) -> List[str]:
        out = []
        parts = [n for n in sorted(self.z.namelist())
                 if re.match(r"word/(header|footer|footnotes|endnotes)\d*\.xml$", n)]
        for name in parts:
            root = etree.fromstring(self.z.read(name))
            num = numbering.Numberer(self.defs)
            blocks, i, labels = [], 0, {}
            for p in _paras(root):
                block = Block()
                if _add_para(block, p, num.next(p), self.stats, f"{name} 段落{i + 1}", self.styles,
                             headings=False):
                    i += 1
                    labels[p] = f"{name} 段落{i}"
                    blocks += block.render(self.fname, f"{name} 段落{i}") + [""]
                else:
                    labels[p] = f"{name} 文字の無い段落（段落{i}の直後）" if i else f"{name} 文字の無い段落（先頭）"
                blocks += self._embedded(p, name)
            kind = ("header_footer" if re.search(r"/(header|footer)\d*\.xml$", name)
                    else "footnote")
            def locate(p, labels=labels, name=name):
                para = next((a for a in p.element.iterancestors() if a.tag == _q("p")), None)
                where = labels.get(para, name)
                if any(a.tag == _q("txbxContent") for a in p.element.iterancestors()):
                    where += "内のテキストボックス"
                return where
            img = self._image_lines(root, name, locate, flags=(kind,))
            if img:
                blocks += img + [""]
            nested = _nested_notes(root, self.stats, name)
            if nested:
                blocks += [src(self.fname, f"{name} 入れ子表")] + nested + [""]
            if blocks:
                out.append(struct_heading(f"付随パーツ: {name}"))
                out += blocks
        return out


def _refs_in_parts(z: zipfile.ZipFile) -> Dict[str, str]:
    out = {}
    for n in sorted(z.namelist()):
        if re.match(r"word/(header|footer|footnotes|endnotes)\d*\.xml$", n):
            for r in etree.fromstring(z.read(n)).iter(_q("commentReference"), _q("commentRangeStart")):
                out.setdefault(r.get(_q("id")), n)
    return out


def convert_with_stats(path: Path, rel: str = None, media_dir: Path = None, rel_prefix: str = None):
    """(MD文字列, Stats)。Stats は喪失レポート（forge/loss.py）が使う。

    media_dir を渡すと画像をそこへ抽出する（MD からの相対パスは rel_prefix、省略時は
    media_dir の親子2段）。未確定の変更履歴があれば TrackedChangesError（MDは作らない）。
    """
    if rel_prefix is None:
        rel_prefix = f"{media_dir.parent.name}/{media_dir.name}/" if media_dir is not None else ""
    embedded.begin_top(media_dir, rel_prefix)
    revisions = docx_revisions.ensure_no_tracked_changes(path)
    z = zipfile.ZipFile(path)
    doc = _Doc(z, path.name, media_dir, rel_prefix)
    doc.stats.track_revisions = revisions.track_revisions
    root = etree.fromstring(z.read("word/document.xml"))
    sizes = {(int(e.get(_q("w"))) / 1440.0, int(e.get(_q("h"))) / 1440.0)
             for e in root.iter(_q("pgSz")) if e.get(_q("w")) and e.get(_q("h"))}
    doc.stats.page_size_in = sizes.pop() if len(sizes) == 1 else None
    body = root.find(_q("body"))
    out = front_matter(path, "docx", rel)
    out.append(note("読み順: 本文は word/document.xml の文書順（段落・表）。テキストボックスは"
                    "それを含む段落の直後、グラフ/SmartArt/OLE は参照する段落・表の直後、"
                    "ヘッダ/フッタ・脚注等は末尾。浮動図形・段組みの見た目上の順序ではない。"))
    out.append("")
    out += doc.background(root)
    out += doc.body(body)
    out += doc.extras()
    out += doc.unanchored()
    out += embedded.orphan_lines(z, "word/", doc.embedded_done, path.name)
    out += doc.other_images()
    doc.stats.embedded_books = embedded.image_books()
    out += office_media.media_section(
        doc.registry, path.name, "word/media/",
        office_media.fallback_media(z, sorted(doc.registry.scanned_parts)))
    return "\n".join(out).rstrip() + "\n", doc.stats


def convert(path: Path, rel: str = None, media_dir: Path = None) -> str:
    return convert_with_stats(path, rel, media_dir)[0]
