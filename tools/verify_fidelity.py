#!/usr/bin/env python3
"""忠実度検証: 元資料から独立に抽出した全テキスト断片が、生成MDに含まれるかを突き合わせる。

独立性: forge/ のコードは一切 import しない（対象ファイルの列挙は tools/forge_tree.py、
docx の変更履歴ガードの定義は tools/docx_revisions.py を変換器と共有する。範囲と
「何を変更履歴とみなすか」をずらすと、変換器が止めた資料を検証器が欠落0で通しうるため。
テキスト抽出は独立のままだが、ガード一覧の死角は両者で共通になる）。
未確定の変更履歴がある docx は、MDがあっても無くても検証せず失敗に数える
（古い出力MDが欠落0に見える抜け道を塞ぐ。承諾/却下は人間が決める）。
w:trackRevisions が ON なだけで履歴の実体が無い資料は検証し、警告を結果に残す。
Office 形式は zip 内の XML を標準ライブラリ
(zipfile + xml.etree) だけで直接走査して断片を作り（変換器は lxml / 別ロジック）、
pdf は pypdf で抽出する（変換器の文字は pdfminer.six。主指標はページ単位の
文字多重集合で、詳細は下の pdf 節と DESIGN.md。補助テキストは両方 pypdf で死角が共通）。
ただし「何を断片と数えるか」の定義は私(作者)が両方に持つため完全な独立ではない。

出力（資料ごと）:
  断片数 / 一致 / 欠落 / カバレッジ% / 順序逆転(docx・xlsx本文のみ) /
  変換器が足した行数(『> 【変換器】』行と『〔…〕』見出し) /
  原文にもMD構文にも由来しない残余文字数（= 無印の余分な追加の疑い）
xlsx はセル値・コメント・数式に加え、データ検証（x14拡張含む）の式/入力・エラーメッセージと条件付き書式の
式/対象文字列、描画図形の文字も断片にする。Office 3形式ともグラフ（c:/cx: の段落・参照式・キャッシュ値）と
SmartArt データの文字を断片にする。埋め込み xlsx（OLE・グラフのブック）は展開ブロックを再帰的に xlsx として照合する（任意 OLE・軸目盛り等の描画文字列は対象外）。隠し/白文字・フィールド・入れ子表・xlsx 文字色（セル全体と部分 run）・a:fld の状態注記と、冒頭 sha256（全長）の元ファイルとの一致も見る。
容器単位の検査（container_checks / container_missing / container_unchecked。計画は docs/container-checks-2026-12-12.md）: 断片と状態注記が本文/コメント/付随パーツ・シート・スライド/ノート・マスタ・pdf 補助テキストの節のどこにあるか、スライド/シート/ページ見出しの連続性、埋め込みブックの参照回数と容器（上限超過等の未展開注記含む）を見る。段落・セル・図形の単位、塗り・印刷タイトル等の書式の事実は見ていない（docs/limitations.md）。
docx の自動採番ラベルは XML に無い文字のため、出所コメントの申告（num="…" @L…）どおりの位置にあるものだけ
残余から除く（採番の正しさは保証しない）。--pdf で LibreOffice の描画文字と照合する（無ければ理由つきでスキップ）。
画像は、配置・参照の件数（pdf は pypdf のコンテンツストリーム走査）、抽出ファイルの
実体（ハッシュ）、転記の有無の申告、代替テキストを独立に見る（image_checks / image_missing）。
検証できないこと:
  読み順の正しさ(pptx・pdf)、pdf の座標・行の束ね方、意味の保存、画像内の文字と転記の正しさ、
  配置サイズ・優先順位表のスコア、図形間の関係(矢印の向き等)の正しさ。
  断片が短い場合の別箇所での偶然一致（消費方式で緩和するが皆無にはならない）。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
RELNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
CX = "{http://schemas.microsoft.com/office/drawing/2014/chartex}"
X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}"
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))
import docx_revisions  # noqa: E402  (変更履歴ガードの定義のみ変換器と共有。抽出は独立)
import forge_tree  # noqa: E402  (対象の列挙のみ変換器と共有。抽出は独立)


# ------------------------------------------------------------ 抽出（独立経路）
def _docx_paras(el, out):
    """段落テキストを文書順に集める。テキストボックス内段落は別段落、mc:Fallback は無視。"""
    if el.tag == MC + "Fallback":
        return
    if el.tag == W + "p":
        buf, boxes = [], []

        def own(e):
            for ch in e:
                if ch.tag == MC + "Fallback":
                    continue
                if ch.tag == W + "txbxContent":
                    boxes.append(ch)
                elif ch.tag == W + "t":
                    buf.append(ch.text or "")
                elif ch.tag == W + "br":
                    buf.append("\n")
                else:
                    own(ch)
        own(el)
        out.append("".join(buf))
        for b in boxes:
            _docx_paras(b, out)
        return
    for ch in el:
        _docx_paras(ch, out)


def _embedded_frags(z, prefix):
    """グラフ（c:/cx:）と SmartArt データの断片。変換器とは別に、要素単位で直接数える。

    グラフ: リッチテキスト段落 a:p、参照式 f、キャッシュ/リテラル値 v、ChartEx の pt。
    SmartArt: データパーツの a:p（描画パーツは同じ文字のコピーなので数えない）。
    軸目盛り等の描画文字列は断片にしない。埋め込みブックはここでは数えず、
    展開ブロックの再帰照合（_check_embedded）で見る。
    """
    return [t for frags in _embedded_frag_parts(z, prefix).values() for t in frags]


def _embedded_frag_parts(z, prefix):
    """_embedded_frags と同じ定義をパーツごとに分けたもの（容器検査用）。"""
    out = {}
    for n in sorted(z.namelist()):
        if re.match(rf"{prefix}charts/chart\d+\.xml$", n):
            root = ET.fromstring(z.read(n))
            frags = _a_paras(root)
            for e in root.iter():
                if e.tag in (C + "f", CX + "f", C + "v", CX + "v", CX + "pt") and (e.text or "").strip():
                    frags.append(e.text)
            out[n] = frags
        elif re.match(rf"{prefix}diagrams/data\d+\.xml$", n):
            out[n] = _a_paras(ET.fromstring(z.read(n)))
    return out


def extract_docx(path):
    z = zipfile.ZipFile(path)
    body = []
    _docx_paras(ET.fromstring(z.read("word/document.xml")), body)
    extras = []
    for n in z.namelist():
        if re.match(r"word/(header|footer|footnotes|endnotes|comments)\d*\.xml$", n):
            _docx_paras(ET.fromstring(z.read(n)), extras)
    return [t for t in body if t.strip()], [t for t in extras if t.strip()] + _embedded_frags(z, "word/")


def _shared(z):
    out = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(S + "si"):
            # ふりがな(rPh)内の t は表示文字ではないので除く: si/t と si/r/t だけ
            parts = [t for t in si.findall(S + "t")] + [t for r in si.findall(S + "r") for t in r.findall(S + "t")]
            out.append("".join(t.text or "" for t in parts))
    return out


def _sheet_entries(z):
    """[(シート名, パーツ, rels の Type 末尾)]。ワークシートかはパーツ名でなく Type で決める。

    定型外のパーツ名（xl/sheets/partA.xml 等）のワークシートを、パスだけ見て
    チャートシート扱いにすると、クリーンな変換がシート見出しの不備で落ちる
    （2026-12-12 独立検証の合成ケース）。Type が無いときだけパスで補う。
    """
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    tgt = {r.get("Id"): (r.get("Target"), (r.get("Type") or "").rsplit("/", 1)[-1]) for r in rels}
    out = []
    for sh in wb.iter(S + "sheet"):
        t, rtype = tgt[sh.get(RELNS + "id")]
        part = "xl/" + t.lstrip("/").replace("xl/", "", 1)
        out.append((sh.get("name"), part,
                    rtype or ("worksheet" if part.startswith("xl/worksheets/") else "")))
    return out


def _sheet_paths(z):
    return [(n, part) for n, part, _t in _sheet_entries(z)]


def _decode_ooxml(text):
    """`_x000a_` 形式の OOXML 文字エスケープを戻す（データ検証の属性値の改行等）。"""
    return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), text or "")


def extract_xlsx(path):
    """[(座標つきキー, 値文字列, 種別)]。種別: str / num / formula / aux。

    aux はデータ検証・条件付き書式の原文文字列（式・メッセージ・対象文字列）。
    シート末尾に置かれるため順序逆転の対象にはしないが、欠落・余分の対象にはする。
    """
    z = zipfile.ZipFile(path)
    sst = _shared(z)
    frags = []
    for name, sp in _sheet_paths(z):
        root = ET.fromstring(z.read(sp))
        for c in root.iter(S + "c"):
            t, v = c.get("t"), c.find(S + "v")
            fe = c.find(S + "f")
            if fe is not None and fe.text:
                frags.append((f"{name}!{c.get('r')}", "=" + fe.text, "formula"))
            if t == "s" and v is not None:
                val, kind = sst[int(v.text)], "str"
            elif t == "inlineStr":
                val, kind = "".join(x.text or "" for x in c.iter(S + "t")), "str"
            elif t in ("str", "e") and v is not None:
                val, kind = v.text or "", "str"
            elif t == "b" and v is not None:
                val, kind = ("TRUE" if v.text == "1" else "FALSE"), "str"
            elif v is not None:
                val, kind = v.text, "num"
            else:
                continue
            if val is not None and val.strip() != "":
                frags.append((f"{name}!{c.get('r')}", val, kind))
        for dv in root.iter(S + "dataValidation"):
            texts = [(dv.find(S + f).text if dv.find(S + f) is not None else None)
                     for f in ("formula1", "formula2")]
            texts += [dv.get(a) for a in ("promptTitle", "prompt", "errorTitle", "error")]
            frags += [(f"{name}!(dataValidation)", t, "aux") for t in map(_decode_ooxml, texts) if t.strip()]
        for r in root.iter(S + "cfRule"):
            texts = [r.get("text")] + [f.text for f in r.findall(S + "formula")]
            frags += [(f"{name}!(conditionalFormatting)", t, "aux")
                      for t in map(_decode_ooxml, texts) if t.strip()]
        rels_p = sp.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels_p in z.namelist():
            for r in ET.fromstring(z.read(rels_p)):
                if r.get("Type", "").endswith("/comments"):
                    tg = r.get("Target")
                    cp = tg.lstrip("/") if tg.startswith("/") else "xl/" + tg.replace("../", "")
                    for cm in ET.fromstring(z.read(cp)).iter(S + "comment"):
                        txt = "".join(x.text or "" for x in cm.iter(S + "t"))
                        frags.append((f"{name}!{cm.get('ref')}(comment)", txt, "str"))
        for dv in root.iter(X14 + "dataValidation"):
            texts = [e.text for e in dv.iter() if e.tag.endswith("}f")]
            texts += [dv.get(a) for a in ("promptTitle", "prompt", "errorTitle", "error")]
            frags += [(f"{name}!(dataValidation x14)", t, "aux") for t in map(_decode_ooxml, texts) if t.strip()]
    # 描画図形の文字（グラフ/SmartArt は _embedded_frags）。同じ描画を複数シートが
    # 参照すれば変換器はシートごとに同じ文字を出すので、参照するワークシートの数だけ
    # 数える（1回だけ数えるとクリーンな変換が余分字で落ちる。2026-12-12 独立検証）。
    # どのワークシートからも辿れない描画は1回数えて容器検査の帰属不明にする
    drawing_hosts = {}
    for name, part, rtype in _sheet_entries(z):
        if rtype == "worksheet":
            for _rid, (kind, tgt, ext) in _part_rels(z, part).items():
                if kind == "drawing" and not ext and tgt in z.namelist():
                    drawing_hosts.setdefault(tgt, []).append(name)
    for n in sorted(z.namelist()):
        if re.match(r"xl/drawings/drawing\d+\.xml$", n):
            texts = _a_paras(ET.fromstring(z.read(n)))
            hosts = drawing_hosts.get(n)
            frags += [(f"{h}!(drawing {n})", t, "aux") for h in hosts for t in texts] if hosts \
                else [(f"(drawing {n})", t, "aux") for t in texts]
    frags += [("(chart/diagram)", t, "aux") for t in _embedded_frags(z, "xl/")]
    return frags


def _a_paras(root, skip_ph=()):
    out = []

    def visit(el):
        if el.tag == P + "sp":
            ph = el.find(f"{P}nvSpPr/{P}nvPr/{P}ph")
            if ph is not None and ph.get("type") in skip_ph:
                return
        if el.tag == A + "p":
            out.append("".join((t.text or "") if t.tag == A + "t" else "\n"
                               for t in el.iter() if t.tag in (A + "t", A + "br")))
            return
        for ch in el:
            visit(ch)
    visit(root)
    return [t for t in out if t.strip()]


def extract_pptx(path):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    num = lambda n: int(re.search(r"(\d+)\.xml$", n).group(1))
    frags = []
    # 表示順のパーツは定型外の名前（slideC.xml 等）でも数える。パーツ名の定型だけ見ると
    # 変換器が出した文字が余分字になる（2026-12-12 独立検証）。表示順の外の定型
    # パーツも従来どおり数える（変換器が出さなければ欠落として見える）
    slides = _pptx_slides(z)
    shown = [part for _i, part, _n in slides]
    seen_notes = []
    for _i, _part, notes in slides:
        if notes and notes not in seen_notes:
            seen_notes.append(notes)
    for n in shown + [n for n in sorted((n for n in names
                                         if re.match(r"ppt/slides/slide\d+\.xml$", n)), key=num)
                      if n not in shown]:
        frags += _a_paras(ET.fromstring(z.read(n)))
    for n in seen_notes + [n for n in sorted((n for n in names
                                              if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)), key=num)
                           if n not in seen_notes]:
        frags += _a_paras(ET.fromstring(z.read(n)), skip_ph=_NOTES_SKIP_PH)
    return frags + _pptx_master_frags(z) + _embedded_frags(z, "ppt/")


_NOTES_SKIP_PH = ("sldImg", "sldNum", "hdr", "dt", "ftr")


def _pptx_master_frags(z):
    """マスタ/レイアウトの非プレースホルダ文字: 図形・コネクタの txBody と表。

    グラフ/SmartArt のフレームは _embedded_frags がパーツ単位で数える（二重にしない）。
    """
    frags = []
    for n in sorted(n for n in z.namelist()
                    if re.match(r"ppt/(slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml$", n)):
        def visit(el):
            if el.tag == MC + "Fallback":
                return
            if el.tag in (P + "sp", P + "cxnSp", P + "graphicFrame"):
                if el.find(f".//{P}ph") is None:
                    target = el.find(f".//{A}tbl") if el.tag == P + "graphicFrame" \
                        else el.find(P + "txBody")
                    if target is not None:
                        frags.extend(_a_paras(target))
                return
            for ch in el:
                visit(ch)
        visit(ET.fromstring(z.read(n)))
    return frags


# ------------------------------------------------------------ MD 側
NOTE_RE = re.compile(r"^> 【変換器】.*$", re.M)
STRUCT_RE = re.compile(r"^#{1,6} 〔.*〕\s*$", re.M)
COMMENT_RE = re.compile(r"<!--.*?-->", re.S)
XLSX_ROW = re.compile(r"^- 行\d+(?: \[非表示行\])?: ", re.M)
XLSX_COORD = re.compile(r"(?:^|(?<=\| ))[A-Z]{1,3}\d+(?:\([A-Z0-9:]+結合\))?=", re.M)
XLSX_TAG = re.compile(r" \{(?:[^{}]*)\}")
SYNTAX_CHARS = set("|-#>*:=,()[]{}\\ ")


# ------------------------------------------------------------ 採番ラベルの申告（docx）
# 変換器は自動採番ラベルを段落冒頭に描画どおり置き、出所コメントで申告する:
#   num="3.2" numId=5 ilvl=1 @L1        … 出所コメント以降のブロック内 1 行目の冒頭
#   num="(1)" numId=7 ilvl=0 @L3C2P1   … 表の 3 行目（区切り行を含む）・2 列目・<br> 区切りの 1 番目の冒頭
# 申告されたラベルは、申告どおりの位置にある場合だけ残余文字の計算から除く（全体置換はしない）。
# 位置に無い申告は label_misplaced として数え、文字はそのまま残余に残る。
# これは「XMLに無い文字を変換器が申告つきで足した」ことの確認であり、採番の正しさの証明ではない。
DECL_RE = re.compile(r'num=("(?:[^"\\]|\\.)*") numId=\S+ ilvl=\d+ @L(\d+)(?:C(\d+)P(\d+))?')
LINE_PREFIX = re.compile(r"^(?:#{1,6} |> )? *(?:- )?")   # ilvl の字下げを含む
CELL_SPLIT = re.compile(r"(?<!\\)\|")


def _strip_at_start(s, label):
    """s の先頭（行頭記法の後）に label があれば (除いた文字列, 残り本文) を返す。無ければ None。"""
    head = LINE_PREFIX.match(s).group(0)
    rest = s[len(head):]
    if not rest.startswith(label):
        return None
    return head + rest[len(label):], rest[len(label):]


def _strip_cell(line, col, seg, label):
    cells = CELL_SPLIT.split(line)
    if col >= len(cells):
        return None
    label = label.replace("\\", "\\\\").replace("|", "\\|")   # 表セルの記法（\ と | のエスケープ）に合わせる
    body = cells[col][1:] if cells[col].startswith(" ") else cells[col]   # GFM の区切り空白は1つだけ外す
    parts = body.split("<br>")
    if seg - 1 >= len(parts) or not parts[seg - 1].startswith(label):
        return None
    rest = parts[seg - 1][len(label):]
    parts[seg - 1] = rest
    cells[col] = " " + "<br>".join(parts)
    return "|".join(cells), rest


def strip_declared_labels(text):
    """(ラベルを除いたMD, [(ラベル, 段落冒頭の本文)], 位置に無かった申告数)。"""
    lines = text.split("\n")
    numbered, misplaced = [], 0
    i = 0
    while i < len(lines):
        line = lines[i]
        decls = DECL_RE.findall(line) if line.startswith("<!-- src:") else []
        if not decls:
            i += 1
            continue
        end = i + 1
        while end < len(lines) and not lines[end].startswith("<!--"):
            end += 1
        for q, ln, col, seg in decls:
            label = json.loads(q)
            k = i + int(ln)
            got = None
            if k < end:
                got = _strip_cell(lines[k], int(col), int(seg), label) if col else _strip_at_start(lines[k], label)
            if got is None:
                misplaced += 1
                continue
            lines[k] = got[0]
            numbered.append((label, got[1].split("<br>")[0].split("|")[0]))
        i = end
    return "\n".join(lines), numbered, misplaced


def split_md(text, kind):
    """(可視本文, 変換器行数)。コメントと変換器文言を除く。"""
    if kind == "xlsx":
        # GFM表の再掲は行単位表現と同内容の表示用重複（出所コメントで明示）。二重に数えない
        text = re.sub(r"(?m)^<!-- src:.*表（行単位表現の再掲） -->\n(?:> 【変換器】.*\n)?(?:\|.*\n?)+", "", text)
    no_comment = COMMENT_RE.sub("", text)
    n_notes = len(NOTE_RE.findall(no_comment)) + len(STRUCT_RE.findall(no_comment))
    visible = STRUCT_RE.sub("", NOTE_RE.sub("", no_comment))
    if kind == "xlsx":
        # 固定構文の除去は行表現（と表の再掲）だけに適用する。コメント・データ検証等の
        # 原文引用に {…} や日付らしい文字列があっても消さないため。
        # 日付セルのISO表記だけ除く（元値は座標つき確認で検証）。文字列セル中の日付らしい
        # 文字列（実物の『ex) 1999-01-08』）まで消さないよう、{日付 タグの直前だけに限る
        date = re.compile(r"\d{4}-\d\d-\d\d(?:T\d\d:\d\d:\d\d(?:\.\d+)?)?(?= \{日付)")
        lines = []
        for line in visible.split("\n"):
            if XLSX_ROW.match(line):
                line = XLSX_TAG.sub("", XLSX_COORD.sub("", XLSX_ROW.sub("", date.sub("", line))))
            lines.append(line)
        visible = "\n".join(lines)
    return visible, n_notes


def norm(s: str) -> str:
    """空白（改行以外）を除き、<br> は改行にする。行境界は残す（別セル・別段落をまたぐ偶然一致を防ぐ）。"""
    s = s.replace("<br>", "\n").replace("\\|", "|").replace("\\\\", "\\")
    s = re.sub(r"[^\S\n]+", "", s.replace("\r", ""))
    return re.sub(r"\n+", "\n", s)


def _find_boundary(hay, needle):
    """境界（行頭・構文・消費済み）に接する出現を優先する。

    貪欲な最初の部分一致だと、実物で『台帳\\nシステム』が『基本台帳\\nシステム』の
    末尾を食い、『基本台帳』が欠落＋余分として二重に誤判定された。
    """
    if not needle:
        return -1
    best, best_score, i = -1, -1, hay.find(needle)
    while i >= 0:
        j = i + len(needle)
        score = (i == 0 or hay[i - 1] in "\n\0" or hay[i - 1] in SYNTAX_CHARS) + \
                (j >= len(hay) or hay[j] in "\n\0" or hay[j] in SYNTAX_CHARS)
        if score > best_score:
            best, best_score = i, score
            if score == 2:
                break
        i = hay.find(needle, i + 1)
    return best


def match(fragments, visible, ordered):
    """消費方式: 同一断片が n 回あれば MD にも n 回要求する。ordered なら出現順も数える。"""
    v = norm(visible)
    missing, reversed_n = [], 0
    pos = 0
    if ordered:
        for f in fragments:
            nf = norm(f).strip("\n")
            i = v.find(nf, pos)
            if i >= 0:
                pos = i + len(nf)
            else:
                reversed_n += 1
    remaining = v
    for f in sorted(fragments, key=lambda s: -len(norm(s))):
        nf = norm(f).strip("\n")
        i = _find_boundary(remaining, nf)
        if i < 0:
            missing.append(f)
        else:
            remaining = remaining[:i] + "\0" + remaining[i + len(nf):]
    residue = "".join(ch for ch in remaining if ch not in "\0\n" and ch not in SYNTAX_CHARS)
    return missing, reversed_n, residue


# ------------------------------------------------------------ pdf 形式（pypdf の別経路）
# 変換器の文字は pdfminer.six、こちらは pypdf。行分割・空白・順序は抽出器で違うため、
# 主指標はページ単位の正規化文字（空白・U+FFFD・制御文字を除く）の多重集合。
# 同じページ内での入れ替え・読み順・座標の正しさは保証しない（DESIGN.md）。
# 補助テキスト（文書情報・しおり・注釈・リンク先・フォーム・添付名）は両方 pypdf なので
# 死角は共通だが、MD への書き落としは検出する。forge/ は import しない。
class PdfPasswordError(Exception):
    pass


class PdfNoTextError(Exception):
    pass


class PdfLimitError(Exception):
    pass


class PdfNoPagesError(Exception):
    pass


# 変換器（forge/pdf_md.py）と同じファイルサイズ・ページ数上限。forge/ を import しないため
# 値はここにも書くが、ずれは tests/test_forge.py で検出する。文字数（500万）は LTChar の数で
# pypdf の文字数とは数え方が違い、画像の画素/展開量は検証器が画像を復号しないため、
# どちらも変換器側だけの上限（検証側の入力はサイズとページ数で縛る）。
PDF_MAX_BYTES = 256 * 1024 * 1024
PDF_MAX_PAGES = 2000


def _pdf_reader(path):
    from pypdf import PdfReader
    size = Path(path).stat().st_size
    if size > PDF_MAX_BYTES:
        raise PdfLimitError(f"ファイルが上限 {PDF_MAX_BYTES // (1024 * 1024)}MiB を超えます"
                            f"（{size} バイト。検証していません）")
    reader = PdfReader(str(path))
    if reader.is_encrypted and reader.decrypt("") == 0:
        raise PdfPasswordError("パスワードが要る暗号化 PDF です（検証していません。"
                               "人間が解除した写しを用意してください）")
    if len(reader.pages) > PDF_MAX_PAGES:
        raise PdfLimitError(f"ページ数が上限 {PDF_MAX_PAGES} を超えます"
                            f"（{len(reader.pages)}。検証していません）")
    if not len(reader.pages):
        # 断片0件の「100%」にしない。変換器も0ページは失敗にする
        raise PdfNoPagesError("ページがありません（0ページの PDF）。検証していません")
    return reader


def _pdf_chars(s):
    return Counter(c for c in s if not c.isspace() and c != "�" and ord(c) >= 32 and ord(c) != 127)


def _pdf_classified_lines(text):
    """[(行, ページ番号 or None, 描画行か)]。描画行 = ページの描画行節の中の `- ` 行だけ。

    描画行節の外の `- ` 行や、節の中でも `- ` で始まらない行は描画行ではない
    （補助テキスト側の残余として数える。無印の追加を描画行の陰に隠せないため）。
    """
    out, current, drawing = [], None, False
    for line in text.split("\n"):
        m = re.match(r"^## 〔ページ (\d+)〕$", line)
        if m:
            current, drawing = int(m.group(1)), False
            out.append((line, current, False))
            continue
        if line.startswith("## "):
            current, drawing = None, False
        elif current is not None and line.startswith("### "):
            drawing = line == "### 〔描画行〕"
            out.append((line, current, False))
            continue
        out.append((line, current, bool(current is not None and drawing and line.startswith("- "))))
    return out


def _pdf_md_pages(text):
    """{ページ番号: 描画行の原文}。固定構文（座標タグ・区切り）だけを外す。"""
    pages = {}
    for line, current, drawing in _pdf_classified_lines(text):
        if current is not None:
            pages.setdefault(current, [])
        if not drawing:
            continue
        body = re.sub(r"^- .*?: (?=\[)", "", line, count=1)
        for seg in re.split(r" \| (?=\[)", body):
            seg = re.sub(r"^\[[^\]]*\] ?", "", seg)
            seg = seg.replace("\\\\", "\0").replace("\\<", "\x01").replace("\\|", "|")
            pages[current].append(seg.replace("<br>", "\n").replace("\x01", "<").replace("\0", "\\"))
    return {k: "".join(v) for k, v in pages.items()}


_PDF_LINE_BREAKS = re.compile(r"\r\n|[\r\n\v\f\x1c-\x1e\x85\u2028\u2029]")


def _pdf_aux_norm(s, from_md=False):
    """補助テキスト照合の正規化。改行以外の空白を除き、行境界は残す（Office の norm と同じ流儀）。

    MD 側だけ、変換器のエスケープ（\\\\ と \\<）を戻してから改行印 <br> を改行にする。
    順序が逆だと原文の literal な <br>（MD では \\<br>）まで改行になって誤欠落する。
    `>` や `|` は原文にありうるので一律には消さない（引用符の `>` は残余計算で構文文字として除く）。
    """
    if from_md:
        s = (s.replace("\\\\", "\0").replace("\\<", "\x01").replace("<br>", "\n")
             .replace("\x01", "<").replace("\0", "\\"))
    s = _PDF_LINE_BREAKS.sub("\n", s)
    s = re.sub(r"[^\S\n]+", "", s)
    return re.sub(r"\n+", "\n", s)


def _pdf_aux_grouped(reader):
    """補助テキストの断片を容器ごとに（変換器とは別に pypdf の構造を直接読む）。

    容器は文書情報／しおり／ページごとの注釈・リンク／フォーム／添付等で、
    MD の既存の節に対応する（docs/container-checks-2026-12-12.md）。
    """
    groups = {}
    def obj(v):
        return v.get_object() if hasattr(v, "get_object") else v
    def add(key, items):
        groups.setdefault(key, []).extend(x for x in items if x.strip())
    try:
        add("文書情報", [str(v) for v in (reader.metadata or {}).values()
                         if v is not None and str(v)])
    except Exception:
        pass
    titles = []
    def visit(items):
        for it in items or []:
            visit(it) if isinstance(it, list) else titles.append(str(getattr(it, "title", it)))
    try:
        visit(reader.outline)
    except Exception:
        pass
    add("しおり", titles)
    for i, page in enumerate(reader.pages, 1):
        out = []
        for ref in obj(page.get("/Annots")) or []:
            a = obj(ref)
            if not isinstance(a, dict) or str(a.get("/Subtype", "")) == "/Widget":
                continue
            out += [str(a[k]) for k in ("/T", "/Subj", "/Contents") if a.get(k)]
            action = obj(a.get("/A")) or {}
            if isinstance(action, dict) and action.get("/URI"):
                out.append(str(action["/URI"]))
        add(f"ページ{i}注釈・リンク", out)
    try:
        out = []
        for name, f in (reader.get_fields() or {}).items():
            out.append(str(name))
            if f.get("/TU"):
                out.append(str(f["/TU"]))
            if f.get("/V") is not None and str(f["/V"]):
                out.append(str(f["/V"]))
        add("フォーム", out)
    except Exception:
        pass
    try:
        root = obj(reader.trailer.get("/Root")) or {}
        names = obj(root.get("/Names")) or {}
        found = []
        def tree(node, depth=0):
            node = obj(node)
            if not isinstance(node, dict) or depth > 20:
                return
            arr = obj(node.get("/Names")) or []
            for i in range(0, len(arr) - 1, 2):
                spec = obj(arr[i + 1])
                found.append(str((spec.get("/UF") or spec.get("/F") or arr[i]) if isinstance(spec, dict) else arr[i]))
            for kid in obj(node.get("/Kids")) or []:
                tree(kid, depth + 1)
        tree(names.get("/EmbeddedFiles"))
        add("添付・スクリプト・レイヤー", found)
    except Exception:
        pass
    return {k: v for k, v in groups.items() if v}


def _pdf_aux_fragments(reader):
    return [x for frags in _pdf_aux_grouped(reader).values() for x in frags]


def _pdf_visible(text):
    """描画行外の可視本文。逃がした \\\\ と \\< を先に退避する（\\<!-- のままだと
    split_md の HTMLコメント除去が原文を食う）。"""
    text = text.replace("\\\\", "\x02").replace("\\<", "\x03")
    visible, n_notes = split_md(text, "pdf")
    return visible.replace("\x02", "\\\\").replace("\x03", "\\<"), n_notes


def _pdf_aux_consume(frags, visible):
    """(欠けた断片, 消費後の残余)。消費方式で、構文文字だけ残余から除く。"""
    remaining = _pdf_aux_norm(visible, from_md=True)
    missing = []
    for frag in sorted(frags, key=lambda s: -len(_pdf_aux_norm(s))):
        key = _pdf_aux_norm(frag).strip("\n")
        if not key:
            continue
        i = _find_boundary(remaining, key)
        if i < 0:
            missing.append(frag[:60])
        else:
            remaining = remaining[:i] + "\0" + remaining[i + len(key):]
    return missing, "".join(ch for ch in remaining if ch not in "\0\n" and ch not in SYNTAX_CHARS)


def check_pdf(src, text, reader=None, md_dir=None):
    """(主指標の辞書, 変換器行数)。文字0件の『欠落0』を通さないため、テキスト層なしは例外。"""
    reader = reader or _pdf_reader(src)
    page_texts = [(p.extract_text() or "") for p in reader.pages]
    if not page_texts:
        raise PdfNoPagesError("ページがありません（0ページの PDF）。検証していません")
    if not any(t.strip() for t in page_texts):
        raise PdfNoTextError(f"全{len(page_texts)}ページにテキスト層の文字がありません（スキャン等）。"
                             "検証していません（画像転記か OCR 済みの写しが要ります）")
    md_pages = _pdf_md_pages(text)
    missing = extra = total = 0
    per_page, samples = [], []
    for i, t in enumerate(page_texts, 1):
        want, got = _pdf_chars(t), _pdf_chars(md_pages.get(i, ""))
        m, e = want - got, got - want
        total += sum(want.values())
        missing += sum(m.values())
        extra += sum(e.values())
        if m or e:
            per_page.append({"page": i, "missing_chars": sum(m.values()), "extra_chars": sum(e.values()),
                             "missing": dict(list(m.items())[:20]), "extra": dict(list(e.items())[:20])})
            samples.append(f"ページ{i}: 欠落{sum(m.values())}字 {''.join(list(m.elements())[:30])!r}"
                           f" / 余分{sum(e.values())}字 {''.join(list(e.elements())[:30])!r}")
    for i in sorted(set(md_pages) - set(range(1, len(page_texts) + 1))):
        extra += sum(_pdf_chars(md_pages[i]).values())
        samples.append(f"ページ{i}: 元資料に無いページの描画行")
    # 補助テキストは描画行の外で消費方式（しおりの題が本文見出しと同文でも誤魔化せない）。
    # 消費後の残余も余分に数える（Office 形式の残余文字と同じ流儀。構文文字だけ除く）。
    # これが無いと、描画行外への無印の追加・`> ` の捏造注釈・注釈行の重複が欠落0・余分0で通る。
    # 除くのは正本の構造だけ: HTMLコメント・変換器行・構造見出し（split_md）と描画行そのもの。
    nondrawing = "\n".join(line for line, _, drawing in _pdf_classified_lines(text) if not drawing)
    visible, n_notes = _pdf_visible(nondrawing)
    grouped = _pdf_aux_grouped(reader)
    aux = [x for frags in grouped.values() for x in frags]
    aux_missing, aux_residue = _pdf_aux_consume(aux, visible)
    # 容器検査: 描画行は上のページ単位多重集合がそのもの。ここは補助テキストの
    # 節（文書情報・しおり・ページごとの注釈・フォーム・添付等）とページ見出しの
    # 連続性だけを見る（docs/container-checks-2026-12-12.md）
    section_texts, key, section_order = {}, "冒頭", []
    for line, _page, drawing in _pdf_classified_lines(text):
        m = re.match(r"^## 〔(.+)〕$", line)
        if m and not drawing:
            pm = re.fullmatch(r"ページ (\d+)", m.group(1))
            key = f"ページ{pm.group(1)}注釈・リンク" if pm else m.group(1)
            section_order.append(key)
        if not drawing:
            section_texts.setdefault(key, []).append(line)
    # 同じ節見出しを末尾に複製して補助テキストを移す改竄を落とす（ページ見出しの
    # 連続性だけでは文書情報・フォーム等の複製が見えない。2026-12-12 独立検証）
    c_missing = [f"節が重複している: {k}（{n}回）"
                 for k, n in Counter(section_order).items()
                 if n > 1 and not re.fullmatch(r"ページ\d+注釈・リンク", k)]
    headings = [int(m.group(1)) for l in text.split("\n")
                for m in [re.match(r"^## 〔ページ (\d+)〕$", l)] if m]
    if headings != list(range(1, len(page_texts) + 1)):
        c_missing.append(f"ページ見出しが 1..{len(page_texts)} と違う: MD={headings}")
    for ckey, frags in grouped.items():
        miss, _res = _pdf_aux_consume(
            frags, _pdf_visible("\n".join(section_texts.get(ckey, [])))[0])
        c_missing += [f"{ckey}: {x}" for x in miss]
    img_total, img_missing, img_info = _check_pdf_images(reader, text, md_dir)
    return {
        "image_checks": img_total, "image_missing": len(img_missing),
        "image_missing_samples": img_missing[:10], "image_info": img_info,
        "fragments": total, "missing": missing, "residue_chars": extra + len(aux_residue),
        "residue_sample": aux_residue[:80],
        "missing_samples": samples[:10],
        "container_checks": len(aux) + len(page_texts),
        "container_missing": c_missing, "container_unchecked": 0,
        "pdf_format": {
            "pages": len(page_texts), "pages_with_diff": len(per_page), "per_page_diff": per_page[:20],
            "drawing_extra_chars": extra,
            "aux_fragments": len(aux), "aux_missing": len(aux_missing),
            "aux_missing_samples": aux_missing[:10],
            "aux_residue_chars": len(aux_residue), "aux_residue_sample": aux_residue[:80],
            "unmapped_in_md": sum(t.count("�") for t in md_pages.values()),
            "definition": "断片=ページ単位の正規化文字（空白・U+FFFD・制御文字を除く。MD構文文字も数える）の"
                          "多重集合。余分=描画行の余分文字＋描画行外で補助テキストを消費した残余"
                          "（構文文字を除く。Office 形式の残余と同じ流儀）。"
                          "読み順・行の束ね方・座標・同じページ内の入れ替えは保証しない",
        },
    }, n_notes



# ------------------------------------------------------------ 画像の検査（独立経路）
# 画像内の文字そのものは機械検証の対象外（転記は視覚読み取り）。ここで見るのは、
# 元資料を独立に走査した画像配置・参照の件数と、MD の画像一覧・抽出ファイルの実体
# （バイト列のハッシュ）・転記の有無の申告が食い違っていないことだけ。
# 「何を配置と数えるか」の定義は変換器と同じ（forge/office_media.py 冒頭の線引き。
# docx/xlsx は pic・図形/線の塗り・VML・背景・セル内画像・グラフ/描画パーツ、
# pptx はスライド上の p:pic だけ、mc:Fallback のコピーとテーマ等は対象外）で、
# 走査のコードは標準ライブラリだけで別に書く。配置サイズ・切り抜き・優先順位表の
# スコアは見ていない。出力先未指定で未抽出と明記された MD（直接変換）は、抽出
# ファイルの実体までは要求しない（件数は image_info に残す）。
_V = "urn:schemas-microsoft-com:vml"
_O = "urn:schemas-microsoft-com:office:office"
_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
_IMG_DISPLAY = ("a:blip", "a:blip(r:link)", "asvg:svgBlip", "v:imagedata", "v:fill",
                "picture(r:id)", "richData")


def _ln(el):
    return el.tag.split("}")[1] if isinstance(el.tag, str) and "}" in el.tag else el.tag


def _ns_of(el):
    return el.tag[1:].split("}")[0] if isinstance(el.tag, str) and el.tag.startswith("{") else ""


def _part_rels(z, part):
    import posixpath
    d, base = posixpath.split(part)
    relp = posixpath.join(d, "_rels", base + ".rels")
    if relp not in z.namelist():
        return {}
    out = {}
    for rel in ET.fromstring(z.read(relp)):
        tgt, ext = rel.get("Target") or "", rel.get("TargetMode") == "External"
        if not ext:
            tgt = tgt[1:] if tgt.startswith("/") else posixpath.normpath(posixpath.join(d, tgt))
            from urllib.parse import unquote
            if tgt not in z.namelist() and unquote(tgt) in z.namelist():
                tgt = unquote(tgt)      # OPC の URI 符号化（%20 等）
        out[rel.get("Id")] = ((rel.get("Type") or "").rsplit("/", 1)[-1], tgt, ext)
    return out


def _img_target(host, rid, external=False):
    rel = host.get(rid)
    if rel is None:
        return f"unresolved:{rid}"
    return ("external:" + rel[1]) if (external or rel[2]) else rel[1]


def _blip_refs_v(blip, host):
    out = []

    def add(role, rid, external=False):
        if rid is not None:
            out.append((role, _img_target(host, rid, external)))
    add("a:blip", blip.get(RELNS + "embed"))
    add("a:blip(r:link)", blip.get(RELNS + "link"), True)
    for e in blip.iter(f"{{{_ASVG}}}svgBlip"):
        add("asvg:svgBlip", e.get(RELNS + "embed"))
        add("asvg:svgBlip", e.get(RELNS + "link"), True)
    for e in blip.iter(f"{{{_A14}}}imgLayer"):
        add("a14:imgLayer", e.get(RELNS + "embed"))
    return out


def _img_placements(root, part, host, pptx=False):
    """[(種類, [(参照の種類, 対象)], 代替テキスト, 図形id)]。mc:Fallback は除く
    （pptx で Choice の無い AlternateContent は変換器が Fallback を歩くので数える）。"""
    par = {c: e for e in root.iter() for c in e}

    def ancestors(el):
        a = par.get(el)
        while a is not None:
            yield a
            a = par.get(a)

    def alt_of(el):
        cnv = next((e for e in el.iter() if _ln(e) == "cNvPr"), None)
        alt = cnv.get("descr", "") if cnv is not None else ""
        if not alt and not any(_ln(a) in ("grpSp", "wgp") for a in ancestors(el)):
            for a in ancestors(el):
                if _ln(a) in ("inline", "anchor"):
                    d = next((c for c in a if _ln(c) == "docPr"), None)
                    alt = d.get("descr", "") if d is not None else ""
                    break
        return alt, (cnv.get("id", "") if cnv is not None else "")
    out = []

    def walk(el):
        if not isinstance(el.tag, str):
            return
        if el.tag == MC + "Fallback":
            parent = par.get(el)
            if not (pptx and parent is not None and parent.find(MC + "Choice") is None):
                return
        name, ns = _ln(el), _ns_of(el)
        if pptx and name == "oleObj":
            return                      # OLE のプレビュー pic は配置に数えない
        if name == "pic" and (not pptx or ns == P.strip("{}")):
            fill = next((e for e in el if _ln(e) == "blipFill"), None)
            blip = fill.find(A + "blip") if fill is not None else None
            alt, sid = alt_of(el)
            out.append(("picture", _blip_refs_v(blip, host) if blip is not None else [], alt, sid))
            return
        if not pptx and name == "blipFill" and ns == A.strip("{}"):
            blip = el.find(A + "blip")
            shape = next((a for a in ancestors(el)
                          if _ln(a) in ("wsp", "sp", "cxnSp", "grpSp", "wgp")), None)
            alt, sid = alt_of(shape) if shape is not None else ("", "")
            out.append(("shape_fill", _blip_refs_v(blip, host) if blip is not None else [], alt, sid))
            return
        if not pptx and name in ("imagedata", "fill") and ns == _V:
            rid = el.get(RELNS + "id") or el.get(f"{{{_O}}}relid") or el.get(f"{{{_O}}}href")
            if name == "fill" and not rid:
                pass
            else:
                shape = next((a for a in ancestors(el)
                              if _ln(a) in ("shape", "rect", "oval", "roundrect", "background")), None)
                ole = any(_ln(a) == "object" for a in ancestors(el))
                out.append(("ole_preview" if ole else "vml",
                            [(f"v:{name}", _img_target(host, rid))] if rid else [],
                            shape.get("alt", "") if shape is not None else "",
                            shape.get("id", "") if shape is not None else ""))
                return
        if not pptx and name == "blip" and ns == A.strip("{}"):
            out.append(("other", _blip_refs_v(el, host), "", ""))
            return
        for ch in el:
            walk(ch)
    walk(root)
    return out


def _office_expected(z, kind):
    """(配置 [(パーツ, 種類, 参照, 代替)], メディア接頭辞)。変換器と同じ範囲の定義。"""
    names, places, scanned = z.namelist(), [], set()

    def scan(part, pptx=False, adjust=None):
        scanned.add(part)
        try:
            root = ET.fromstring(z.read(part))
        except Exception:
            return
        for k, refs, alt, sid in _img_placements(root, part, _part_rels(z, part), pptx):
            places.append((part, adjust(k, sid) if adjust else k, refs, alt))
    if kind == "docx":
        for n in sorted(names):
            if re.match(r"word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$", n):
                scan(n)
        prefix = "word/media/"
        other = r"word/(charts/[^/]+|diagrams/[^/]+|drawings/[^/]+)\.(xml|vml)$"
    elif kind == "xlsx":
        for _name, sp in _sheet_paths(z):
            if sp not in names:
                continue
            scanned.add(sp)
            root, host = ET.fromstring(z.read(sp)), _part_rels(z, sp)
            for pic in root.iter(S + "picture"):
                rid = pic.get(RELNS + "id")
                places.append((sp, "background",
                               [("picture(r:id)", _img_target(host, rid))] if rid else [], ""))
            ole_ids = {o.get("shapeId") for o in root.iter(S + "oleObject")}
            for typ, dpart, _e in host.values():
                if typ == "drawing" and dpart in names:
                    scan(dpart)
            for tag in ("legacyDrawingHF", "legacyDrawing"):
                for el in root.iter(S + tag):
                    vpart = host.get(el.get(RELNS + "id"), ("", "", False))[1]
                    if vpart in names:
                        def adjust(k, sid, ids=ole_ids):
                            m = re.search(r"(\d+)$", sid or "")
                            return "ole_preview" if m and m.group(1) in ids else k
                        scan(vpart, adjust=adjust)
        part = "xl/richData/richValueRel.xml"
        if part in names:
            scanned.add(part)
            host = _part_rels(z, part)
            try:
                for el in ET.fromstring(z.read(part)).iter():
                    rid = el.get(RELNS + "id") if isinstance(el.tag, str) else None
                    if rid:
                        places.append((part, "cell_image",
                                       [("richData", _img_target(host, rid))], ""))
            except Exception:
                pass
        prefix = "xl/media/"
        other = r"xl/(charts/[^/]+|diagrams/[^/]+|drawings/[^/]+)\.(xml|vml)$"
    else:   # pptx: プレゼンテーションのスライド部品だけ（マスタ/レイアウト/ノートは対象外）
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        host = _part_rels(z, "ppt/presentation.xml")
        sld_ids = pres.find(P + "sldIdLst")
        for sid in sld_ids if sld_ids is not None else []:
            part = host.get(sid.get(RELNS + "id"), ("", "", False))[1]
            if part in names:
                scan(part, pptx=True)
        return places, "ppt/media/"
    for n in sorted(names):
        if n not in scanned and re.match(other, n):
            scan(n)
    return places, prefix


def _check_office_images(z, kind, text, md_dir):
    """(検査数, 不備, 情報)。MD の画像一覧と抽出ファイルの実体を独立走査と突き合わせる。"""
    import hashlib
    places, prefix = _office_expected(z, kind)
    expected = {}

    def entry(key, **kw):
        return expected.setdefault(key, {"refs": 0, "target": False, "parts": [], **kw})
    for part, k, refs, _alt in places:
        if not any(r in _IMG_DISPLAY for r, _ in refs):
            entry(("no_reference", len(expected), part), status="no_reference")["refs"] += 1
        for role, target in refs:
            if target.startswith("external:"):
                e = entry(target, status="external")
            elif target.startswith("unresolved:"):
                e = entry((part, target), status="unresolved_rel")
            elif target not in z.namelist():
                e = entry(("missing", target), status="missing_part")
            else:
                sha = hashlib.sha256(z.read(target)).hexdigest()
                e = entry(sha, status="embedded", sha=sha)
                if target not in e["parts"]:
                    e["parts"].append(target)
                if role in _IMG_DISPLAY and k != "ole_preview":
                    e["target"] = True
            e["refs"] += 1
    section = text.split("## 〔画像一覧〕", 1)[1] if "## 〔画像一覧〕" in text else ""
    listed = [l for l in section.split("\n")
              if l.startswith("> 【変換器】") and re.search(r"参照=\d+箇所", l)]
    missing, unchecked = [], 0
    by_sha = {}
    for l in listed:
        m = re.search(r"sha256先頭16=([0-9a-f]{16})", l)
        if m:
            by_sha.setdefault(m.group(1), []).append(l)
    for e in expected.values():
        if e["status"] != "embedded":
            continue
        lines = by_sha.get(e["sha"][:16], [])
        if len(lines) != 1:
            missing.append(f"画像一覧に {e['sha'][:16]}（{','.join(e['parts'])}）が"
                           f"{len(lines)}件（1件のはず）")
            continue
        line = lines[0]
        n = int(re.search(r"参照=(\d+)箇所", line).group(1))
        if n != e["refs"]:
            missing.append(f"画像 {e['sha'][:16]} の参照数 MD{n}件/元{e['refs']}件")
        if not e["target"]:
            continue
        if "抽出先=未抽出（出力先が指定されていない）" in line:
            unchecked += 1
            continue
        # 資料名に「; 転記」「）」等があっても切らないよう、ハッシュ名までを錨にする
        m = re.search(r"抽出先=(.+?" + e["sha"][:16] + r"\.[A-Za-z0-9]+); 転記", line)
        if not m:
            missing.append(f"画像 {e['sha'][:16]} の抽出先がMDに無い")
            continue
        f = (md_dir / m.group(1)) if md_dir is not None else None
        if f is None or not f.is_file():
            missing.append(f"抽出ファイルが無い {m.group(1)}")
        elif hashlib.sha256(f.read_bytes()).hexdigest() != e["sha"]:
            missing.append(f"抽出ファイルの中身が元と違う {m.group(1)}")
        tr = re.search(r"転記あり=(.+?" + e["sha"][:16] + r"\.transcript\.md)（", line)
        no = re.search(r"転記なし（置き場=(.+?" + e["sha"][:16] + r"\.transcript\.md)）", line)
        if bool(tr) == bool(no):
            missing.append(f"画像 {e['sha'][:16]} の転記の有無がMDから読めない")
        elif md_dir is not None:
            t = md_dir / (tr or no).group(1)
            exists = t.is_file() and bool(t.read_text(encoding="utf-8", errors="replace").strip())
            if exists != bool(tr):
                missing.append(f"転記の有無が実体と違う {(tr or no).group(1)}"
                               "（転記を書いたら再変換すること）")
    for status, marker in (("external", "外部リンク画像="), ("missing_part", "メディアが見つからない"),
                           ("unresolved_rel", "参照先が解決できない"),
                           ("no_reference", "表示用メディア参照が無い")):
        want = [e for e in expected.values() if e["status"] == status]
        got = [l for l in listed if marker in l]
        if len(got) != len(want):
            missing.append(f"{status} の画像一覧 MD{len(got)}件/元{len(want)}件")
    if len(listed) != len(expected):
        missing.append(f"画像一覧の項目数 MD{len(listed)}件/元{len(expected)}件")
    alts = [a for _p, _k, _r, a in places if a]
    for a, n in Counter(alts).items():
        shown = re.sub(r"\r\n|[\r\n\v\f\x1c-\x1e\x85\u2028\u2029]", "<br>", a)
        if text.count("代替テキスト=" + shown) < n:   # 同文の片方削除も見る（件数まで）
            missing.append(f"代替テキストがMDに無い/足りない「{a[:40]}」（元{n}件）")
    media = [n for n in z.namelist() if n.startswith(prefix) and not n.endswith("/")]
    for n in media:
        if n not in text:
            missing.append(f"メディア {n} がMDのどこにも出ていない")
    info = {"placements": len(places), "entries": len(expected),
            "targets": sum(1 for e in expected.values() if e["target"]),
            "unchecked_no_output": unchecked, "media_files": len(media),
            "definition": "配置・参照の件数、抽出ファイルのハッシュ、転記の有無、代替テキスト。"
                          "画像内の文字・配置サイズ・優先順位表のスコアは対象外"}
    return len(expected) + len(alts) + len(media), missing, info


def _pdf_image_placements(reader):
    """pypdf のコンテンツストリーム走査: ページごとの画像配置 [(幅, 高さ)|None]。

    変換器（pdfminer）とは別経路で、Do の画像 XObject とインライン画像を数え、
    Form XObject は再帰する。注釈の見た目（AP）・Type3 フォント・タイルパターンの
    中の画像は、変換器のページ配置にも入らないため数えない。
    """
    from pypdf.generic import ContentStream

    def obj(v):
        return v.get_object() if hasattr(v, "get_object") else v

    def walk(content, resources, depth, stack):
        out = []
        if depth > 10 or content is None:
            return out
        xobjs = obj((resources or {}).get("/XObject")) or {}
        for operands, op in ContentStream(content, None).operations:
            if op == b"INLINE IMAGE":
                d = operands[0] if isinstance(operands, (list, tuple)) and operands else operands
                d = d if isinstance(d, dict) else {}
                w = d.get("/W") or d.get("/Width")
                h = d.get("/H") or d.get("/Height")
                out.append((int(w), int(h)) if w and h else None)
            elif op == b"Do" and operands:
                xo = obj(xobjs.get(str(operands[0])))
                if xo is None:
                    continue
                st = str(xo.get("/Subtype", ""))
                if st == "/Image":
                    out.append((int(xo.get("/Width", 0)), int(xo.get("/Height", 0))))
                elif st == "/Form" and id(xo) not in stack:
                    out += walk(xo, obj(xo.get("/Resources")) or resources,
                                depth + 1, stack | {id(xo)})
        return out
    pages = []
    for page in reader.pages:
        try:
            pages.append(walk(page.get_contents(), obj(page.get("/Resources")) or {}, 0, set()))
        except Exception:
            pages.append(None)      # 読めないページは数えられない（不備として出す）
    return pages


def _check_pdf_images(reader, text, md_dir):
    """(検査数, 不備, 情報)。配置数・画素数の多重集合・抽出実体・転記の有無。"""
    import hashlib
    expected = _pdf_image_placements(reader)
    notes, current = {}, None
    for line in text.split("\n"):
        m = re.match(r"^## 〔ページ (\d+)〕$", line)
        if m:
            current = int(m.group(1))
        elif line.startswith("## "):
            current = None
        elif current is not None and line.startswith("> 【変換器】画像 配置 "):
            notes.setdefault(current, []).append(line)
    missing, unchecked = [], 0
    for i, want in enumerate(expected, 1):
        got = notes.get(i, [])
        if want is None:
            missing.append(f"ページ{i} のコンテンツストリームを pypdf で読めず画像を数えられない")
            continue
        if len(got) != len(want):
            missing.append(f"ページ{i} の画像配置 MD{len(got)}件/元{len(want)}件")
        elif all(w is not None for w in want):
            px = []
            for l in got:
                m = re.search(r"、(\d+)x(\d+)画素", l)
                if m:
                    px.append((int(m.group(1)), int(m.group(2))))
            if Counter(px) != Counter(want):
                missing.append(f"ページ{i} の画像の画素数が元と食い違う")
        for l in got:
            if "出力先未指定のため未抽出" in l:
                unchecked += 1
                continue
            m = re.search(r"抽出先 (.+?/[0-9a-f]{16}\.[A-Za-z0-9]+)、転記 (済み|未了)（(.+?\.transcript\.md)）", l)
            if not m:
                if "未抽出（" not in l:
                    missing.append(f"ページ{i} の画像に抽出先も未抽出の理由も無い")
                continue
            f = (md_dir / m.group(1)) if md_dir is not None else None
            if f is None or not f.is_file():
                missing.append(f"抽出ファイルが無い {m.group(1)}")
            elif hashlib.sha256(f.read_bytes()).hexdigest()[:16] != f.stem:
                missing.append(f"抽出ファイル名のハッシュと中身が違う {m.group(1)}")
            if md_dir is not None:
                t = md_dir / m.group(3)
                exists = t.is_file() and bool(
                    t.read_text(encoding="utf-8", errors="replace").strip())
                if exists != (m.group(2) == "済み"):
                    missing.append(f"転記の有無が実体と違う {m.group(3)}"
                                   "（転記を書いたら再変換すること）")
    total = sum(len(w or []) for w in expected)
    return total, missing, {"placements": total, "unchecked_no_output": unchecked,
                            "definition": "pypdf のコンテンツストリーム走査による配置数・画素数、"
                                          "抽出ファイルのハッシュ、転記の有無。未抽出の理由の妥当性と"
                                          "画像内の文字は対象外"}

# ------------------------------------------------------------ 容器単位の検査
# 計画と粒度の正本は docs/container-checks-2026-12-12.md。全体照合（断片・残余）は
# そのまま残し、断片が「どのスライド/シート/パーツの文字か」を別指標で見る。
# 段落・セル・図形の単位までは行かない（MD 側の区切りが出所コメントの申告に
# 依存し、変換器の並び替えを複製することになるため）。MD 側の容器は既存の
# 構造見出し（と docx コメントの出所コメント）だけで読むので、正本形式は変えない。
# 表示順・ノート・描画・グラフ・OLE の参照は OPC の rels を独立に解くが、
# 「何を参照と数えるか」の定義は変換器と同じ作者の定義で、死角は共通になりうる。
_ORPHAN_GRAPHIC = "参照から辿れなかったグラフ・SmartArt"
_ORPHAN_BOOK = "参照から辿れなかった埋め込みブック"
_HEADING2 = re.compile(r"^## 〔(.+)〕$")


def _section_key(title, kind):
    """構造見出しの題 -> 容器キー。既知の形だけ認識し、他は今の節に残す。"""
    if title in (_ORPHAN_GRAPHIC, _ORPHAN_BOOK, "画像一覧"):
        return title
    if kind == "docx":
        if title.startswith("付随パーツ: ") or title in (
                "アンカー不明のコメント", "グラフ・SmartArt・描画パーツ内の画像"):
            return title
    elif kind == "xlsx":
        if title.startswith("シート: "):
            return f"シート「{title[len('シート: '):]}」"
        if title in ("定義名", "セル内画像・グラフ・描画パーツ内の画像"):
            return title
    elif kind == "pptx":
        m = re.fullmatch(r"スライド (\d+)", title)
        if m:
            return f"スライド{m.group(1)}"
        if title in ("スライドマスタ・レイアウトの文字", "コメント"):
            return title
    return None


def _sections(text, kind):
    """(節キーの出現順, {キー: 本文}, [(キー, 開始行, 終了行)])。行番号は本文の行。

    同じキーが複数回出たら本文はつなげ、出現順に重複を残す（構造検査で落とす）。
    """
    lines = text.split("\n")
    order, spans = [], []
    key, start = ("本文" if kind == "docx" else "冒頭"), 0
    for i, line in enumerate(lines):
        m = _HEADING2.match(line)
        new = _section_key(m.group(1), kind) if m else None
        if new is not None:
            spans.append((key, start, i))
            key, start = new, i
    spans.append((key, start, len(lines)))
    texts = {}
    for key, a, b in spans:
        order.append(key)
        texts[key] = texts.get(key, "") + ("\n" if key in texts else "") + "\n".join(lines[a:b])
    return order, texts, spans


def _container_at(spans, line_index):
    for key, a, b in spans:
        if a <= line_index < b:
            return key
    return spans[-1][0] if spans else "冒頭"


def _duplicate_sections(order):
    return [f"節が重複している: {k}（{n}回）"
            for k, n in Counter(order).items() if n > 1]


def _check_container_frags(expected, texts, kind):
    """容器ごとの消費方式照合。(検査した断片数, 容器に無かった断片)。

    残余は容器ごとには見ない（帰属不明の断片や変換器の固定構文が節に残るため。
    無印の追加は全体照合の残余で見る）。移動は元の容器の欠けとして出る。
    """
    total, missing = 0, []
    for key, frags in expected.items():
        if not frags:
            continue
        total += len(frags)
        visible, _ = split_md(texts.get(key, ""), kind)
        missing += [f"{key}: {m[:60]}" for m in match(frags, visible, False)[0]]
    return total, missing


def _rel_target(z, part, rid):
    rel = _part_rels(z, part).get(rid)
    return rel[1] if rel and not rel[2] and rel[1] in z.namelist() else None


def _graphic_refs(z, part):
    """パーツ内のグラフ/SmartArt 参照 [(chart|diagram, パーツ)]。mc:Fallback は除く。"""
    out = []
    try:
        root = ET.fromstring(z.read(part))
    except Exception:
        return out
    for el in _walk_no_fb(root):
        if el.tag != A + "graphicData":
            continue
        uri = el.get("uri", "")
        if uri in (C.strip("{}"), CX.strip("{}")):
            ch = next((e for e in el.iter() if _ln(e) == "chart" and e.get(RELNS + "id")), None)
            tgt = _rel_target(z, part, ch.get(RELNS + "id")) if ch is not None else None
            if tgt:
                out.append(("chart", tgt))
        elif uri.endswith("/drawingml/2006/diagram"):
            rel_ids = next((e for e in el if _ln(e) == "relIds"), None)
            rid = next((v for k, v in (rel_ids.attrib if rel_ids is not None else {}).items()
                        if k.rsplit("}", 1)[-1] == "dm"), None)
            tgt = _rel_target(z, part, rid) if rid else None
            if tgt:
                out.append(("diagram", tgt))
    return out


_OLE_TAGS = {"docx": "{urn:schemas-microsoft-com:office:office}OLEObject",
             "pptx": P + "oleObj", "xlsx": S + "oleObject"}


def _ole_refs(z, part, kind):
    """パーツ内の OLE 参照先パーツ列（参照ごとに1件。mc:Fallback は除く）。"""
    try:
        root = ET.fromstring(z.read(part))
    except Exception:
        return []
    return [t for el in _walk_no_fb(root) if el.tag == _OLE_TAGS[kind]
            for t in [_rel_target(z, part, el.get(RELNS + "id"))] if t]


def _chart_books(z, part):
    try:
        root = ET.fromstring(z.read(part))
    except Exception:
        return []
    return [t for el in root.iter() if _ln(el) == "externalData"
            for t in [_rel_target(z, part, el.get(RELNS + "id"))] if t]


def _assign_graphics(frag_parts, hosts, expected, prefix):
    """グラフ/SmartArt 断片を最初の参照容器（無ければ孤児節）へ入れ、ブック参照を返す。

    hosts は [(容器, [(chart|diagram, パーツ)])] を変換器が出す順（本文→付随、
    シート順、表示順）で。同じパーツは1回だけ出る設計なので最初の参照が置き場所。
    定型名でない参照グラフの断片は全体照合の定義外だが、そのブック参照は数える。
    """
    where, charts = {}, {}
    for container, refs in hosts:
        for gkind, part in refs:
            where.setdefault(part, container)
            if gkind == "chart":
                charts[part] = where[part]
    for part, frags in frag_parts.items():
        expected.setdefault(where.get(part, _ORPHAN_GRAPHIC), []).extend(frags)
        if re.match(rf"{prefix}charts/chart\d+\.xml$", part):
            charts.setdefault(part, where.get(part, _ORPHAN_GRAPHIC))
    return charts


def _book_refs(z, ole, charts):
    """埋め込みブックの参照 [(パーツ, 容器)]。OLE は参照ごと、グラフはパーツごと。"""
    return ole + [(book, container) for part, container in sorted(charts.items())
                  for book in _chart_books(z, part)]


def _docx_containers(z, text):
    order, texts, spans = _sections(text, "docx")
    # コメントはアンカー直後に混ざる。出所コメントのブロックを抜いて1容器に集める
    # （次の出所コメントまでが1件。コメント画像の変換器行も同じブロックに入る）
    comments = []
    for key in list(texts):
        kept, cur = [], None
        for line in texts[key].split("\n"):
            if line.startswith("<!-- src:") and "word/comments.xml コメントid=" in line:
                cur = comments
            elif line.startswith("<!-- src:"):
                cur = None
            (cur if cur is not None else kept).append(line)
        texts[key] = "\n".join(kept)
    texts["コメント"] = "\n".join(comments)
    expected, hosts, ole = {}, [], []
    body = []
    _docx_paras(ET.fromstring(z.read("word/document.xml")), body)
    expected["本文"] = [t for t in body if t.strip()]
    hosts.append(("本文", _graphic_refs(z, "word/document.xml")))
    ole += [(p, "本文") for p in _ole_refs(z, "word/document.xml", "docx")]
    if "word/comments.xml" in z.namelist():
        frags = []
        _docx_paras(ET.fromstring(z.read("word/comments.xml")), frags)
        expected["コメント"] = [t for t in frags if t.strip()]
    for n in sorted(z.namelist()):
        if not re.match(r"word/(header|footer|footnotes|endnotes)\d*\.xml$", n):
            continue
        frags = []
        _docx_paras(ET.fromstring(z.read(n)), frags)
        key = f"付随パーツ: {n}"
        expected[key] = [t for t in frags if t.strip()]
        hosts.append((key, _graphic_refs(z, n)))
        ole += [(p, key) for p in _ole_refs(z, n, "docx")]
    charts = _assign_graphics(_embedded_frag_parts(z, "word/"), hosts, expected, "word/")
    unchecked = 0
    for n in z.namelist():   # comments1.xml 等は断片定義には入るが容器が無い
        if re.match(r"word/comments\d+\.xml$", n):
            frags = []
            _docx_paras(ET.fromstring(z.read(n)), frags)
            unchecked += len([t for t in frags if t.strip()])
    return {"expected": expected, "texts": texts, "spans": spans, "unchecked": unchecked,
            "book_refs": _book_refs(z, ole, charts),
            "structure": _duplicate_sections(order), "structure_checks": len(order)}


def _xlsx_containers(z, text, cells):
    order, texts, spans = _sections(text, "xlsx")
    sheets = _sheet_paths(z)
    # チャートシート等はシート節にならない（グラフは孤児節に出る）。容器はワークシートだけ。
    # 判定はパーツ名でなく rels の Type（定型外のパーツ名でもワークシートは容器になる）
    worksheets = [(n, part) for n, part, rtype in _sheet_entries(z) if rtype == "worksheet"]
    expected = {f"シート「{n}」": [] for n, _ in worksheets}
    hosts, ole, drawing_host = [], [], {}
    for name, part in worksheets:
        key, refs = f"シート「{name}」", []
        for _rid, (rtype, tgt, ext) in _part_rels(z, part).items():
            if rtype == "drawing" and not ext and tgt in z.namelist():
                drawing_host.setdefault(tgt, key)
                refs += _graphic_refs(z, tgt)
        hosts.append((key, refs))
        ole += [(p, key) for p in _ole_refs(z, part, "xlsx")]
    unchecked = 0
    names = sorted((n for n, _ in sheets), key=len, reverse=True)
    for key, val, kind in cells:
        if kind not in ("str", "aux") or key == "(chart/diagram)":
            continue   # 数値・数式はシート＋座標/件数の既存検査。グラフ等は下で帰属
        m = re.fullmatch(r"\(drawing (.+)\)", key)
        if m:
            host = drawing_host.get(m.group(1))
            if host is None:
                unchecked += 1   # シートから辿れない描画（全体照合では見る）
            else:
                expected[host].append(val)
            continue
        name = next((n for n in names if key.startswith(n + "!")), None)
        if name is None or f"シート「{name}」" not in expected:
            unchecked += 1
        else:
            expected[f"シート「{name}」"].append(val)
    charts = _assign_graphics(_embedded_frag_parts(z, "xl/"), hosts, expected, "xl/")
    want = [f"シート「{n}」" for n, _ in worksheets]
    got = [k for k in order if k.startswith("シート「")]
    structure = _duplicate_sections([k for k in order if not k.startswith("シート「")])
    if got != want:
        structure.append(f"シート見出しがブックのシート順と違う: MD={got} 元={want}")
    return {"expected": expected, "texts": texts, "spans": spans, "unchecked": unchecked,
            "book_refs": _book_refs(z, ole, charts), "structure": structure,
            "structure_checks": len(want) + len(order)}


def _pptx_slides(z):
    """[(表示順, スライドパーツ, ノートパーツ or None)]。presentation.xml が正。"""
    try:
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        rels = _part_rels(z, "ppt/presentation.xml")
        lst = pres.find(P + "sldIdLst")
        parts = [rels[sid.get(RELNS + "id")][1] for sid in lst
                 if sid.get(RELNS + "id") in rels]
    except Exception:
        return []
    out = []
    for i, part in enumerate(parts, 1):
        if part not in z.namelist():
            continue
        notes = next((tgt for rtype, tgt, ext in _part_rels(z, part).values()
                      if rtype == "notesSlide" and not ext and tgt in z.namelist()), None)
        out.append((i, part, notes))
    return out


def _pptx_containers(z, text):
    order, texts, spans = _sections(text, "pptx")
    slides = _pptx_slides(z)
    expected, hosts, ole, seen_notes = {}, [], [], set()
    for i, part, notes in slides:
        key = f"スライド{i}"
        body, _sep, note_text = texts.get(key, "").partition("### 〔スピーカーノート〕")
        texts[key], texts[f"{key}ノート"] = body, note_text
        expected[key] = _a_paras(ET.fromstring(z.read(part)))
        if notes and notes not in seen_notes:
            seen_notes.add(notes)
            expected[f"{key}ノート"] = _a_paras(ET.fromstring(z.read(notes)),
                                                 skip_ph=_NOTES_SKIP_PH)
        hosts.append((key, _graphic_refs(z, part)))
        ole += [(p, key) for p in _ole_refs(z, part, "pptx")]
    expected["スライドマスタ・レイアウトの文字"] = _pptx_master_frags(z)
    unchecked = 0
    shown = {p for _, p, _ in slides}
    for n in z.namelist():   # 表示順の外のスライド・辿れないノートは全体照合だけ
        if re.match(r"ppt/slides/slide\d+\.xml$", n) and n not in shown:
            unchecked += len(_a_paras(ET.fromstring(z.read(n))))
        elif re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n) and n not in seen_notes:
            unchecked += len(_a_paras(ET.fromstring(z.read(n)), skip_ph=_NOTES_SKIP_PH))
    charts = _assign_graphics(_embedded_frag_parts(z, "ppt/"), hosts, expected, "ppt/")
    want = [f"スライド{i}" for i, _, _ in slides]
    got = [k for k in order if re.fullmatch(r"スライド\d+", k)]
    structure = _duplicate_sections([k for k in order if not re.fullmatch(r"スライド\d+", k)])
    if slides and got != want:
        structure.append(f"スライド見出しが表示順 1..{len(slides)} と違う: MD={got}")
    return {"expected": expected, "texts": texts, "spans": spans, "unchecked": unchecked,
            "book_refs": _book_refs(z, ole, charts), "structure": structure,
            "structure_checks": len(want) + len(order), "slides": slides}


# ------------------------------------------------------------ 状態の検査（最小限）と埋め込み
# 断片の有無だけでは、隠し文字が無印で本文化しても、赤字が消えても欠落0になる
# （2026-12-12 ブラインド検証）。B で足した状態を独立に数えて変換器行・タグと
# 突き合わせる。置き場所は容器（パーツ・スライド・シート＋座標）までで、
# 容器内の正確な段落までは見ていない（docs/container-checks-2026-12-12.md）。
MAX_EMBED_DEPTH = 3
MAX_EMBED_PART_BYTES = 32 * 1024 * 1024
MAX_EMBED_UNCOMPRESSED = 256 * 1024 * 1024
MAX_EMBED_ENTRIES = 10000
_EMBED_START = re.compile(r'^<!-- embedded-xlsx part=("(?:[^"\\]|\\.)*") depth=(\d+) -->$')


def _walk_no_fb(el):
    if el.tag == MC + "Fallback":
        return
    yield el
    for ch in el:
        yield from _walk_no_fb(ch)


def _notes(text, label):
    return [l for l in text.split("\n") if l.startswith(f"> 【変換器】{label}")]


def _own_elements(el):
    """段落自身の要素。テキストボックス内（別段落として数える）と Fallback は除く。"""
    if el.tag in (MC + "Fallback", W + "txbxContent"):
        return
    yield el
    for ch in el:
        yield from _own_elements(ch)


def _docx_state(z, texts):
    """隠し/白文字・フィールド・入れ子表の注記を、パーツの容器ごとに件数で見る。

    容器内の正確な段落までは見ない。フィールドは命令文字列の件数（同じ命令が
    複数あるとき片方の削除も落ちる。命令の無い部分注記や変換器行の追加は対象外）。
    """
    total, missing = 0, []
    for n in sorted(z.namelist()):
        if not re.match(r"word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$", n):
            continue
        key = {"word/document.xml": "本文", "word/comments.xml": "コメント"}.get(
            n, f"付随パーツ: {n}")
        text = texts.get(key, "")
        root = ET.fromstring(z.read(n))
        hidden, white, instrs = [], [], []
        def count_nested(el, in_tc=False):
            c = 1 if el.tag == W + "tbl" and in_tc else 0
            return c + sum(count_nested(x, in_tc or el.tag == W + "tc") for x in el
                           if x.tag != MC + "Fallback")
        nested = count_nested(root)
        for el in _walk_no_fb(root):
            if el.tag != W + "r":
                continue
            t = "".join((e.text or "") if e.tag == W + "t" else ("\t" if e.tag == W + "tab" else "\n")
                        for e in el.iter() if e.tag in (W + "t", W + "tab", W + "br"))
            rpr = el.find(W + "rPr")
            if not t.strip() or rpr is None:
                continue
            def on(tag):
                e = rpr.find(W + tag)
                return e is not None and e.get(W + "val") not in ("0", "false", "off")
            if on("vanish") or on("webHidden"):
                hidden.append(t)
            c = rpr.find(W + "color")
            if c is not None and (c.get(W + "val") or "").upper() == "FFFFFF":
                white.append(t)
        # フィールドの命令（段落自身だけ。テキストボックス内はその段落で数え、
        # 外側段落と二重にしない。変換器の注記も段落単位）
        for p in _walk_no_fb(root):
            if p.tag != W + "p":
                continue
            cur = ""
            for e in _own_elements(p):
                if e.tag == W + "fldSimple" and (e.get(W + "instr") or "").strip():
                    instrs.append(e.get(W + "instr").strip())
                elif e.tag == W + "instrText":
                    cur += e.text or ""
                elif e.tag == W + "fldChar" and e.get(W + "fldCharType") in ("separate", "end") and cur.strip():
                    instrs.append(cur.strip()); cur = ""
            if cur.strip():
                instrs.append(cur.strip())
        total += len(hidden) + len(white) + len(instrs) + (1 if nested else 0)
        for label, runs in (("隠し文字:", hidden), ("白文字:", white)):
            notes = _notes(text, label)
            if len(notes) != len(runs):
                missing.append(f"{key} {label} 注記{len(notes)}件/元{len(runs)}件")
            for t in runs:
                if not any(f"「{t.replace(chr(10), '<br>')}」" in x for x in notes):
                    missing.append(f"{key} {label} {t[:40]}")
        fnotes = _notes(text, "フィールド:")
        for instr, want in Counter(instrs).items():
            got = sum(f"命令=「{instr}」" in x for x in fnotes)
            missing += [f"{key} フィールド命令 {instr[:40]}（注記{got}件/元{want}件）"] * max(0, want - got)
        if nested and len(_notes(text, "入れ子表:")) != nested:
            missing.append(f"{key} 入れ子表 注記{len(_notes(text, '入れ子表:'))}件/元{nested}件")
    return total, missing


def _xlsx_state(z, text):
    """文字色の状態注記。セル全体（既定と違う値ありセル）と部分文字色の run。

    rgb は色まで、theme/indexed/auto 等はタグ・注記の有無まで（RRGGBB への解決は
    変換器の近似で、ここで同じ計算を複製しても独立した確認にならないため）。
    セル区間は行末まで見る（先頭600字で切ると長い赤字セルのタグが区間外になり、
    変換直後でも欠けに数えた。2026-12-12 独立検証）。値の ``|`` は変換器が
    エスケープして逃がすので、次セルの `` | 座標=`` とは衝突しない。
    """
    st = ET.fromstring(z.read("xl/styles.xml")) if "xl/styles.xml" in z.namelist() else None
    fonts = list(st.find(S + "fonts")) if st is not None and st.find(S + "fonts") is not None else []
    xfs = list(st.find(S + "cellXfs")) if st is not None and st.find(S + "cellXfs") is not None else []
    def color_of(xf):
        if xf is None or not fonts:
            return None
        fid = xf.get("fontId", "0")
        c = fonts[int(fid)].find(S + "color") if fid.isdigit() and int(fid) < len(fonts) else None
        return tuple(sorted(c.attrib.items())) if c is not None else None
    def want_of(attrs):
        rgb = dict(attrs).get("rgb", "")
        return "文字色" + (rgb[2:].upper() if len(rgb) == 8 else rgb.upper())
    def rich_runs(runs):
        out = []
        for r in runs:
            c = r.find(f"{S}rPr/{S}color")
            t = "".join(x.text or "" for x in r.findall(S + "t"))
            if c is not None and t:
                out.append((t, tuple(sorted(c.attrib.items()))))
        return out
    base = color_of(xfs[0]) if xfs else None
    sst, total, missing = _shared(z), 0, []
    sst_runs = [rich_runs(si.findall(S + "r"))
                for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(S + "si")] \
        if "xl/sharedStrings.xml" in z.namelist() else []
    raw = COMMENT_RE.sub("", text)
    for name, sp in _sheet_paths(z):
        section = _sheet_section(raw, name)
        for c in ET.fromstring(z.read(sp)).iter(S + "c"):
            v, t, coord = c.find(S + "v"), c.get("t"), c.get("r")
            has = c.find(S + "f") is not None or (v is not None and (v.text or "") != "") \
                or (t == "inlineStr" and "".join(x.text or "" for x in c.iter(S + "t")))
            if t == "s" and v is not None and (v.text or "").isdigit() and not sst[int(v.text)]:
                has = c.find(S + "f") is not None
            if not has:
                continue
            s = c.get("s")
            col = color_of(xfs[int(s)]) if s is not None and s.isdigit() and int(s) < len(xfs) else None
            if col and col != base:
                total += 1
                m = re.search(rf"(?:^|: | \| ){coord}(?:\([A-Z0-9:]+結合\))?=", section, re.M)
                seg = section[section.find(coord, m.start()):].split("\n")[0] if m else ""
                seg = re.split(r" \| [A-Z]{1,3}\d+(?:\([A-Z0-9:]+結合\))?=", seg)[0]
                if want_of(col) not in seg:
                    missing.append(f"{name}!{coord} {want_of(col)}")
            runs = []
            if t == "s" and v is not None and (v.text or "").isdigit() and int(v.text) < len(sst_runs):
                runs = sst_runs[int(v.text)]
            elif t == "inlineStr" and c.find(S + "is") is not None:
                runs = rich_runs(c.find(S + "is").findall(S + "r"))
            if runs:
                notes = [l for l in section.split("\n")
                         if l.startswith(f"> 【変換器】部分文字色 {coord}: ")]
                line = notes[0] if notes else ""
                for run_text, attrs in runs:
                    total += 1
                    shown = re.sub(r"\r\n|[\r\n\v\f\x1c-\x1e\x85\u2028\u2029]", "<br>", run_text)
                    needle = f"「{shown}」={want_of(attrs)}"
                    if needle not in line:
                        missing.append(f"{name}!{coord} 部分文字色「{run_text[:40]}」")
                    else:   # 同じ run が複数あるとき、1件の注記で全部を賄わない
                        line = line.replace(needle, "", 1)
    return total, missing

def _pptx_state(z, ctx):
    """a:fld の注記をスライドごとに (type, 保存された結果) の件数で見る。

    図形idまでは見ない。ノート・マスタの a:fld は変換器が注記しないため対象外。
    変換器行の追加注入は従来どおり見えない（注記の欠け・書き換えだけを落とす）。
    """
    total, missing = 0, []
    for i, part, _notes_part in ctx["slides"]:
        key = f"スライド{i}"
        needles = []
        for e in _walk_no_fb(ET.fromstring(z.read(part))):
            if e.tag != A + "fld":
                continue
            t = e.find(A + "t")
            shown = _PDF_LINE_BREAKS.sub("<br>", (t.text or "") if t is not None else "")
            needles.append(f"a:fld type={e.get('type') or '指定なし'} 結果=「{shown}」")
        total += len(needles)
        notes = _notes(ctx["texts"].get(key, ""), "フィールド:")
        for needle, want in Counter(needles).items():
            got = sum(needle in x for x in notes)
            missing += [f"{key} {needle[:60]}（注記{got}件/元{want}件）"] * max(0, want - got)
    return total, missing


def _split_embedded(text):
    """(埋め込みブロックを除いた本文, [(パーツ, 深さ, ブロック本文, 本文での行位置)])。

    最上位のブロックだけ。行位置はブロックを除いた本文で、どの容器の参照かを
    見るために残す。位置はブロックの直前の行（直後の行にすると、ブロックを
    次の節の見出しの直前へ移した改竄が次の節のものとして通る。
    2026-12-12 独立検証で実証）。
    """
    main, blocks, cur, depth = [], [], None, 0
    for line in text.split("\n"):
        m = _EMBED_START.match(line)
        if cur is None and m:
            cur, depth = [json.loads(m.group(1)), int(m.group(2)), [], max(0, len(main) - 1)], 1
            continue
        if cur is not None:
            if m:
                depth += 1
            elif line == "<!-- /embedded-xlsx -->":
                depth -= 1
                if depth == 0:
                    blocks.append((cur[0], cur[1], "\n".join(cur[2]), cur[3])); cur = None
                    continue
            cur[2].append(line)
            continue
        main.append(line)
    if cur is not None:   # 閉じていないブロックは本文に残し、残余として現れる
        main += cur[2]
    return "\n".join(main), blocks


def _book_state(z, part):
    """埋め込みブックの状態: "ok"（展開されるはず）/ "broken" / "too_large" / None。

    上限は変換器と同じ値を目次で独立に見る（パーツの大きさは中身を読む前に。
    展開後合計・パーツ数は xl/workbook.xml を持つ zip だけ。変換器と同じ線引き）。
    zip で xl/workbook.xml があっても、こちらが xlsx として抽出できないもの
    （rels・シートが無い、XML が壊れている等）は broken: 変換器も展開できず
    理由つきで未展開と書く設計なので、欠落ではなくその注記（か、変換器だけが
    読めた場合のブロック）を要求する。逆に、こちらが読めるブックを変換器が
    展開できなければ不備のままにする（MD の「変換に失敗」という自己申告で
    合格にしない。変換器側の不具合として出る）。
    """
    import io
    if part not in z.namelist():
        return None
    if z.getinfo(part).file_size > MAX_EMBED_PART_BYTES:
        return "too_large"
    data = z.read(part)
    if not zipfile.is_zipfile(io.BytesIO(data)):
        return None
    with zipfile.ZipFile(io.BytesIO(data)) as inner:
        if "xl/workbook.xml" not in inner.namelist():
            return None
        if sum(i.file_size for i in inner.infolist()) > MAX_EMBED_UNCOMPRESSED \
                or len(inner.infolist()) > MAX_EMBED_ENTRIES:
            return "too_large"
    try:
        extract_xlsx(io.BytesIO(data))
        _xlsx_state(zipfile.ZipFile(io.BytesIO(data)), "")
    except Exception:
        return "broken"
    return "ok"


def _check_embedded(z, blocks, ctx, depth=0, chain=(), main_text="", md_dir=None):
    """埋め込み xlsx の照合。内側の中身に加え、参照回数と容器を見る。

    参照は OLE（参照ごと）＋グラフの externalData（グラフパーツごと）＋
    参照から辿れない候補パーツ（孤児節に1件）。展開できるブックはブロックの
    件数と容器の多重集合が参照と一致すること、上限超過・深さ上限・循環は
    参照ごとの未展開注記、壊れたブックはブロックか注記のどちらかを要求する
    （docs/container-checks-2026-12-12.md）。参照の定義は変換器と同じ作者の
    定義で、定型外の配置（コメント内の OLE 等）は孤児として数える。
    """
    import hashlib
    import io
    out = {"total": 0, "missing": [], "residue": "", "state_total": 0, "state_missing": [],
           "n": 0, "img_total": 0, "img_missing": [], "container_total": 0,
           "container_missing": [], "container_unchecked": 0}
    refs = ctx["book_refs"]
    candidates = {p for p in z.namelist() if p.lower().endswith(".xlsx") or "/embeddings/" in p}
    note_lines = [(i, l) for i, l in enumerate(main_text.split("\n"))
                  if l.startswith("> 【変換器】") and "未展開: " in l]
    expected_parts = set()
    for part in sorted(candidates | {p for p, _ in refs}):
        state = _book_state(z, part)
        if state is None:
            continue
        expected = [c for p, c in refs if p == part] or \
            ([_ORPHAN_BOOK] if part in candidates else [])
        if not expected:
            continue
        expected_parts.add(part)
        out["container_total"] += len(expected)
        cycle = state != "too_large" and hashlib.sha256(z.read(part)).hexdigest() in chain
        got_blocks = [_container_at(ctx["spans"], b[3]) for b in blocks if b[0] == part]
        got_notes = [_container_at(ctx["spans"], i) for i, l in note_lines
                     if f"未展開: {part}（" in l]
        if state == "ok" and depth < MAX_EMBED_DEPTH and not cycle:
            got, what = got_blocks, "展開ブロック"
        elif state == "broken" and depth < MAX_EMBED_DEPTH and not cycle:
            got, what = got_blocks + got_notes, "展開ブロックか未展開注記"
        else:   # 上限超過・深さ上限・循環
            got, what = got_notes, "未展開注記"
        if Counter(got) != Counter(expected):
            out["container_missing"].append(
                f"埋め込みブック {part} の{what}が参照と違う: MD={sorted(got)} 参照={sorted(expected)}")
        # 反対の形の注入も落とす（展開できるブックへの偽の未展開注記、上限超過・
        # 深さ上限・循環のブックへの展開ブロック。2026-12-12 独立検証）
        if state == "ok" and depth < MAX_EMBED_DEPTH and not cycle and got_notes:
            out["container_missing"].append(f"展開できる埋め込みブック {part} に未展開注記がある")
        elif what == "未展開注記" and got_blocks:
            out["container_missing"].append(f"未展開のはずの埋め込みブック {part} に展開ブロックがある")
    for part, declared, body, _pos in blocks:
        if part not in z.namelist():
            out["missing"].append(f"元に無い埋め込みブロック {part}")
            continue
        if part not in expected_parts:
            out["container_missing"].append(f"参照の無い埋め込みブロック {part}")
        if declared != depth + 1:
            out["container_missing"].append(
                f"埋め込みブロック {part} の深さ申告 {declared} が実際の深さ {depth + 1} と違う")
        if z.getinfo(part).file_size > MAX_EMBED_PART_BYTES:   # 目次で止める（読んでから判定しない）
            out["missing"].append(f"上限超過パーツの埋め込みブロック {part}")
            continue
        data = z.read(part)
        inner_main, inner_blocks = _split_embedded(body)
        try:
            inner = _check_xlsx_text(io.BytesIO(data), inner_main, md_dir)
            iz = zipfile.ZipFile(io.BytesIO(data))
        except Exception as ex:
            out["missing"].append(f"埋め込みブロックを xlsx として照合できない {part}（{type(ex).__name__}）")
            continue
        out["n"] += 1
        for k in ("total", "state_total", "img_total", "container_total", "container_unchecked"):
            out[k] += inner[k]
        out["residue"] += inner["residue"]
        for k in ("missing", "state_missing", "img_missing", "container_missing"):
            out[k] += [f"{part}: {x}" for x in inner[k]]
        with iz:
            sub = _check_embedded(iz, inner_blocks, inner["ctx"], depth + 1,
                                  chain + (hashlib.sha256(data).hexdigest(),),
                                  inner_main, md_dir)
        for k in ("total", "state_total", "img_total", "container_total",
                  "container_unchecked", "n"):
            out[k] += sub[k]
        out["residue"] += sub["residue"]
        for k in ("missing", "state_missing", "img_missing", "container_missing"):
            out[k] += sub[k]
    return out


def _check_xlsx_text(src, text, md_dir=None):
    """xlsx 1件（埋め込みブロック除去済み）の照合。埋め込みブックにも同じ定義を使う。"""
    cells = extract_xlsx(src)
    if hasattr(src, "seek"):
        src.seek(0)
    z = zipfile.ZipFile(src)
    frags = [v for _, v, k in cells]
    visible, _ = split_md(text, "xlsx")
    strs = [v for _, v, k in cells if k in ("str", "aux")]
    ordered_strs = [v for key, v, k in cells if k == "str" and not key.endswith("(comment)")]
    nums = [v for _, v, k in cells if k == "num"]
    missing, _, residue = match(strs + nums, visible, False)
    num_set = Counter(nums)
    missing = [m for m in missing if m not in num_set or m in strs]
    raw = COMMENT_RE.sub("", text)
    names = sorted((n for n, _ in _sheet_paths(z)), key=len, reverse=True)
    def sheet_of(key):
        return next((n for n in names if key.startswith(n + "!")), key.split("!")[0])
    # 数式はシートごとの件数まで見る（同じ数式の片方削除も落ちる）。座標までは
    # 見ない: 数式タグはエスケープされておらず、| や } を含む数式でセル区間の
    # 分割が壊れるため（docs/container-checks-2026-12-12.md）
    formulas = {}
    for key, v, k in cells:
        if k == "formula":
            formulas.setdefault((sheet_of(key), v), []).append(key)
        elif k == "num" and not _num_present(_sheet_section(raw, sheet_of(key)),
                                              key[len(sheet_of(key)) + 1:], v):
            missing.append(f"{key}={v}")
    for (name, v), keys in formulas.items():
        # 行単位表現の行だけ数える（変換器行に同じ文字列を足して件数を補う改竄を
        # 通さない。2026-12-12 独立検証）
        rows = "\n".join(l for l in _sheet_section(raw, name).split("\n") if XLSX_ROW.match(l))
        got = rows.count(f"数式 {v}; ")
        missing += [f"{keys[0]}{v}（数式タグ{got}件/元{len(keys)}件）"] * max(0, len(keys) - got)
    st_total, st_missing = _xlsx_state(z, text)
    img = _check_office_images(z, "xlsx", text, md_dir)
    ctx = _xlsx_containers(z, text, cells)
    c_total, c_missing = _check_container_frags(ctx["expected"], ctx["texts"], "xlsx")
    return {"total": len(frags), "missing": missing, "residue": residue,
            "ordered": match(ordered_strs, visible, True)[1],
            "state_total": st_total, "state_missing": st_missing,
            "img_total": img[0], "img_missing": img[1], "img_info": img[2],
            "container_total": c_total + ctx["structure_checks"],
            "container_missing": ctx["structure"] + c_missing,
            "container_unchecked": ctx["unchecked"], "ctx": ctx}


def _hash_ok(src, text):
    """冒頭の sha256 が全長で元ファイルと一致するか（古いMD・別ファイルのMDを通さない）。"""
    import hashlib
    m = re.search(r"<!-- forge-md [^>]*sha256: ([0-9a-f]{16,64}) -->", text)
    return bool(m) and len(m.group(1)) == 64 \
        and m.group(1) == hashlib.sha256(Path(src).read_bytes()).hexdigest()


def check_one(src: Path, md: Path, revision_scan=None, pdf_reader=None):
    """資料1件の照合。docx に未確定の変更履歴があれば TrackedChangesError（MDは読まない）。

    revision_scan は main が MD の有無より先に行ったガード走査の使い回し（省略時はここで走査）。
    """
    kind = src.suffix.lower().lstrip(".")
    if kind == "pdf":
        if pdf_reader is None:
            pdf_reader = _pdf_reader(src)   # MD より先にパスワードで止める（古いMDを通さない）
        text = md.read_text(encoding="utf-8")
        r, n_notes = check_pdf(src, text, pdf_reader, md.parent)
        total = r.pop("fragments")
        return {"file": src.name, "kind": kind, "fragments": total,
                "matched": total - r["missing"], "missing": r["missing"],
                "coverage_pct": round(100.0 * (total - r["missing"]) / total, 2) if total else 100.0,
                "order_reversals": None, "converter_lines": n_notes,
                "residue_chars": r["residue_chars"], "residue_sample": r.get("residue_sample", ""),
                "missing_samples": r["missing_samples"], "numbered_paragraphs": 0,
                "label_misplaced": 0, "track_revisions_setting": None,
                "source_hash_ok": _hash_ok(src, text), "embedded_workbooks": 0,
                "state_checks": 0, "state_missing": 0, "state_missing_samples": [],
                "image_checks": r["image_checks"], "image_missing": r["image_missing"],
                "image_missing_samples": r["image_missing_samples"], "image_info": r["image_info"],
                "container_checks": r["container_checks"],
                "container_missing": len(r["container_missing"]),
                "container_missing_samples": r["container_missing"][:10],
                "container_unchecked": r["container_unchecked"],
                "pdf_format": r["pdf_format"], "_numbered": []}
    if kind == "docx":
        if revision_scan is None:
            revision_scan = docx_revisions.ensure_no_tracked_changes(src)
        elif revision_scan.total:
            raise docx_revisions.TrackedChangesError(revision_scan)
    text = md.read_text(encoding="utf-8")
    hash_ok = _hash_ok(src, text)
    text, blocks = _split_embedded(text)   # 埋め込みは内側を別に照合（本文の残余に混ぜない）
    numbered, misplaced = [], 0
    if kind == "docx":
        text, numbered, misplaced = strip_declared_labels(text)
    visible, n_notes = split_md(text, kind)
    ordered_n, st_total, st_missing = None, 0, []
    z = zipfile.ZipFile(src)
    if kind == "docx":
        body, extras = extract_docx(src)
        frags = body + extras
        total = len(frags)
        missing, _, residue = match(frags, visible, False)
        _, ordered_n, _ = match(body, visible, True)
        ctx = _docx_containers(z, text)
        st_total, st_missing = _docx_state(z, ctx["texts"])
        img_total, img_missing, img_info = _check_office_images(z, kind, text, md.parent)
        c_total, c_missing = _check_container_frags(ctx["expected"], ctx["texts"], kind)
        c_total += ctx["structure_checks"]; c_missing = ctx["structure"] + c_missing
        c_unchecked = ctx["unchecked"]
    elif kind == "xlsx":
        r = _check_xlsx_text(src, text, md.parent)
        total, missing, residue, ordered_n = r["total"], r["missing"], r["residue"], r["ordered"]
        st_total, st_missing = r["state_total"], r["state_missing"]
        img_total, img_missing, img_info = r["img_total"], r["img_missing"], r["img_info"]
        c_total, c_missing, c_unchecked, ctx = (r["container_total"], r["container_missing"],
                                                r["container_unchecked"], r["ctx"])
    elif kind == "pptx":
        frags = extract_pptx(src)
        total = len(frags)
        missing, _, residue = match(frags, visible, False)
        ctx = _pptx_containers(z, text)
        st_total, st_missing = _pptx_state(z, ctx)
        img_total, img_missing, img_info = _check_office_images(z, kind, text, md.parent)
        c_total, c_missing = _check_container_frags(ctx["expected"], ctx["texts"], kind)
        c_total += ctx["structure_checks"]; c_missing = ctx["structure"] + c_missing
        c_unchecked = ctx["unchecked"]
    else:
        return None
    e = _check_embedded(z, blocks, ctx, main_text=text, md_dir=md.parent)
    total += e["total"]; missing += e["missing"]; residue += e["residue"]
    st_total += e["state_total"]; st_missing += e["state_missing"]
    img_total += e["img_total"]; img_missing += e["img_missing"]
    c_total += e["container_total"]; c_missing += e["container_missing"]
    c_unchecked += e["container_unchecked"]
    return {
        "file": src.name, "kind": kind, "fragments": total, "matched": total - len(missing),
        "missing": len(missing), "coverage_pct": round(100.0 * (total - len(missing)) / total, 2) if total else 100.0,
        "order_reversals": ordered_n, "converter_lines": n_notes,
        "residue_chars": len(residue), "residue_sample": residue[:80],
        "missing_samples": [x[:60] for x in missing[:10]],
        "numbered_paragraphs": len(numbered), "label_misplaced": misplaced,
        "track_revisions_setting": revision_scan.track_revisions if kind == "docx" else None,
        "source_hash_ok": hash_ok, "embedded_workbooks": e["n"],
        "state_checks": st_total, "state_missing": len(st_missing),
        "state_missing_samples": [x[:80] for x in st_missing[:10]],
        "image_checks": img_total, "image_missing": len(img_missing),
        "image_missing_samples": [x[:120] for x in img_missing[:10]], "image_info": img_info,
        "container_checks": c_total, "container_missing": len(c_missing),
        "container_missing_samples": [x[:120] for x in c_missing[:10]],
        "container_unchecked": c_unchecked,
        "pdf_format": None, "_numbered": numbered,
    }


def _sheet_section(raw: str, sheet: str) -> str:
    """MDからシート見出し『〔シート: 名前〕』以降〜次の構造見出しまでを返す。

    座標はシートごとに重複するため。次のシートでなく次の構造見出しで止めるのは、
    最後のシートの後ろの孤児・画像節までそのシートとして数えないため。
    """
    head = f"## 〔シート: {sheet}〕"
    i = raw.find(head)
    if i < 0:
        return ""
    j = raw.find("\n## 〔", i + len(head))
    return raw[i:j if j >= 0 else len(raw)]


def _num_present(raw: str, coord: str, v: str) -> bool:
    # セル構文の位置だけを見る（数式中の『AM20=13』や『AJ13=""』をセルと誤認しない。実物で発生）
    m = re.search(rf"(?m)(?:^- 行\d+(?: \[非表示行\])?: | \| ){coord}(?:\([A-Z0-9:]+結合\))?=([^|\n]*)", raw)
    if not m:
        return False
    seg = m.group(0)
    try:
        want = float(v)
    except ValueError:
        return v in seg
    nums = [float(x) for x in re.findall(r"-?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?", seg.split("=", 1)[1].replace(",", ""))]
    tag = re.search(r"元値=(-?[\d.eE+-]+)", seg)
    if tag:
        nums.append(float(tag.group(1)))
    return any(abs(n - want) < 1e-9 * max(1.0, abs(want)) for n in nums)


# ------------------------------------------------------------ PDF照合（--pdf。Office の描画照合。pdf 形式は pdftotext との参考照合）
# LibreOffice でレンダリングした描画文字を第二の正解にする（DESIGN.md「PDF照合」）。
# soffice / pdftotext が無ければスキップし理由を結果に書く（黙って合格にしない）。合否(終了コード)には使わない。
PDF_TIMEOUT_SEC = 180
PDF_EXAMPLES = 10
NUM_START_CHARS = 8      # 採番照合で見る段落冒頭の文字数（空白除去後）
PDF_ONLY_MIN_CHARS = 2   # これより短いPDF行は副指標に数えない（ページ番号の断片等のノイズ）
_WS = re.compile(r"\s+")


def _ws(s):
    return _WS.sub("", s)


def pdf_tools():
    """(soffice, pdftotext) のパス。無い方は None。"""
    import shutil
    return (shutil.which("soffice") or shutil.which("libreoffice")), shutil.which("pdftotext")


def render_pdf_text(src, timeout=PDF_TIMEOUT_SEC):
    """(PDFのテキスト or None, スキップ/失敗理由)。一時ディレクトリで変換し、後片付けする。"""
    import subprocess
    import tempfile
    soffice, pdftotext = pdf_tools()
    lacking = [n for n, p in (("soffice", soffice), ("pdftotext", pdftotext)) if not p]
    if lacking:
        return None, f"{'、'.join(lacking)} が見つからないためスキップ（LibreOffice と poppler-utils のある環境で --pdf を再実行）"
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        # 起動中のLibreOfficeやプロファイルのロックで変換が黙って空振りするのを避けるため、専用プロファイルを使う
        cmd = [soffice, f"-env:UserInstallation={(tmp / 'profile').as_uri()}", "--headless", "--norestore",
               "--convert-to", "pdf", "--outdir", str(tmp), str(src.resolve())]
        try:
            so = subprocess.run(cmd, capture_output=True, timeout=timeout, check=False)
        except subprocess.TimeoutExpired:
            return None, f"soffice が {timeout} 秒でタイムアウト"
        pdf = tmp / (src.stem + ".pdf")
        if not pdf.exists():
            tail = (so.stderr or so.stdout).decode("utf-8", "replace").strip()[-300:]
            return None, f"soffice がPDFを出力しなかった (rc={so.returncode}): {tail}"
        try:
            r = subprocess.run([pdftotext, "-layout", "-enc", "UTF-8", str(pdf), "-"],
                               capture_output=True, timeout=timeout, check=False)
        except subprocess.TimeoutExpired:
            return None, f"pdftotext が {timeout} 秒でタイムアウト"
        if r.returncode != 0:
            return None, f"pdftotext が失敗 (rc={r.returncode}): {r.stderr.decode('utf-8', 'replace')[:200]}"
        return r.stdout.decode("utf-8", "replace"), ""


def pdf_compare(pdf_text, numbered, md_text):
    """PDFの描画文字とMDの突き合わせ（純関数）。

    主指標: 採番つき段落ごとに「ラベル + 段落冒頭」が PDF の同じ行（空白除去後）にあるか。
    副指標: PDFの行（空白除去後）のうち、MD全体（HTMLコメントを除く。空白・<br> 除去）に無いものの量と例。
    """
    pdf_lines = [_ws(l) for l in pdf_text.splitlines()]
    pdf_lines = [l for l in pdf_lines if l]
    hits, misses = 0, []
    for label, start in numbered:
        key = _ws(label) + _ws(start)[:NUM_START_CHARS]
        # ラベルだけの段落（本文なし）は部分一致だと他所の "1." 等に当たるので、行全体の一致を求める
        found = any(key == l for l in pdf_lines) if not _ws(start) else any(key in l for l in pdf_lines)
        if key and found:
            hits += 1
        else:
            misses.append({"label": label, "start": start[:30]})
    md_flat = _ws(COMMENT_RE.sub("", md_text).replace("<br>", "").replace("\\|", "|"))
    only = [l for l in pdf_lines if len(l) >= PDF_ONLY_MIN_CHARS and l not in md_flat]
    n = len(numbered)
    return {
        "status": "ok",
        "numbering": {"checked": n, "matched": hits,
                      "match_pct": round(100.0 * hits / n, 2) if n else None,
                      "mismatch_examples": misses[:PDF_EXAMPLES]},
        "pdf_only": {"pdf_lines": len(pdf_lines), "lines_not_in_md": len(only),
                     "chars_not_in_md": sum(len(l) for l in only),
                     "examples": [l[:60] for l in only[:PDF_EXAMPLES]]},
    }


def poppler_compare(src, md_path, timeout=PDF_TIMEOUT_SEC):
    """pdf 形式の --pdf: pdftotext（第三の抽出器）との文字多重集合の差。参考値で合否に使わない。

    クリッピング・ページ外・不可視文字の扱いが抽出器で違うため、差が出ること自体は
    変換器の誤りではない（実物では pdftotext の方が少ない例があった）。
    """
    import subprocess
    _, pdftotext = pdf_tools()
    if not pdftotext:
        return {"status": "skipped", "reason": "pdftotext が見つからないためスキップ（poppler のある環境で --pdf を再実行）"}
    try:
        r = subprocess.run([pdftotext, "-enc", "UTF-8", str(src), "-"],
                           capture_output=True, timeout=timeout, check=False)
    except subprocess.TimeoutExpired:
        return {"status": "skipped", "reason": f"pdftotext が {timeout} 秒でタイムアウト"}
    if r.returncode != 0:
        return {"status": "skipped", "reason": f"pdftotext が失敗 (rc={r.returncode}): {r.stderr.decode('utf-8', 'replace')[:200]}"}
    pop = r.stdout.decode("utf-8", "replace").split("\f")
    md_pages = _pdf_md_pages(md_path.read_text(encoding="utf-8"))
    only_pop = only_md = 0
    diff_pages = []
    for i in sorted(set(md_pages) | set(range(1, len(pop) + 1))):
        a = _pdf_chars(pop[i - 1] if i - 1 < len(pop) else "")
        b = _pdf_chars(md_pages.get(i, ""))
        if a - b or b - a:
            diff_pages.append(i)
        only_pop += sum((a - b).values())
        only_md += sum((b - a).values())
    return {"status": "ok", "poppler": {"chars_only_in_pdftotext": only_pop,
                                        "chars_only_in_md": only_md, "diff_pages": diff_pages[:20],
                                        "note": "参考値。クリッピング等の扱いの差を含み、合否には使わない"}}


def pdf_check(src, md_path, numbered, timeout=PDF_TIMEOUT_SEC):
    if src.suffix.lower() == ".pdf":   # pdf 形式を LibreOffice で描画し直さない
        return poppler_compare(src, md_path, timeout)
    text, reason = render_pdf_text(src, timeout)
    if text is None:
        return {"status": "skipped", "reason": reason}
    return pdf_compare(text, numbered, md_path.read_text(encoding="utf-8"))


def _print_pdf(r, examples=False):
    pdf = r.get("pdf", {})
    if pdf.get("status") == "skipped":
        print(f"    PDF照合: スキップ — {pdf['reason']}")
    elif pdf.get("status") == "ok" and "poppler" in pdf:
        q = pdf["poppler"]
        print(f"    pdftotext照合（参考値）: pdftotextのみ {q['chars_only_in_pdftotext']}字 / "
              f"MDのみ {q['chars_only_in_md']}字 / 差のあるページ {q['diff_pages']}")
    elif pdf.get("status") == "ok":
        nb, po = pdf["numbering"], pdf["pdf_only"]
        rate = "対象なし" if nb["checked"] == 0 else f"{nb['matched']}/{nb['checked']} ({nb['match_pct']}%)"
        print(f"    PDF照合: 採番一致 {rate} / PDFにありMDに無い行 {po['lines_not_in_md']}/{po['pdf_lines']}"
              f" ({po['chars_not_in_md']}字, 参考値)")
        for m in nb["mismatch_examples"]:
            print(f"      採番不一致: {m['label']!r} + {m['start']!r}")
        if examples:   # 副指標は行分割ノイズが支配的。例は _fidelity.json に常にある
            for e in po["examples"]:
                print(f"      PDFのみ: {e}")


def main(argv=None, prog=None) -> int:
    """変換器と同じ範囲（forge_tree.scan）を照合する。既定でサブフォルダまで再帰。

    対象外・画像（転記内容は対象外、元画像コピーは検査）・MDの無い資料・読めない資料は黙って飛ばさず表示する。
    1件の失敗で残りを落とさない。終了コード: 0=欠落・余分・失敗なし /
    1=欠落・余分・MDなし・未確定の変更履歴・読めない資料のいずれかあり / 2=使い方・入力の誤り。
    """
    ap = argparse.ArgumentParser(prog=prog, description="元資料を独立に走査して、忠実MDの欠落・余分を数える（pdf はページ単位の文字多重集合）")
    ap.add_argument("--src", type=Path, default=ROOT / "sample", help="入力フォルダまたは単一ファイル")
    ap.add_argument("--md", type=Path, default=ROOT / "md", help="変換結果のフォルダ（構造を保った出力）")
    ap.add_argument("--no-recursive", action="store_true", help="直下のみ（変換時と同じ指定にすること）")
    ap.add_argument("--json", type=Path, default=None)
    ap.add_argument("--pdf", action="store_true",
                    help="Office 資料は soffice+pdftotext の描画文字と照合。pdf 形式は pdftotext との差を参考値で出す")
    ap.add_argument("--pdf-timeout", type=int, default=PDF_TIMEOUT_SEC)
    ap.add_argument("--pdf-examples", action="store_true",
                    help="副指標「PDFにありMDに無い行」の例も標準出力に出す（既定は件数のみ。例は _fidelity.json）")
    args = ap.parse_args(argv)
    if not args.src.exists():
        print(f"エラー: 入力がありません: {args.src}", file=sys.stderr)
        return 2
    entries = forge_tree.scan(args.src, args.md, recursive=not args.no_recursive)
    collisions = forge_tree.output_collisions(entries)
    results, problems, rc = [], [], 0
    convert_failed = {}
    try:   # MDが無い理由を「変換MDがありません」へ劣化させない（合否には使わず表示だけ）
        rep = json.loads((args.md / "_convert-report.json").read_text(encoding="utf-8"))
        convert_failed = {f["file"]: f.get("error", "") for f in rep.get("failed", [])}
    except Exception:
        pass
    targets = [e for e in entries if e.kind == "supported" and e.ext != ".png"]
    for i, e in enumerate(targets, 1):
        print(f"[{i}/{len(targets)}] 検証中: {e.rel}", file=sys.stderr, flush=True)
        md = args.md / (e.rel + ".md")
        if e.rel in collisions:
            problems.append({"file": e.rel, "status": "collision",
                             "error": "出力パスが衝突します: " + ", ".join(collisions[e.rel])})
            rc = 1
            continue
        revision_scan = None
        if e.ext == ".docx":
            try:   # MDの有無より先にガード（古いMDの欠落0も、MDなしの理由不明も防ぐ）
                revision_scan = docx_revisions.scan_docx(e.path)
            except Exception as ex:
                problems.append({"file": e.rel, "status": "error", "error": forge_tree.describe_error(ex)})
                rc = 1
                continue
            if revision_scan.total:
                stale = md.exists()
                problems.append({"file": e.rel, "status": "tracked_changes",
                                 "error": revision_scan.message()
                                 + ("既存の出力MDがありますが検証していません（使わないこと）。" if stale else ""),
                                 "tracked_changes": revision_scan.as_dict(),
                                 "stale_output_present": stale})
                rc = 1
                continue
        pdf_reader = None
        if e.ext == ".pdf":
            try:   # MDの有無より先にパスワードで止める（古いMDの欠落0も、MDなしの理由不明も防ぐ）
                pdf_reader = _pdf_reader(e.path)
            except (PdfPasswordError, PdfLimitError, PdfNoPagesError) as ex:
                status = {PdfPasswordError: "password_protected", PdfLimitError: "limit_exceeded",
                          PdfNoPagesError: "no_pages"}[type(ex)]
                problems.append({"file": e.rel, "status": status, "error": str(ex),
                                 "stale_output_present": md.exists()})
                rc = 1
                continue
            except Exception as ex:   # 壊れた PDF。古いMDが残っていても今回の結果ではない
                problems.append({"file": e.rel, "status": "error", "error": forge_tree.describe_error(ex),
                                 "stale_output_present": md.exists()})
                rc = 1
                continue
        if not md.exists():
            problems.append({"file": e.rel, "status": "missing_md",
                             "error": (f"変換に失敗しているため変換MDがありません。変換時の理由: {convert_failed[e.rel]}"
                                       if convert_failed.get(e.rel) else
                                       f"変換MDがありません: {md}（変換が未実行か、失敗記録が無い。convert を実行して _convert-report.json を確認）")})
            rc = 1
            continue
        try:
            r = check_one(e.path, md, revision_scan, pdf_reader)
        except PdfNoTextError as ex:
            problems.append({"file": e.rel, "status": "no_text_layer", "error": str(ex)})
            rc = 1
            continue
        except Exception as ex:   # 壊れた資料1件で残りの検証を落とさない
            problems.append({"file": e.rel, "status": "error", "error": forge_tree.describe_error(ex)})
            rc = 1
            continue
        r["file"] = e.rel
        numbered = r.pop("_numbered")
        r["pdf"] = pdf_check(e.path, md, numbered, args.pdf_timeout) if args.pdf else {"status": "not_requested"}
        results.append(r)
        if r["missing"] or r["residue_chars"] or r["label_misplaced"] or r.get("state_missing") \
                or r.get("image_missing") or r.get("container_missing") \
                or not r.get("source_hash_ok", True) or (r.get("pdf_format") or {}).get("aux_missing"):
            rc = 1
    # 列は空白区切り必須（固定幅だけだと6桁超の数字が隣列と連結して読める）。
    # 順序逆転が対象外（pptx/pdf）の None は英語のまま出さない
    print("資料 | 断片 | 一致 | 欠落 | 率% | 順序逆転 | 変換器行 | 余分字 | 採番", flush=True)
    for r in results:
        rev = "対象外" if r["order_reversals"] is None else r["order_reversals"]
        print(f"{r['file']} | {r['fragments']} | {r['matched']} | {r['missing']} | {r['coverage_pct']} | "
              f"{rev} | {r['converter_lines']} | {r['residue_chars']} | {r['numbered_paragraphs']}", flush=True)
        for m in r["missing_samples"]:
            print(f"    欠落: {m}")
        if r["residue_chars"]:
            print(f"    余分(原文・構文に由来しない)文字: {r['residue_sample']!r}")
        if (r.get("pdf_format") or {}).get("aux_missing"):
            print(f"    補助テキストの欠落: {r['pdf_format']['aux_missing']}/{r['pdf_format']['aux_fragments']}件 "
                  f"{r['pdf_format']['aux_missing_samples']}")
        if (r.get("pdf_format") or {}).get("unmapped_in_md"):
            print(f"    対応付けられない文字（U+FFFD）: {r['pdf_format']['unmapped_in_md']}字")
        if r.get("state_missing"):
            print(f"    状態注記の欠け: {r['state_missing']}/{r['state_checks']}件 {r['state_missing_samples']}")
        if r.get("image_missing"):
            print(f"    画像の不備: {r['image_missing']}件（検査{r['image_checks']}） {r['image_missing_samples']}")
        if r.get("container_missing"):
            print(f"    容器の不備: {r['container_missing']}件（検査{r['container_checks']}・"
                  f"帰属不明{r['container_unchecked']}） {r['container_missing_samples']}")
        if not r.get("source_hash_ok", True):
            print("    冒頭 sha256 が全長でない、または元ファイルと一致しない（古いMDの疑い）")
        if r["label_misplaced"]:
            print(f"    申告位置に無い採番ラベル: {r['label_misplaced']}")
        if r.get("track_revisions_setting"):
            print(f"    警告: {docx_revisions.TRACK_REVISIONS_WARNING}")
        _print_pdf(r, args.pdf_examples)
    sys.stdout.flush()   # stderr の失敗文が表の行の途中に割り込まないように
    for p_ in problems:
        print(f"検証できなかった資料: {p_['file']}: {p_['error']}", file=sys.stderr, flush=True)
    # 単独PNG: 転記の正しさは見られないが、正本と元画像コピーの実体は見る（変換器1.7）
    import hashlib
    png_checks = []
    for e in [x for x in entries if x.kind == "supported" and x.ext == ".png"]:
        parent = e.rel.rsplit("/", 1)[0] + "/" if "/" in e.rel else ""
        copy = args.md / (parent + f"media/{e.path.name}/{e.path.name}")
        digest = hashlib.sha256(e.path.read_bytes()).hexdigest()
        defects = []
        if e.rel in collisions:
            defects.append("出力パスが衝突します: " + ", ".join(collisions[e.rel]))
        md = args.md / (e.rel + ".md")
        if not md.is_file():
            defects.append("変換MDがありません")
        elif f"sha256: {digest}" not in md.read_text(encoding="utf-8", errors="replace"):
            defects.append("冒頭 sha256 が元ファイルと一致しない（古いMDの疑い）")
        if not copy.is_file():
            defects.append(f"元画像のコピーがありません: {parent}media/{e.path.name}/{e.path.name}"
                           "（変換器1.6以前の出力なら再変換）")
        elif hashlib.sha256(copy.read_bytes()).hexdigest() != digest:
            defects.append("元画像のコピーのハッシュが元ファイルと一致しない")
        png_checks.append({"file": e.rel, "status": "png_copy", "image_checks": 2,
                           "image_missing": len(defects), "image_missing_samples": defects,
                           "transcript_verified": False})
        if defects:
            rc = 1
            print(f"画像の不備: {e.rel}: " + "／".join(defects), file=sys.stderr, flush=True)
    if png_checks:
        print(f"画像 {len(png_checks)}件は元画像コピーのハッシュだけ検証（転記の正しさは対象外）: "
              + ", ".join(x["file"] for x in png_checks))
    forge_tree.print_skipped(entries)
    print("pptxの読み順の正しさは検証できない。pdf の断片はページ単位の文字多重集合で、読み順・座標は保証しない。")
    print("画像は配置・参照の件数と抽出実体・転記の有無だけを見る（画像内の文字と転記の正しさは対象外）。")
    print("採番ラベルは出所コメントの申告どおりの位置にあるものを余分字から除いている（採番の正しさは --pdf で確認）。")
    if not args.pdf:
        print("PDF照合は未実行（--pdf で実行。soffice と pdftotext が必要）。")
    out = args.json or (args.md / "_fidelity.json")
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "w", encoding="utf-8", newline="\n") as f:   # WindowsでもLF
        f.write(json.dumps(results + problems + png_checks, ensure_ascii=False, indent=2))
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
