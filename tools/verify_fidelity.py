#!/usr/bin/env python3
"""忠実度検証: 元資料から独立に抽出した全テキスト断片が、生成MDに含まれるかを突き合わせる。

独立性: forge/ のコードは一切 import しない。元資料は zip 内の XML を標準ライブラリ
(zipfile + xml.etree) だけで直接走査して断片を作る（変換器は lxml / 別ロジック）。
ただし「何を断片と数えるか」の定義は私(作者)が両方に持つため完全な独立ではない。

出力（資料ごと）:
  断片数 / 一致 / 欠落 / カバレッジ% / 順序逆転(docx・xlsx本文のみ) /
  変換器が足した行数(『> 【変換器】』行と『〔…〕』見出し) /
  原文にもMD構文にも由来しない残余文字数（= 無印の余分な追加の疑い）
検証できないこと:
  読み順の正しさ(pptx)、意味の保存、画像の転記、図形間の関係(矢印の向き等)の正しさ。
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
ROOT = Path(__file__).resolve().parent.parent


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


def extract_docx(path):
    z = zipfile.ZipFile(path)
    body = []
    _docx_paras(ET.fromstring(z.read("word/document.xml")), body)
    extras = []
    for n in z.namelist():
        if re.match(r"word/(header|footer|footnotes|endnotes|comments)\d*\.xml$", n):
            _docx_paras(ET.fromstring(z.read(n)), extras)
    return [t for t in body if t.strip()], [t for t in extras if t.strip()]


def _shared(z):
    out = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(S + "si"):
            # ふりがな(rPh)内の t は表示文字ではないので除く: si/t と si/r/t だけ
            parts = [t for t in si.findall(S + "t")] + [t for r in si.findall(S + "r") for t in r.findall(S + "t")]
            out.append("".join(t.text or "" for t in parts))
    return out


def _sheet_paths(z):
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    tgt = {r.get("Id"): r.get("Target") for r in rels}
    out = []
    for sh in wb.iter(S + "sheet"):
        t = tgt[sh.get(RELNS + "id")]
        out.append((sh.get("name"), "xl/" + t.lstrip("/").replace("xl/", "", 1)))
    return out


def extract_xlsx(path):
    """[(座標つきキー, 値文字列, 種別)]。種別: str / num。コメントも断片に含める。"""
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
        rels_p = sp.replace("worksheets/", "worksheets/_rels/") + ".rels"
        if rels_p in z.namelist():
            for r in ET.fromstring(z.read(rels_p)):
                if r.get("Type", "").endswith("/comments"):
                    tg = r.get("Target")
                    cp = tg.lstrip("/") if tg.startswith("/") else "xl/" + tg.replace("../", "")
                    for cm in ET.fromstring(z.read(cp)).iter(S + "comment"):
                        txt = "".join(x.text or "" for x in cm.iter(S + "t"))
                        frags.append((f"{name}!{cm.get('ref')}(comment)", txt, "str"))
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
    for n in sorted((n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)), key=num):
        frags += _a_paras(ET.fromstring(z.read(n)))
    for n in sorted((n for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)), key=num):
        frags += _a_paras(ET.fromstring(z.read(n)), skip_ph=("sldImg", "sldNum", "hdr", "dt", "ftr"))
    for n in names:  # SmartArt: 変換器は未対応。欠落として表面化させる
        if re.match(r"ppt/diagrams/data\d+\.xml$", n):
            frags += _a_paras(ET.fromstring(z.read(n)))
    return frags


# ------------------------------------------------------------ MD 側
NOTE_RE = re.compile(r"^> 【変換器】.*$", re.M)
STRUCT_RE = re.compile(r"^#{1,6} 〔.*〕\s*$", re.M)
COMMENT_RE = re.compile(r"<!--.*?-->", re.S)
XLSX_ROW = re.compile(r"^- 行\d+(?: \[非表示行\])?: ", re.M)
XLSX_COORD = re.compile(r"(?:^|(?<=\| ))[A-Z]{1,3}\d+(?:\([A-Z0-9:]+結合\))?=", re.M)
XLSX_TAG = re.compile(r" \{(?:[^{}]*)\}")
SYNTAX_CHARS = set("|-#>*:=,()[]{}\\ ")


def split_md(text, kind):
    """(可視本文, 変換器行数)。コメントと変換器文言を除く。"""
    no_comment = COMMENT_RE.sub("", text)
    n_notes = len(NOTE_RE.findall(no_comment)) + len(STRUCT_RE.findall(no_comment))
    visible = STRUCT_RE.sub("", NOTE_RE.sub("", no_comment))
    if kind == "xlsx":
        def keep_comment(m):
            c = re.search(r"コメント\([^)]*\): (.*?)(?:;|$)", m.group(0)[2:-1])
            return " " + c.group(1) if c else ""
        visible = XLSX_ROW.sub("", visible)
        visible = XLSX_COORD.sub("", visible)
        visible = XLSX_TAG.sub(keep_comment, visible)
        visible = re.sub(r"\d{4}-\d\d-\d\d(?:T\d\d:\d\d:\d\d)?", "", visible)  # 日付セルのISO表記（元値は座標つき確認で検証）
    return visible, n_notes


def norm(s: str) -> str:
    """空白（改行以外）を除き、<br> は改行にする。行境界は残す（別セル・別段落をまたぐ偶然一致を防ぐ）。"""
    s = s.replace("<br>", "\n").replace("\\|", "|").replace("\\\\", "\\")
    s = re.sub(r"[^\S\n]+", "", s.replace("\r", ""))
    return re.sub(r"\n+", "\n", s)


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
        i = remaining.find(nf)
        if i < 0:
            missing.append(f)
        else:
            remaining = remaining[:i] + "\0" + remaining[i + len(nf):]
    residue = "".join(ch for ch in remaining if ch not in "\0\n" and ch not in SYNTAX_CHARS)
    return missing, reversed_n, residue


def check_one(src: Path, md: Path):
    kind = src.suffix.lower().lstrip(".")
    text = md.read_text(encoding="utf-8")
    visible, n_notes = split_md(text, kind)
    ordered_n = None
    if kind == "docx":
        body, extras = extract_docx(src)
        frags = body + extras
        missing, _, residue = match(frags, visible, False)
        _, ordered_n, _ = match(body, visible, True)
    elif kind == "xlsx":
        cells = extract_xlsx(src)
        frags = [v for _, v, k in cells]
        strs = [v for _, v, k in cells if k == "str"]
        ordered_strs = [v for key, v, k in cells if k == "str" and not key.endswith("(comment)")]
        nums = [v for _, v, k in cells if k == "num"]
        missing, _, residue = match(strs + nums, visible, False)
        num_set = Counter(nums)   # 数値の欠落判定は下の座標つき確認が正。ここでは残余計算のため消費するだけ
        missing = [m for m in missing if m not in num_set or m in strs]
        # 数値は表記ゆれ(8 / 8.0 / 日付の元値)があるため、座標つき `X=値` と元値タグで確認する
        raw = COMMENT_RE.sub("", text)
        miss_n = 0
        for key, v, k in cells:
            if k == "formula":
                if f"数式 {v}" not in _sheet_section(raw, key.split("!")[0]):
                    missing.append(f"{key}{v}")
                continue
            if k != "num":
                continue
            coord = key.split("!")[1]
            if not _num_present(_sheet_section(raw, key.split("!")[0]), coord, v):
                miss_n += 1
                missing.append(f"{key}={v}")
        ordered_n = match(ordered_strs, visible, True)[1]
    elif kind == "pptx":
        frags = extract_pptx(src)
        missing, _, residue = match(frags, visible, False)
    else:
        return None
    total = len(frags)
    return {
        "file": src.name, "kind": kind, "fragments": total, "matched": total - len(missing),
        "missing": len(missing), "coverage_pct": round(100.0 * (total - len(missing)) / total, 2) if total else 100.0,
        "order_reversals": ordered_n, "converter_lines": n_notes,
        "residue_chars": len(residue), "residue_sample": residue[:80],
        "missing_samples": [m[:60] for m in missing[:10]],
    }


def _sheet_section(raw: str, sheet: str) -> str:
    """MDからシート見出し『〔シート: 名前〕』以降〜次のシート見出しまでを返す（座標はシートごとに重複するため）。"""
    head = f"## 〔シート: {sheet}〕"
    i = raw.find(head)
    if i < 0:
        return ""
    j = raw.find("## 〔シート:", i + len(head))
    return raw[i:j if j >= 0 else len(raw)]


def _num_present(raw: str, coord: str, v: str) -> bool:
    m = re.search(rf"(?<![A-Z0-9]){coord}(?:\([A-Z0-9:]+結合\))?=([^|\n]*)", raw)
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


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", type=Path, default=ROOT / "sample")
    ap.add_argument("--md", type=Path, default=ROOT / "md")
    ap.add_argument("--json", type=Path, default=None)
    args = ap.parse_args()
    results, rc = [], 0
    for s in sorted(args.src.iterdir()):
        if s.suffix.lower() not in (".docx", ".xlsx", ".pptx"):
            continue
        md = args.md / (s.name + ".md")
        if not md.exists():
            print(f"MISSING MD: {md}", file=sys.stderr)
            rc = 1
            continue
        r = check_one(s, md)
        results.append(r)
        if r["missing"] or r["residue_chars"]:
            rc = 1
    print(f"{'資料':<28}{'断片':>6}{'一致':>6}{'欠落':>5}{'率%':>8}{'順序逆転':>8}{'変換器行':>8}{'余分字':>7}")
    for r in results:
        print(f"{r['file']:<28}{r['fragments']:>6}{r['matched']:>6}{r['missing']:>5}{r['coverage_pct']:>8}"
              f"{str(r['order_reversals']):>8}{r['converter_lines']:>8}{r['residue_chars']:>7}")
        for m in r["missing_samples"]:
            print(f"    欠落: {m}")
        if r["residue_chars"]:
            print(f"    余分(原文・構文に由来しない)文字: {r['residue_sample']!r}")
    print("画像(.png)は転記のため対象外。pptxの読み順の正しさは検証できない。")
    out = args.json or (args.md / "_fidelity.json")
    out.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    return rc


if __name__ == "__main__":
    raise SystemExit(main())
