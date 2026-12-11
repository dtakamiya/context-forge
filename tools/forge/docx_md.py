"""docx -> 忠実MD。本文を文書順に、見出し階層・段落・表・ヘッダ/フッタ・脚注・コメントを保持する。"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from lxml import etree

from .markup import cell_text, front_matter, md_table, note, src, struct_heading

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS = {"w": W, "mc": MC}


def _q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _in(el, tag: str) -> bool:
    return any(a.tag == tag for a in el.iterancestors())


def _own_text(p) -> str:
    """段落自身のテキスト。テキストボックス内・mc:Fallback 内の文字は含めない。"""
    skip = (_q("txbxContent"), f"{{{MC}}}Fallback")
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
    fb = f"{{{MC}}}Fallback"
    return [p for p in el.iter(_q("p")) if not any(a.tag == fb for a in p.iterancestors())]


def _textboxes(p):
    return [tb for tb in p.iter(_q("txbxContent"))
            if not any(a.tag == f"{{{MC}}}Fallback" for a in tb.iterancestors())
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


def _is_list(p, styles: dict) -> bool:
    ppr = p.find(_q("pPr"))
    if ppr is None:
        return False
    st = ppr.find(_q("pStyle"))
    name = styles.get(st.get(_q("val")), "") if st is not None else ""
    return ppr.find(_q("numPr")) is not None or name.lower().startswith(("list", "リスト"))


def _table_rows(tbl) -> tuple[list[list[str]], list[str]]:
    rows, merges = [], []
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
            paras = [_own_text(p) for p in _paras(tc)]
            row.append(cell_text("\n".join(t for t in paras if t != "") if any(paras) else ""))
            if span > 1:
                merges.append(f"行{ri}列{ci}: 横{span}セル結合")
                row += [""] * (span - 1)
            if vm == "restart":
                merges.append(f"行{ri}列{ci}: 縦結合の開始")
            elif vm == "continue":
                merges.append(f"行{ri}列{ci}: 縦結合の続き（空）")
        rows.append(row)
    return rows, merges


def _blocks(parent):
    """本文直下の段落・表。コンテンツコントロール(w:sdt: 目次・表紙等)の中身も文書順に展開する。"""
    for el in parent:
        if el.tag == _q("sdt"):
            content = el.find(_q("sdtContent"))
            if content is not None:
                yield from _blocks(content)
        else:
            yield el


def convert(path: Path) -> str:
    z = zipfile.ZipFile(path)
    styles = _style_names(z)
    body = etree.fromstring(z.read("word/document.xml")).find(_q("body"))
    out = front_matter(path, "docx")
    n_p = n_t = 0
    for el in _blocks(body):
        if el.tag == _q("p"):
            text = _own_text(el)
            boxes = _textboxes(el)
            if text.strip():
                n_p += 1
                out.append(src(path.name, f"段落{n_p}"))
                lvl = _heading_level(el, styles)
                if lvl:
                    out.append(f"{'#' * min(lvl, 6)} {text.strip()}")
                elif _is_list(el, styles):
                    out.append(f"- {text.strip()}")
                else:
                    out.append(text.strip())
                out.append("")
            for k, tb in enumerate(boxes, 1):
                out.append(src(path.name, f"段落{n_p}内のテキストボックス{k}"))
                out.append(note("テキストボックス内の文字（本文の流れとは別の図形）"))
                for q in _paras(tb):
                    t = _own_text(q).strip()
                    if t:
                        out.append(f"> {t}")
                out.append("")
        elif el.tag == _q("tbl"):
            n_t += 1
            rows, merges = _table_rows(el)
            out.append(src(path.name, f"表{n_t}"))
            out += md_table(rows)
            if merges:
                out.append(note("結合セル: " + "; ".join(merges)))
            out.append("")
    out += _extras(z, path.name)
    return "\n".join(out).rstrip() + "\n"


def _extras(z: zipfile.ZipFile, fname: str) -> list[str]:
    out = []
    parts = [n for n in sorted(z.namelist())
             if re.match(r"word/(header|footer|footnotes|endnotes|comments)\d*\.xml$", n)]
    for name in parts:
        root = etree.fromstring(z.read(name))
        texts = []
        for p in _paras(root):
            t = _own_text(p).strip()
            if t:
                texts.append(t)
        if not texts:
            continue
        out.append(struct_heading(f"付随パーツ: {name}"))
        for i, t in enumerate(texts, 1):
            out.append(src(fname, f"{name} 段落{i}"))
            out.append(t)
            out.append("")
    return out
