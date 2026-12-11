"""読みガイド (*.pptx.guide.md) の機械的部分: 雛形生成と図形id引用の検証。

正本は忠実MD＋スライド画像で、ガイドはエージェントが書く解釈（DESIGN.md 原則9）。
変換器はガイド本文を生成しない。ここが作るのは、スライドごとの機械的に分かる事実の
要約と、エージェント記入欄のプレースホルダだけ。両者は HTML コメントの区切りで
機械的に区別できる:

    <!-- forge:mechanical slide=1 --> ... <!-- /forge:mechanical -->
    <!-- forge:agent slide=1 --> ... <!-- /forge:agent -->

エージェントの各記述は `[スライド21 図形id=105]` の形で正本を引く。
検証はその引用が正本MDの出所コメントに実在するかだけを見る（解釈の正しさは測れない）。
手順は docs/reading-guide.md。
"""
from __future__ import annotations

import re
from pathlib import Path

from . import pptx_geom as g
from . import pptx_md
from . import pptx_media as media
from . import pptx_model as m
from .markup import one_line

CITATION = re.compile(r"\[スライド(\d+)\s+図形id=(\d+)\]")
_AGENT = re.compile(r"<!-- forge:agent slide=(\d+) -->(.*?)<!-- /forge:agent -->", re.S)


def guide_name(pptx_name: str) -> str:
    return pptx_name + ".guide.md"


def _slide_images(md_dir: Path, stem: str, n: int) -> dict:
    """生成済みスライド画像 {スライド番号: 相対パス}。枚数が食い違えば空（対応がずれるため）。"""
    d = md_dir / pptx_md.IMG_REL_DIR
    if not d.is_dir():
        return {}
    got = {}
    for q in d.glob(stem + "-*.png"):
        mt = re.fullmatch(re.escape(stem) + r"-(\d+)\.png", q.name)
        if mt:
            got[int(mt.group(1))] = f"{pptx_md.IMG_REL_DIR}/{q.name}"
    return got if len(got) == n and set(got) == set(range(1, n + 1)) else {}


def _hidden_facts(sl) -> list:
    out = []
    sw, sh = sl.size
    for s in sl.shapes:
        why = []
        if s.hidden:
            why.append("非表示(hidden)")
        if s.box and (s.box[0] >= sw or s.box[1] >= sh or s.box[0] + s.box[2] <= 0 or s.box[1] + s.box[3] <= 0):
            why.append("スライド領域の外")
        if "FFFFFF" in s.text_colors:
            why.append("文字色=FFFFFF（背景次第で見えない）")
        if why and (any(t.strip() for t in s.paragraphs) or s.kind == "pic"):
            out.append(f"{g.shape_label(s)}: {'、'.join(why)}")
    return out


def template(path: Path, md_dir: Path) -> str:
    slides = m.load(path)
    media_dir = md_dir / "media" / path.name
    med = media.collect(path, slides, media_dir if media_dir.is_dir() else None,
                        f"media/{path.name}/" if media_dir.is_dir() else "")
    by_shape = media.by_shape(med)
    imgs = _slide_images(md_dir, path.stem, len(slides))
    out = [f"# 読みガイド: {path.name}", "",
           "**これは解釈であって正本ではない。** 正本は忠実MD"
           f"（`{path.name}.md`）とスライド画像で、食い違ったら正本が勝つ。",
           "`forge:mechanical` の中は変換器が機械的に出した事実の要約、"
           "`forge:agent` の中はエージェントが書く読み（手順は docs/reading-guide.md）。",
           "エージェントの各記述には `[スライドN 図形id=X]` の引用を付ける。"
           "未接続の矢印は候補止まりで、接続していると断定しない。", ""]
    for sl in slides:
        lanes, _ = pptx_md.order(sl.shapes, sl.size[0])
        frames = frozenset(f.id for _, _, f, _ in lanes)
        byid = {s.id: s for s in sl.shapes}
        out += [f"## スライド {sl.index}", "", f"<!-- forge:mechanical slide={sl.index} -->",
                f"- 正本: `{path.name}.md` の「〔スライド {sl.index}〕」",
                "- スライド画像: " + (f"`{imgs[sl.index]}`" if sl.index in imgs
                                      else "未生成または枚数不一致（forge_md.py を soffice のある環境で実行）"),
                "- レーン: " + (" / ".join(one_line(n) for n, *_ in lanes) if lanes else
                                "幾何条件では検出なし（レーンや列の区切りが無いことの証明ではない）")]
        if sl.hidden:
            out.append("- 非表示スライド(show=0)")
        cxns = [s for s in sl.shapes if s.kind == "cxn"]
        conn = [s for s in cxns if s.begin_id is not None and s.end_id is not None]
        out.append(f"- コネクタ{len(cxns)}本（両端接続{len(conn)}本）")
        out += [f"  - {one_line(pptx_md.edge_text(s, byid))}" for s in cxns]
        ends, und = [], []
        for s in sl.shapes:
            if s.kind == "cxn" or (s.kind == "sp" and m.is_arrow_geom(s.prst)):
                e = g.open_endpoints(s, sl, frames)
                if e is None:
                    und.append(s)
                else:
                    ends += e
        if ends:
            out.append("- 接続情報の無い端点と候補（距離は事実。接続ではない）:")
            out += [f"  - {one_line(g.endpoint_text(e))}" for e in ends]
        if und:
            out.append("- 端点を計算していない矢印図形: "
                       + ", ".join(f"id={s.id}({s.prst})" for s in und))
        hid = _hidden_facts(sl)
        if hid:
            out.append("- 画像では見えない/見えにくいもの:")
            out += [f"  - {one_line(x)}" for x in hid]
        pics = [s for s in sl.shapes if s.kind == "pic"]
        if pics:
            out.append(f"- 画像{len(pics)}件:")
            for s in pics:
                out.append(f"  - id={s.id}" + (f" 代替テキスト={one_line(s.alt)}" if s.alt else "")
                           + "".join("; " + one_line(media.ref_text(role, md_))
                                     for role, md_ in by_shape.get((sl.index, s.id), [])))
        if sl.notes:
            out.append(f"- スピーカーノートあり（{len(sl.notes)}段落。正本参照）")
        out += ["<!-- /forge:mechanical -->", "", f"<!-- forge:agent slide={sl.index} -->",
                "<!-- 未記入: スライド画像と正本を読んで、読み順・区切り・矢印の読みを"
                " [スライドN 図形id=X] 引用つきで書く。断定できないものはそう書く -->",
                "<!-- /forge:agent -->", ""]
    return "\n".join(out).rstrip() + "\n"


def canonical_ids(md_text: str) -> set:
    """正本MDの出所コメントにある (スライド番号, 図形id)。レーン枠・見出しも含む。"""
    ids = {(int(a), int(b)) for a, b in
           re.findall(r"<!-- src:[^|]*\| スライド(\d+) \| 図形id=(\d+)", md_text)}
    for a, h, f in re.findall(r"<!-- src:[^|]*\| スライド(\d+) \| レーン見出し図形id=(\d+) 枠id=(\d+)", md_text):
        ids |= {(int(a), int(h)), (int(a), int(f))}
    return ids


def verify(guide_text: str, md_text: str) -> dict:
    """機械的下限だけ: エージェント欄の引用が正本に実在するか、引用の無い記述が無いか。

    引用漏れは箇条書きに限らず、エージェント欄の空でない全行（地の文・見出し・続き行も）を
    対象にする（手順は「1記述＝箇条書き1行＋引用」なので、引用の無い行は形の違反として落とす）。
    解釈の正しさ・読み順の妥当性は測れない。未記入のスライドは数えて返す（不合格にはしない）。
    グループの id は正本の出所コメントに無い（子図形の「グループ入れ子=」にだけ出る）ため
    引用できない。グループを指す記述は子図形を引く（docs/reading-guide.md）。
    """
    known = canonical_ids(md_text)
    bad, uncited, written, empty, cites = [], [], [], [], 0
    for num, body in _AGENT.findall(guide_text):
        body = re.sub(r"<!--.*?-->", "", body, flags=re.S)   # 雛形の案内コメント（複数行も）は記述ではない
        lines = [x.strip() for x in body.splitlines() if x.strip()]
        (written if lines else empty).append(int(num))
        for line in lines:
            found = CITATION.findall(line)
            cites += len(found)
            if not found:
                uncited.append(f"スライド{num}: {line[:60]}")
            for a, b in found:
                if (int(a), int(b)) not in known:
                    bad.append(f"[スライド{a} 図形id={b}]")
    return {"citations": cites, "unknown_ids": sorted(set(bad)), "uncited_lines": uncited,
            "uncited_bullets": uncited,   # 旧名（中身は地の文も含む全行）
            "slides_written": written, "slides_empty": empty,
            "ok": not bad and not uncited}
