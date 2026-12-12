"""読みガイド (*.pptx.guide.md) の機械的部分: 雛形生成と図形id引用の検証。

正本は忠実MD＋スライド画像で、ガイドはエージェントが書く解釈（DESIGN.md 原則9）。
変換器はガイド本文を生成しない。ここが作るのは、スライドごとの機械的に分かる事実の
要約と、幾何から絞った根拠つき候補（pptx_candidates.py。断定ではない）と、
エージェント記入欄のプレースホルダだけ。両者は HTML コメントの区切りで
機械的に区別できる:

    <!-- forge:mechanical slide=1 --> ... <!-- /forge:mechanical -->
    <!-- forge:agent slide=1 --> ... <!-- /forge:agent -->

エージェントの各記述は `[スライド21 図形id=105]` の形で正本を引く。
検証は引用の実在・形に加え、欄と正本スライドの1対1と機械的部分のハッシュを見る
（解釈の正しさは測れない）。
手順は docs/reading-guide.md。
"""
from __future__ import annotations

import hashlib
import re
from pathlib import Path

from . import pptx_candidates
from . import pptx_geom as g
from . import pptx_md
from . import pptx_media as media
from . import pptx_model as m
from .markup import one_line

CITATION = re.compile(r"\[スライド(\d+)\s+図形id=(\d+)\]")
_AGENT = re.compile(r"<!-- forge:agent slide=(\d+) -->(.*?)<!-- /forge:agent -->", re.S)
_MECHANICAL = re.compile(r"<!-- forge:mechanical slide=(\d+)(?: sha256=([0-9a-f]{64}))? -->\n(.*?)\n<!-- /forge:mechanical -->", re.S)
_COMMENT = re.compile(r"<!--.*?(?:-->|\Z)", re.S)
# エージェント欄で唯一許す HTML コメント。留保・判断不能も可視の箇条書き＋引用で書く
# （コメントに書くと読者にも検証器の引用検査にも見えない。2026-12-12 実走テストで実際に起きた）
PLACEHOLDER = ("<!-- 未記入: スライド画像と正本を読んで、読み順・区切り・矢印の読みを"
               " [スライドN 図形id=X] 引用つきで書く。断定できないものはそう書く -->")


def guide_name(pptx_name: str) -> str:
    return pptx_name + ".guide.md"


def _image_files(md_dir: Path, stem: str) -> dict:
    """実在するスライド画像ファイル {ファイル名の番号: 相対パス}。対応付けの可否は別に判定する。"""
    d = md_dir / pptx_md.IMG_REL_DIR
    if not d.is_dir():
        return {}
    got = {}
    for q in d.glob(stem + "-*.png"):
        mt = re.fullmatch(re.escape(stem) + r"-(\d+)\.png", q.name)
        if mt:
            got[int(mt.group(1))] = f"{pptx_md.IMG_REL_DIR}/{q.name}"
    return got


def _image_line(index: int, files: dict, slides: list) -> str:
    """スライド画像の1行。枚数・番号が合うときだけ対応付け、合わなければ実在を潰さずに出す。

    不一致を「未生成または枚数不一致」と潰すと、画像が実在しても無いものとして
    正本だけで書かれる（2026-12-12 実走テスト）。変換器は描画系の挙動を仮定して
    自動対応付けはしない。対応付けはエージェントが全ページ照合で行う
    （docs/reading-guide.md）ため、判断材料（枚数・非表示・実在ファイル）を出す。
    """
    if set(files) == set(range(1, len(slides) + 1)):
        return f"`{files[index]}`"
    if not files:
        return ("未生成（soffice と pdftoppm のある環境で "
                "`./context-forge convert --src <資料フォルダ> --out <出力フォルダ>` を実行）")
    hidden = [str(sl.index) for sl in slides if sl.hidden]
    return (f"対応付け中止（画像{len(files)}枚・スライド{len(slides)}枚で枚数または番号が合わない。"
            f"非表示スライド={','.join(hidden) if hidden else 'なし'}。実在ファイル: "
            + ", ".join(f"`{files[k]}`" for k in sorted(files))
            + "。変換器は自動対応付けしない。対応付けの手順は docs/reading-guide.md）")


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


def _frame_facts(sl) -> list:
    """表・グラフ・SmartArt・OLE 等のフレームの存在（id と種類）。中身は正本を見る。

    機械的部分に無いと、画像で見えても引用すべき id が分からず見落とされる
    （2026-12-12 実走テスト）。
    """
    out = []
    for s in sl.shapes:
        if s.kind == "table":
            kind = "表"
        elif s.kind == "ole":
            kind = "OLE埋め込みオブジェクト"
            if s.ole and s.ole.get("progId"):
                kind += f"（progId={s.ole['progId']}）"
        elif s.kind == "other-frame" and s.graphic:
            kind = {"chart": "グラフ", "diagram": "SmartArt"}.get(s.graphic[0], s.graphic[0])
            if s.graphic[1]:
                kind += f"（{s.graphic[1]}）"
        elif s.kind == "other-frame":
            kind = "表以外のフレーム（グラフ/SmartArt 参照を特定できない）"
        else:
            continue
        if s.hidden:
            kind += "。非表示(hidden)"
        out.append(f"id={s.id}: {kind}")
    return out


def template(path: Path, md_dir: Path) -> str:
    slides = m.load(path)
    media_dir = md_dir / "media" / path.name
    med = media.collect(path, slides, media_dir if media_dir.is_dir() else None,
                        f"media/{path.name}/" if media_dir.is_dir() else "")
    by_shape = media.by_shape(med)
    imgs = _image_files(md_dir, path.stem)
    out = [f"# 読みガイド: {path.name}", "",
           f"<!-- forge-guide source-sha256: {hashlib.sha256(path.read_bytes()).hexdigest()} -->",
           "**これは解釈であって正本ではない。** 正本は忠実MD"
           f"（`{path.name}.md`）とスライド画像で、食い違ったら正本が勝つ。",
           "`forge:mechanical` の中は変換器が機械的に出した事実の要約、"
           "`forge:agent` の中はエージェントが書く読み（手順は docs/reading-guide.md）。",
           "エージェントの各記述には `[スライドN 図形id=X]` の引用を付ける。"
           "未接続の矢印は候補止まりで、接続していると断定しない。"
           "留保・判断不能も可視の箇条書き＋引用で書き、エージェント欄に HTML コメントは書かない。",
           "機械的部分の「候補」は距離・重なり等の根拠つきで機械生成した手がかりであり、"
           "ラベルの割当・レーン所属等の断定ではない。候補をそのまま断定せず、画像と正本で確かめる。", ""]
    for sl in slides:
        lanes, _ = pptx_md.order(sl.shapes, sl.size[0])
        frames = frozenset(f.id for _, _, f, _ in lanes)
        byid = {s.id: s for s in sl.shapes}
        mech = [f"- 正本: `{path.name}.md` の「〔スライド {sl.index}〕」",
                "- スライド画像: " + _image_line(sl.index, imgs, slides),
                "- レーン: " + (" / ".join(one_line(n) for n, *_ in lanes) if lanes else
                                "幾何条件では検出なし（レーンや列の区切りが無いことの証明ではない）")]
        if sl.hidden:
            mech.append("- 非表示スライド(show=0)")
        cxns = [s for s in sl.shapes if s.kind == "cxn"]
        conn = [s for s in cxns if s.begin_id is not None and s.end_id is not None]
        mech.append(f"- コネクタ{len(cxns)}本（両端接続{len(conn)}本）")
        mech += [f"  - {one_line(pptx_md.edge_text(s, byid))}" for s in cxns]
        ends, und = [], []
        for s in sl.shapes:
            if s.kind == "cxn" or (s.kind == "sp" and m.is_arrow_geom(s.prst)):
                e = g.open_endpoints(s, sl, frames)
                if e is None:
                    und.append(s)
                else:
                    ends += e
        if ends:
            mech.append("- 接続情報の無い端点と候補（距離は事実。接続ではない）:")
            mech += [f"  - {one_line(g.endpoint_text(e))}" for e in ends]
        if und:
            mech.append("- 端点を計算していない矢印図形: "
                       + ", ".join(f"id={s.id}({s.prst})" for s in und))
        mech += [one_line(x) for x in pptx_candidates.candidate_lines(sl, lanes)]
        hid = _hidden_facts(sl)
        if hid:
            mech.append("- 画像では見えない/見えにくいもの:")
            mech += [f"  - {one_line(x)}" for x in hid]
        pics = [s for s in sl.shapes if s.kind == "pic"]
        if pics:
            mech.append(f"- 画像{len(pics)}件:")
            for s in pics:
                mech.append(f"  - id={s.id}" + (f" 代替テキスト={one_line(s.alt)}" if s.alt else "")
                           + "".join("; " + one_line(media.ref_text(role, md_))
                                     for role, md_ in by_shape.get((sl.index, s.id), [])))
        frame_facts = _frame_facts(sl)
        if frame_facts:
            mech.append(f"- フレーム{len(frame_facts)}件（表・グラフ・SmartArt・OLE等。中身は正本参照）:")
            mech += [f"  - {one_line(x)}" for x in frame_facts]
        if sl.notes:
            mech.append(f"- スピーカーノートあり（{len(sl.notes)}段落。正本参照）")
        digest = hashlib.sha256("\n".join(mech).encode("utf-8")).hexdigest()
        out += [f"## スライド {sl.index}", "",
                f"<!-- forge:mechanical slide={sl.index} sha256={digest} -->"] + mech + \
            ["<!-- /forge:mechanical -->", "", f"<!-- forge:agent slide={sl.index} -->",
             PLACEHOLDER, "<!-- /forge:agent -->", ""]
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
    雛形プレースホルダ以外の HTML コメント（閉じ忘れ含む）も不合格: 留保をコメントに
    書くと読者にも引用検査にも見えないため、可視の箇条書き＋引用で書かせる。
    欄のスライド番号と違うスライドの引用も不合格（id はスライド内でしか一意でなく、
    別スライドの実在 id でもこの欄の根拠にはならない）。
    解釈の正しさ・読み順の妥当性は測れない。未記入のスライドは数えて返す（不合格にはしない）。
    機械的部分と記入欄が正本のスライドと1対1でないガイド（欄の欠け・重複・余分）は
    不合格。機械的部分は雛形生成時の sha256 と照合する（印の無い旧ガイドは
    mechanical_unhashed に数えて報告だけ。ハッシュごと直す改変は検出できない。
    元資料からの再生成照合は、画像の実在など生成時の環境に依存するためしない）。
    グループの id は正本の出所コメントに無い（子図形の「グループ入れ子=」にだけ出る）ため
    引用できない。グループを指す記述は子図形を引く（docs/reading-guide.md）。
    """
    # 編集器が CRLF にしたガイドを構造不備にしない（ハッシュは LF の本文で取る）
    guide_text = guide_text.replace("\r\n", "\n").replace("\r", "\n")
    md_text = md_text.replace("\r\n", "\n").replace("\r", "\n")
    known = canonical_ids(md_text)
    bad, uncited, comments, wrong, written, empty, cites = [], [], [], [], [], [], 0
    for num, body in _AGENT.findall(guide_text):
        body = body.replace(PLACEHOLDER, "")
        for c in _COMMENT.findall(body):
            comments.append(f"スライド{num}: " + re.sub(r"\s+", " ", c).strip()[:80])
        body = _COMMENT.sub("", body)   # コメント内の引用は数えない（不合格として上に出す）
        lines = [x.strip() for x in body.splitlines() if x.strip()]
        (written if lines else empty).append(int(num))
        for line in lines:
            found = CITATION.findall(line)
            cites += len(found)
            if not found:
                uncited.append(f"スライド{num}: {line[:60]}")
            for a, b in found:
                if int(a) != int(num):
                    wrong.append(f"スライド{num}欄: [スライド{a} 図形id={b}]")
                if (int(a), int(b)) not in known:
                    bad.append(f"[スライド{a} 図形id={b}]")
    slides = [int(x) for x in re.findall(r"(?m)^## 〔スライド (\d+)〕$", md_text)]
    mech = _MECHANICAL.findall(guide_text)
    tampered = [int(n) for n, digest, body in mech if digest
                and hashlib.sha256(body.encode("utf-8")).hexdigest() != digest]
    unhashed = [int(n) for n, digest, _body in mech if not digest]
    structure = []
    if slides:
        for label, got in (("スライド見出し", [int(x) for x in
                                               re.findall(r"(?m)^## スライド (\d+)$", guide_text)]),
                           ("機械的部分", [int(n) for n, _, _ in mech]),
                           ("記入欄", [int(n) for n, _ in _AGENT.findall(guide_text)])):
            if got != slides:
                structure.append(f"{label}が正本のスライドと1対1でない: ガイド={got} 正本={slides}")
    gm = re.search(r"<!-- forge-guide source-sha256: ([0-9a-f]{64}) -->", guide_text)
    cm = re.search(r"<!-- forge-md [^|]*\| source: .*? \| type: [^|]*\| sha256: ([0-9a-f]{64}) -->", md_text)
    # 資料が変わった後のガイドは、引用idがたまたま残っていても古い解釈。不合格にして更新を促す
    # （変換器はガイドを消さず・直さない。印の無い旧雛形は版不明として報告だけ）
    version = ("unknown" if not gm or not cm else
               "current" if gm.group(1) == cm.group(1) else "stale")
    return {"citations": cites, "source_version": version, "unknown_ids": sorted(set(bad)), "uncited_lines": uncited,
            "uncited_bullets": uncited,   # 旧名（中身は地の文も含む全行）
            "html_comments": comments, "wrong_slide_citations": sorted(set(wrong)),
            "slides_written": written, "slides_empty": empty,
            "mechanical_tampered": tampered, "mechanical_unhashed": unhashed,
            "structure_problems": structure,
            "ok": not bad and not uncited and not comments and not wrong and not tampered
                  and not structure and version != "stale"}
