"""pptx -> 忠実MD。

読み順の方式（根拠）: PPTには「読み順」の正本が無い（XML順は作成順で、見た目と無関係）。
  1. スイムレーンを幾何で検出する: 幅がスライドの70%以上で文字の無い図形=レーン枠、
     その左端に接して高さがほぼ同じ文字つき図形=レーン見出し。
  2. レーンがあれば「レーン外（上から）→レーン上から順、各レーン内は左から右(同x帯は上から)」。
  3. レーンが無ければ「上から下の行バンド、各行内は左から右」。
  所属レーンは図形の中心点がレーン枠内にあるか、という位置の事実だけで決める。
  この順序は読みやすさのための近似であり、業務フローの意味上の順序ではない。
  フローの順序は接続矢印（接続事実）が正で、矢印が無い所は順序不明のまま残す。
"""
from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

from . import pptx_model as m
from .markup import cell_text, front_matter, md_table, note, src, struct_heading

NEAR_EMU = int(0.35 * m.EMU_IN)
OVERLAP_MIN = 0.2


def _center(b):
    return (b[0] + b[2] / 2.0, b[1] + b[3] / 2.0)


def _area(b):
    return max(b[2], 0) * max(b[3], 0)


def _inter(a, b):
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(w, 0) * max(h, 0)


def _has_text(s):
    return any(t.strip() for t in s.paragraphs) or bool(s.table)


def detect_lanes(shapes, slide_w):
    """[(レーン名, 枠box)] を上から順に返す。"""
    frames = [s for s in shapes if s.kind == "sp" and s.box and not _has_text(s)
              and s.box[2] >= 0.7 * slide_w and s.prst in ("rect", "")]
    lanes = []
    for f in sorted(frames, key=lambda s: s.box[1]):
        head = [s for s in shapes if s is not f and s.kind == "sp" and s.box and _has_text(s)
                and abs(s.box[0] - f.box[0]) <= 0.1 * m.EMU_IN
                and abs(s.box[3] - f.box[3]) <= 0.1 * m.EMU_IN
                and abs(s.box[1] - f.box[1]) <= 0.1 * m.EMU_IN]
        if head:
            lanes.append((" ".join(t for t in head[0].paragraphs if t).strip(), f.box, f, head[0]))
    return lanes


def lane_of(s, lanes):
    if not s.box:
        return None
    cx, cy = _center(s.box)
    for name, b, _, _ in lanes:
        if b[0] <= cx <= b[0] + b[2] and b[1] <= cy <= b[1] + b[3]:
            return name
    return None


def _band_sort(items):
    """上から下の行バンド、行内は左から右。バンドは先頭図形の高さの半分以内で同一行。"""
    out, cur, anchor = [], [], None
    for s in sorted(items, key=lambda s: (s.box[1], s.box[0])):
        if anchor is None or s.box[1] > anchor.box[1] + 0.5 * max(anchor.box[3], 1):
            out += sorted(cur, key=lambda s: s.box[0])
            cur, anchor = [], s
        cur.append(s)
    return out + sorted(cur, key=lambda s: s.box[0])


def order(shapes, slide_w):
    body = [s for s in shapes if s.kind != "group"]
    lanes = detect_lanes(body, slide_w)
    skip = {id(x) for _, _, f, h in lanes for x in (f, h)}
    placed = [s for s in body if id(s) not in skip]
    with_box = [s for s in placed if s.box]
    no_box = [s for s in placed if not s.box]
    groups = {None: []}
    for name, *_ in lanes:
        groups[name] = []
    for s in with_box:
        groups[lane_of(s, lanes)].append(s)
    seq = [(None, _band_sort(groups[None]))]
    for name, b, _, _ in lanes:
        seq.append((name, sorted(groups[name], key=lambda s: (s.box[0], s.box[1]))))
    seq.append(("__nobox__", no_box))
    return lanes, seq


def _label(s):
    t = " ".join(x.strip() for x in s.paragraphs if x.strip())
    t = t if len(t) <= 24 else t[:24] + "…"
    return f"「{t}」(id={s.id})" if t else f"文字なし図形(id={s.id}, {s.prst or s.kind})"


def _near(pt, shapes, exclude):
    best = None
    for s in shapes:
        if s.id in exclude or s.kind in ("cxn", "group") or not s.box or not _has_text(s) and not s.prst:
            continue
        b = s.box
        dx = max(b[0] - pt[0], 0, pt[0] - (b[0] + b[2]))
        dy = max(b[1] - pt[1], 0, pt[1] - (b[1] + b[3]))
        d = (dx * dx + dy * dy) ** 0.5
        if d <= NEAR_EMU and (best is None or d < best[0]) and _has_text(s):
            best = (d, s)
    return best


def _facts(s, lane, slide, lanes_frames) -> list:
    f = []
    if s.box:
        x, y, w, h = s.box
        f.append(f"位置=({m.inch(x)},{m.inch(y)}) 大きさ={m.inch(w)}x{m.inch(h)}インチ")
        sw, sh = slide.size
        if x >= sw or y >= sh or x + w <= 0 or y + h <= 0:
            f.append("スライド領域の外に完全にはみ出している")
    else:
        f.append("位置不明")
    if lane:
        f.append(f"中心点がレーン『{lane}』の枠内")
    if s.group_path:
        f.append("グループ入れ子=" + ">".join(f"id{g}" for g in s.group_path))
    if s.hidden:
        f.append("非表示(hidden)設定")
    if s.fill:
        f.append(f"塗り={s.fill}")
    if s.text_colors:
        f.append("文字色=" + ",".join(s.text_colors))
    if s.strike:
        f.append("取り消し線あり")
    if "Callout" in s.prst:
        f.append(f"吹き出し図形({s.prst})。指し先は未解析")
    if s.placeholder:
        f.append(f"プレースホルダ={s.placeholder}")
    return f


def _overlaps(s, slide, lane_ids) -> list:
    if not s.box or not _has_text(s):
        return []
    out = []
    for o in slide.shapes:
        if o.z <= s.z or o.kind in ("cxn", "group") or not o.box or o.id in lane_ids or o.id == s.id:
            continue
        if o.box[2] >= 0.7 * slide.size[0] and not _has_text(o):
            continue
        ratio = _inter(s.box, o.box) / max(_area(s.box), 1)
        if ratio >= OVERLAP_MIN:
            kind = "塗りあり" if o.fill else "塗りなし"
            out.append(f"前面の{_label(o)}({kind})が約{int(ratio * 100)}%重なっている")
    return out


def _edge(s, byid) -> str:
    A_, B_ = byid.get(s.begin_id), byid.get(s.end_id)
    both = s.begin_id is not None and s.end_id is not None
    la = _label(A_) if A_ else None
    lb = _label(B_) if B_ else None
    if both:
        if s.tail_arrow and not s.head_arrow:
            return f"接続矢印 id={s.id}: {la} → {lb}"
        if s.head_arrow and not s.tail_arrow:
            return f"接続矢印 id={s.id}: {lb} → {la}（矢尻は始点側のみ）"
        if s.head_arrow and s.tail_arrow:
            return f"接続双方向矢印 id={s.id}: {la} ⇔ {lb}"
        return f"接続線(矢尻なし) id={s.id}: {la} — {lb}"
    if s.begin_id is None and s.end_id is None:
        head = "未接続の矢印" if (s.head_arrow or s.tail_arrow) else "未接続の線(矢尻なし)"
        return f"{head} id={s.id}: どの図形にも接続されていない"
    side = "始点" if s.begin_id is not None else "終点"
    return f"片側のみ接続の線 id={s.id}: {side}だけ {la or lb} に接続（もう一端は未接続）"


def _edge_nearby(s, slide) -> list:
    out = []
    for lab, pt in (("始点", s.begin_pt), ("終点", s.end_pt)):
        if pt is None:
            continue
        hit = _near(pt, slide.shapes, {s.id})
        if hit:
            out.append(f"{lab}の近く({m.inch(hit[0])}インチ)に{_label(hit[1])}がある（位置上の近接。接続ではない）")
    return out


def _shape_block(s, slide, fname, lane, lanes, byid, lane_ids) -> list:
    out = [src(fname, f"スライド{slide.index} | 図形id={s.id} name={s.name!r} z={s.z}")]
    facts = _facts(s, lane, slide, lanes)
    if s.kind == "cxn":
        out.append(note(_edge(s, byid) + "; " + "; ".join(facts)))
        if s.begin_id is None or s.end_id is None:
            for t in _edge_nearby(s, slide):
                out.append(note(t))
        return out + [""]
    if s.kind == "sp" and m.is_arrow_geom(s.prst):
        facts.insert(0, f"矢印の図形({s.prst})。コネクタではなく、接続情報は無い")
        for lab, pt in (("左端", (s.box[0], s.box[1] + s.box[3] // 2)), ("右端", (s.box[0] + s.box[2], s.box[1] + s.box[3] // 2))) if s.box else []:
            hit = _near(pt, [x for x in slide.shapes if x.id != s.id], {s.id})
            if hit:
                facts.append(f"{lab}の近くに{_label(hit[1])}（位置上の近接。接続ではない）")
    elif s.kind == "pic":
        facts.insert(0, "画像")
        if s.alt:
            facts.append(f"代替テキスト={s.alt}")
        facts.append("画像内の文字は未取得")
    elif s.kind == "other-frame":
        facts.insert(0, "表以外のフレーム(グラフ/SmartArt等)。内容は未取得")
    elif s.kind == "table":
        facts.insert(0, "表")
    elif _has_text(s):
        facts.insert(0, "図形" if not s.placeholder else "プレースホルダ")
    else:
        facts.insert(0, f"文字なし図形({s.prst})")
    out.append(note(f"id={s.id}: " + "; ".join(facts)))
    for t in _overlaps(s, slide, lane_ids):
        out.append(note(f"id={s.id}: " + t))
    if s.kind == "table" and s.table:
        out += md_table([[cell_text(c) for c in row] for row in s.table])
        if s.table_merges:
            out.append(note("結合セル: " + "; ".join(s.table_merges)))
    else:
        out += [t for t in s.paragraphs if t.strip()]
    return out + [""]


def render_images(pptx: Path, outdir: Path):
    """soffice + pdftoppm があれば全スライドをPNG化。無ければ (None, 理由)。"""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    ppm = shutil.which("pdftoppm")
    if not soffice or not ppm:
        miss = [n for n, v in (("soffice", soffice), ("pdftoppm", ppm)) if not v]
        return None, "、".join(miss) + " が見つからないためスキップ"
    outdir.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx)],
                       check=True, capture_output=True, timeout=180)
        pdf = outdir / (pptx.stem + ".pdf")
        subprocess.run([ppm, "-png", "-r", "80", str(pdf), str(outdir / pptx.stem)],
                       check=True, capture_output=True, timeout=180)
    except (subprocess.SubprocessError, OSError) as e:
        return None, f"画像化に失敗: {e}"
    return sorted(outdir.glob(pptx.stem + "-*.png")), ""


# MD からの相対参照。MD は md/ 直下に置かれ、画像は md/slide-images/ に生成される。
IMG_REL_DIR = "slide-images"


def convert(path: Path, image_dir: Path = None) -> str:
    slides = m.load(path)
    out = front_matter(path, "pptx")
    out.append(note("読み順は図形の位置からの近似（方式は DESIGN.md / pptx_md.py 冒頭）。矢印の接続関係は接続情報(stCxn/endCxn)による事実。"
                    "スライドマスタ・レイアウト上の固定文言は対象外。"))
    imgs, why = (None, "画像化は指定されていない")
    if image_dir is not None:
        imgs, why = render_images(path, image_dir)
    out.append(note("スライド画像: " + (f"{len(imgs)}枚を {IMG_REL_DIR}/ に生成" if imgs else f"未生成（{why}）。"
                    "別環境で `python3 tools/forge_md.py --images` を実行すれば生成できる")))
    out.append("")
    for sl in slides:
        out += _slide(sl, path.name, imgs)
    return "\n".join(out).rstrip() + "\n"


def _slide(sl, fname, imgs) -> list:
    out = [struct_heading(f"スライド {sl.index}"), src(fname, f"スライド{sl.index} | {sl.path}")]
    if sl.hidden:
        out.append(note("このスライドは非表示スライド(show=0)"))
    if imgs and sl.index <= len(imgs):
        out.append(note(f"スライド画像: {IMG_REL_DIR}/{imgs[sl.index - 1].name}"))
    lanes, seq = order(sl.shapes, sl.size[0])
    byid = {s.id: s for s in sl.shapes}
    lane_ids = {x.id for _, _, f, h in lanes for x in (f, h)}
    if lanes:
        out.append(note("検出したレーン(上から): " + " / ".join(n for n, *_ in lanes)
                        + "。レーン枠・レーン見出しの図形は下の各レーン見出しに畳んだ"))
        for _, _, f, h in lanes:
            out.append(src(fname, f"スライド{sl.index} | レーン見出し図形id={h.id} 枠id={f.id}"))
            out += [t for t in h.paragraphs if t.strip()]
        out.append("")
    for lane, items in seq:
        if not items:
            continue
        title = {None: "レーン外" if lanes else "本文", "__nobox__": "位置不明の図形"}.get(lane, f"レーン: {lane}")
        out.append(struct_heading(title, 3))
        for s in items:
            out += _shape_block(s, sl, fname, lane if lane != "__nobox__" else None, lanes, byid, lane_ids)
    edges = [s for s in sl.shapes if s.kind == "cxn"]
    if edges:
        un = [s for s in edges if s.begin_id is None or s.end_id is None]
        out.append(struct_heading("矢印・接続の一覧", 3))
        out.append(note(f"コネクタ{len(edges)}本（うち片側または両側が未接続 {len(un)}本）"))
        for s in edges:
            out.append(note(_edge(s, byid)))
        out.append("")
    if sl.notes:
        out.append(struct_heading("スピーカーノート", 3))
        out.append(src(fname, f"スライド{sl.index} | ノート"))
        out += sl.notes
        out.append("")
    return out
