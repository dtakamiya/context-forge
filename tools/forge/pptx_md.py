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

import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

from dataclasses import dataclass, field

from lxml import etree

from . import embedded
from . import pptx_geom as g
from . import pptx_media as media
from . import pptx_model as m
from .markup import cell_text, front_matter, md_table, note, src, struct_heading

OVERLAP_MIN = 0.2


@dataclass
class PptxStats:
    """喪失レポート用（loss.pptx）。数え方は loss.py の method に書く。"""
    open_ends: list = field(default_factory=list)       # 接続情報の無いコネクタ端点 [Endpoint]
    arrow_shape_ends: list = field(default_factory=list)  # 矢印オートシェイプの端点 [Endpoint]
    arrow_shapes_undetermined: int = 0                  # 端点を決められない矢印図形（曲線・U字等）
    lane_slides: int = 0
    lanes: int = 0
    slides: int = 0
    media: list = field(default_factory=list)
    slide_sizes: dict = field(default_factory=dict)   # スライド番号 -> (幅, 高さ) EMU（優先順位表用）
    hidden_slides: list = field(default_factory=list)
    embedded_books: list = field(default_factory=list)
    slide_images: list = field(default_factory=list)  # 今回生成したPNG名（対応付け中止分も含む）
    slide_image_status: str = "not_requested"  # rendered / missing_tools / failed / not_requested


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


_label = g.shape_label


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


def edge_text(s, byid) -> str:
    # 矢尻の側は「始点側/終点側」で書かない: headEnd のみでは表示の → が XML の
    # stCxn→endCxn と逆になり、「矢尻は始点側のみ」が表示の左側（矢尻の無い側）を
    # 指すように読める（2026-12-12 実走テスト）。矢尻のある図形を名指しする。
    A_, B_ = byid.get(s.begin_id), byid.get(s.end_id)
    both = s.begin_id is not None and s.end_id is not None
    la = _label(A_) if A_ else (f"スライド上に無い図形(id={s.begin_id})" if s.begin_id is not None else None)
    lb = _label(B_) if B_ else (f"スライド上に無い図形(id={s.end_id})" if s.end_id is not None else None)
    if both:
        if s.tail_arrow and not s.head_arrow:
            return f"接続矢印 id={s.id}: {la} → {lb}（矢尻は {lb} 側のみ）"
        if s.head_arrow and not s.tail_arrow:
            return (f"接続矢印 id={s.id}: {lb} → {la}（矢尻は {la} 側のみ。"
                    "この → は矢尻の向きで、XMLの接続順 stCxn→endCxn とは逆）")
        if s.head_arrow and s.tail_arrow:
            return f"接続双方向矢印 id={s.id}: {la} ⇔ {lb}（矢尻は両端）"
        return f"接続線(矢尻なし) id={s.id}: {la} — {lb}"
    heads = ("矢尻は両端" if s.head_arrow and s.tail_arrow else
             "矢尻はXMLの始点側のみ" if s.head_arrow else
             "矢尻はXMLの終点側のみ" if s.tail_arrow else "矢尻なし")
    if s.begin_id is None and s.end_id is None:
        head = "未接続の矢印" if (s.head_arrow or s.tail_arrow) else "未接続の線"
        return f"{head} id={s.id}: どの図形にも接続されていない（{heads}）"
    side = "XMLの始点" if s.begin_id is not None else "XMLの終点"
    return f"片側のみ接続の線 id={s.id}: {side}だけ {la or lb} に接続（もう一端は未接続。{heads}）"


def _rotation_facts(s) -> list:
    f = []
    if s.rot:
        f.append(f"回転={s.rot:g}°")
    if s.kind == "sp" and (s.flip_h or s.flip_v):
        f.append("反転=" + ",".join(t for t, on in (("flipH", s.flip_h), ("flipV", s.flip_v)) if on))
    if s.rotated_in_group:
        f.append("回転/反転したグループ内（グループの回転・反転は座標に未反映。位置は近似）")
    return f


def _field_notes(s) -> list:
    return [note(f"フィールド: id={s.id} a:fld type={t or '指定なし'} 結果=「{v}」"
                 "（スライド番号・日付等のフィールド。結果はファイルに保存された写しで、"
                 "再計算・更新はしていない。手打ちの文字ではない）") for t, v in s.fields]


def _shape_block(s, slide, fname, lane, ctx) -> list:
    out = [src(fname, f"スライド{slide.index} | 図形id={s.id} name={s.name!r} z={s.z}")]
    facts = _facts(s, lane, slide, None) + _rotation_facts(s)
    ends = g.open_endpoints(s, slide, ctx.lane_frame_ids)
    if s.kind == "cxn":
        out.append(note(edge_text(s, ctx.byid) + "; " + "; ".join(facts)))
        ctx.stats.open_ends += ends
        out += [note("端点の候補: " + g.endpoint_text(e)) for e in ends]
        out += _field_notes(s)
        out += [t for t in s.paragraphs if t.strip()]   # コネクタ上のラベル文字を落とさない
        return out + [""]
    if s.kind == "sp" and m.is_arrow_geom(s.prst):
        facts.insert(0, f"矢印の図形({s.prst})。コネクタではなく、接続情報は無い")
        if ends is None:
            ctx.stats.arrow_shapes_undetermined += 1
            facts.append("この種類の矢印図形は端点・向きを計算していない（候補なし扱い）")
        else:
            ctx.stats.arrow_shape_ends += ends
    elif s.kind == "pic":
        facts.insert(0, "画像")
        if s.alt:
            facts.append(f"代替テキスト={s.alt}")
        facts.append("画像内の文字は正本に未抽出（SVGの<text>も件数だけ）")
        facts += [media.ref_text(role, md_) for role, md_ in ctx.media.get((slide.index, s.id), [])]
    elif s.kind == "other-frame":
        facts.insert(0, "表以外のフレーム（グラフ/SmartArt等）" if s.graphic else
                     "表以外のフレーム（グラフ/SmartArt 参照を特定できない。内容は未取得）")
    elif s.kind == "ole":
        facts.insert(0, "OLE埋め込みオブジェクトの配置")
    elif s.kind == "table":
        facts.insert(0, "表")
    elif _has_text(s):
        facts.insert(0, "図形" if not s.placeholder else "プレースホルダ")
    else:
        facts.insert(0, f"文字なし図形({s.prst})")
    out.append(note(f"id={s.id}: " + "; ".join(facts)))
    out += _field_notes(s)
    if s.kind == "sp" and ends:
        out += [note("端点の候補: " + g.endpoint_text(e)) for e in ends]
    for t in _overlaps(s, slide, ctx.lane_ids):
        out.append(note(f"id={s.id}: " + t))
    if s.kind == "table" and s.table:
        out += md_table([[cell_text(c) for c in row] for row in s.table])
        if s.table_merges:
            out.append(note("結合セル: " + "; ".join(s.table_merges)))
    else:
        out += [t for t in s.paragraphs if t.strip()]
    if s.graphic:
        if s.graphic[1] in ctx.embedded_done:
            out.append(note(f"グラフ/SmartArt {s.graphic[1]} は出力済み（同じパーツへの再参照）"))
        else:
            ctx.embedded_done.add(s.graphic[1])
            out += embedded.render_item(ctx.zip, s.graphic, slide.rels)
    if s.ole:
        out += embedded.ole_lines(ctx.zip, s.ole["progId"], s.ole["part"], s.ole["extra"])
    return out + [""]


def render_images(pptx: Path, outdir: Path):
    """soffice + pdftoppm があれば全スライドをPNG化。無ければ (None, 理由)。

    描画は一時フォルダで行い、成功したときだけ <stem>-<番号>.png を丸ごと
    置き換える（短くなった資料の古いPNGと混ざって枚数が合う事故を防ぐ。
    この名前空間と旧版の <stem>.pdf はツール所有）。描画PDFは中間物として
    残さない: 資料と LibreOffice から再生成でき、生成時刻等でバイト列が
    変わり、大きく、正本でもない。引き換えに、PDFのテキスト層が要るときは
    soffice のある環境で描き直す（verify --pdf は元々自分で描画する）。
    失敗の理由に一時パスやコマンド列を入れない（同じ失敗で同じ文言にする）。
    """
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    ppm = shutil.which("pdftoppm")
    if not soffice or not ppm:
        miss = [n for n, v in (("soffice", soffice), ("pdftoppm", ppm)) if not v]
        return None, "、".join(miss) + " が見つからないためスキップ"
    outdir.mkdir(parents=True, exist_ok=True)
    pattern = re.compile(re.escape(pptx.stem) + r"-(\d+)\.png")
    with tempfile.TemporaryDirectory(prefix=".forge-render-", dir=str(outdir)) as d:
        tmp = Path(d)
        for label, cmd in (("soffice", [soffice, "--headless", "--convert-to", "pdf",
                                        "--outdir", str(tmp), str(pptx)]),
                           ("pdftoppm", None)):
            if cmd is None:
                pdf = tmp / (pptx.stem + ".pdf")
                if not pdf.is_file():
                    return None, "画像化に失敗: soffice がPDFを出力しなかった"
                cmd = [ppm, "-png", "-r", "80", str(pdf), str(tmp / pptx.stem)]
            try:
                r = subprocess.run(cmd, capture_output=True, timeout=180)
            except subprocess.TimeoutExpired:
                return None, f"画像化に失敗: {label} が180秒でタイムアウト"
            except OSError as e:
                return None, f"画像化に失敗: {label} を実行できない（{e.strerror or type(e).__name__}）"
            if r.returncode:
                return None, f"画像化に失敗: {label} が終了コード{r.returncode}"
        got = sorted((int(mt.group(1)), q) for q in tmp.glob(pptx.stem + "-*.png")
                     if (mt := pattern.fullmatch(q.name)))
        if not got:
            return None, "画像化に失敗: pdftoppm がPNGを出力しなかった"
        for q in outdir.iterdir():
            if q.is_file() and (pattern.fullmatch(q.name) or q.name == pptx.stem + ".pdf"):
                q.unlink()
        placed = []
        for _, q in got:
            os.replace(q, outdir / q.name)
            placed.append(outdir / q.name)
        return placed, ""

# MD からの相対参照。画像は MD と同じフォルダの slide-images/ に生成される
# （再帰変換でも資料ごとのフォルダに付くので、別フォルダの同名資料と衝突しない）。
IMG_REL_DIR = "slide-images"


@dataclass
class _Ctx:
    byid: dict
    lane_ids: frozenset
    media: dict
    stats: PptxStats
    lane_frame_ids: frozenset = frozenset()
    zip: object = None
    embedded_done: set = field(default_factory=set)


def convert(path: Path, image_dir: Path = None, media_dir: Path = None, rel: str = None) -> str:
    return convert_with_stats(path, image_dir, media_dir, rel)[0]


def convert_with_stats(path: Path, image_dir: Path = None, media_dir: Path = None, rel: str = None):
    """media_dir を渡すと p:pic のメディアを抽出し、MD からは media_dir の名前を前置した相対パスで参照する
    （MD は media_dir の親ディレクトリに置かれる前提）。"""
    embedded.begin_top(media_dir, _rel_prefix(media_dir))
    slides = m.load(path)
    stats = PptxStats(slides=len(slides),
                      slide_sizes={sl.index: sl.size for sl in slides},
                      hidden_slides=[sl.index for sl in slides if sl.hidden])
    stats.media = media.collect(path, slides, media_dir, _rel_prefix(media_dir))
    out = front_matter(path, "pptx", rel)
    out.append(note("読み順は図形の位置からの近似（方式は DESIGN.md / pptx_md.py 冒頭）。矢印の接続関係は接続情報(stCxn/endCxn)による事実。"
                    "スライドマスタ・レイアウト上の固定文言は末尾にパーツごとに置く（どのスライドに描画されるかは言わない）。"))
    imgs, why, unlinked = None, "画像化は指定されていない", []
    if image_dir is not None:
        imgs, why = render_images(path, image_dir)
        if imgs is not None and len(imgs) != len(slides):
            # 非表示スライド等でPDFのページ数と食い違うと、スライドとの対応がずれる。対応付けない。
            # ただし生成したファイルは実在する。「未生成」と書くと実体と違う（ブラインド検証の発見）。
            unlinked, imgs = imgs, None
    stats.slide_images = [q.name for q in (imgs or unlinked)]
    stats.slide_image_status = ("not_requested" if image_dir is None else
                                "rendered" if stats.slide_images else
                                "missing_tools" if "見つからない" in why else "failed")
    if unlinked:
        out.append(note(f"スライド画像: {len(unlinked)}枚を {IMG_REL_DIR}/ に生成したが、"
                        f"スライド数{len(slides)}と食い違うため各スライドへは対応付けていない"
                        "（非表示スライド等でPDFのページ数がずれる。ファイルは残っている: "
                        + ", ".join(q.name for q in unlinked)
                        + "。描画PDFは中間物として残していない。何ページ目が何スライドかは未確定）"))
    else:
        left = sorted(q.name for q in image_dir.iterdir() if q.name.startswith(path.stem)) if image_dir and image_dir.is_dir() else []
        out.append(note("スライド画像: " + (f"{len(imgs)}枚を {IMG_REL_DIR}/ に生成" if imgs
                        else f"未生成（{why}）。"
                        + (f"ただし {IMG_REL_DIR}/ に同名のファイルが残っている（今回の生成ではない: "
                           + ", ".join(left) + "）。" if left else "")
                        + "soffice と pdftoppm のある環境で `./context-forge convert --src <資料フォルダ> "
                          "--out <出力フォルダ>` を実行すれば生成できる")))
    out.append("")
    by = media.by_shape(stats.media)
    z, done = zipfile.ZipFile(path), set()
    for sl in slides:
        out += _slide(sl, path.name, imgs, by, stats, z, done)
    out += embedded.orphan_lines(z, "ppt/", done, path.name)
    out += _master_section(z, path.name)
    n_cm, cm_parts = _comment_count(z)
    if n_cm:
        out += [struct_heading("コメント"),
                note(f"pptx コメント {n_cm}件（パーツ: {', '.join(cm_parts)}）。"
                     "件数だけ記録し、本文・作者・アンカーは未転記（喪失レポートに数える）"), ""]
    stats.embedded_books = embedded.image_books()
    out += _media_section(stats.media, path.name, z)
    return "\n".join(out).rstrip() + "\n", stats


def _rel_prefix(media_dir):
    """MD（media_dir の親の親に置かれる）からの相対パス接頭辞。例: md/media/x.pptx/ -> media/x.pptx/"""
    if media_dir is None:
        return ""
    return f"{media_dir.parent.name}/{media_dir.name}/"


def _comment_count(z):
    parts = sorted(n for n in z.namelist() if re.match(r"ppt/comments/.*\.xml$", n))
    n = 0
    for part in parts:
        try:
            root = etree.fromstring(z.read(part))
        except Exception:
            continue
        n += sum(1 for e in root.iter() if e.tag.split("}")[-1] in ("cm", "comment"))
    return n, parts


def _master_section(z, fname) -> list:
    """マスタ/レイアウト上の、プレースホルダでない図形の文字（件数だけで済ませない）。

    レイアウトごとに同じ文言が繰り返されても畳まない。どのスライドに描画されるか、
    プレースホルダの既定文言は言わない（喪失レポートの母数と同じ定義）。
    図形（p:sp）だけでなくコネクタ（p:cxnSp）の文字と表（p:graphicFrame の a:tbl）も
    出す。グラフ/SmartArt のフレームはパーツ単位で別に出るため、ここでは出さない。
    """
    parts = sorted(n for n in z.namelist()
                   if re.match(r"ppt/(slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml$", n))
    blocks = []
    for part in parts:
        root = etree.fromstring(z.read(part))
        for el in root.iter(m.p("sp"), m.p("cxnSp"), m.p("graphicFrame")):
            if any(a.tag == f"{{{embedded.MC}}}Fallback" for a in el.iterancestors()):
                continue
            if el.find(f".//{m.p('ph')}") is not None:
                continue
            nv = el.find(f".//{m.p('cNvPr')}")
            head = src(fname, f"{part} | 図形id={nv.get('id') if nv is not None else '?'}")
            if el.tag == m.p("graphicFrame"):
                rows, merges = m._table(el)
                if not rows or not any(c.strip() for r in rows for c in r):
                    continue
                blocks += [head, note("マスタ/レイアウト上の表")]
                blocks += md_table([[cell_text(c) for c in r] for r in rows])
                if merges:
                    blocks.append(note("結合セル: " + "; ".join(merges)))
                blocks.append("")
                continue
            texts = [t for t in m.para_texts(el.find(m.p("txBody"))) if t.strip()]
            if texts:
                blocks += [head] + texts + [""]
    if not blocks:
        return []
    return [struct_heading("スライドマスタ・レイアウトの文字"),
            note("プレースホルダでない図形・コネクタの文字と表をパーツごとに原文のまま。"
                 "レイアウト間の重複は畳んでいない。どのスライドに描画されるかは言わない")] + blocks


def _unaccounted_media(z, media_list) -> list:
    """ppt/media/ のうち p:pic の一覧に出ないもの [(パーツ, 説明)]。

    画像件数（メディアファイル数）と転記対象数の差を説明するため。OLE の代替表示
    （mc:Fallback 内の blip）は転記対象ではないが、黙って差にしない。
    """
    known = {p_ for md_ in media_list for p_ in md_.parts}
    fallback = set()
    for part in z.namelist():
        if not re.match(r"ppt/(slides|slideMasters|slideLayouts|notesSlides)/[^/]+\.xml$", part):
            continue
        rels = embedded.rels(z, part)
        root = etree.fromstring(z.read(part))
        for fb in list(root.iter(f"{{{embedded.MC}}}Fallback")) + list(root.iter(m.p("oleObj"))):
            for blip in fb.iter(m.a("blip")):
                rid = blip.get(m.r("embed"))
                if rid in rels:
                    fallback.add(rels[rid][1])
    return [(p_, "OLE の代替表示・mc:Fallback 内のプレビュー" if p_ in fallback
             else "スライドの p:pic からは辿れない（マスタ/レイアウト・ノート・未参照等）")
            for p_ in sorted(z.namelist())
            if p_.startswith("ppt/media/") and not p_.endswith("/") and p_ not in known]


def _media_counts_note(media_list) -> str:
    ms = media.summary(media_list)
    return note(f"画像の件数: 配置{ms['pictures']}件／メディア参照{ms['media_references']}件／"
                f"転記対象の一意バイト列{ms['unique_media']}件／一覧項目{len(media_list)}件"
                "（外部・参照切れ・記録のみを含む）。配置注記や参照の出現回数を"
                "一意画像数と読まないこと（同じバイト列の繰り返しと、1配置の複数参照がある）。")


def _media_section(media_list, fname, z=None) -> list:
    extra = _unaccounted_media(z, media_list) if z is not None else []
    if not media_list and not extra:
        return []
    out = [struct_heading("画像一覧"),
           note("p:pic をメディア単位にまとめた一覧。同じバイト列の画像は1つにまとめ、参照箇所と参照の種類を並べる"
                "（表示用は a:blip と asvg:svgBlip の2経路があり、両方ある配置は両方出す。a14:imgLayer は記録のみ。"
                "表示用参照の無い配置は配置ごとに1項目）。"
                "画像内の文字は正本に機械抽出していない（SVGの<text>は件数だけ）。"
                "転記はエージェントの視覚読み取りで、正本には取り込まない"),
           _media_counts_note(media_list)]
    for md_ in media_list:
        refs = ", ".join(f"スライド{si} id={s.id}" + (f"[{role}]" if role else "") for si, s, role in md_.refs)
        out.append(src(fname, f"画像 {md_.part}"))
        out.append(note(f"{media.status_text(md_)}; 参照={len(md_.refs)}箇所（{refs}）"))
    if extra:
        out.append(note(f"転記対象の一覧に出ないメディア {len(extra)}件"
                        "（ppt/media/ のファイル数と上の一覧の差はこれ。抽出・転記の対象にしていない）: "
                        + "; ".join(f"{p_}（{why}）" for p_, why in extra)))
    return out + [""]


def _slide(sl, fname, imgs, media_by_shape, stats, z=None, done=None) -> list:
    out = [struct_heading(f"スライド {sl.index}"), src(fname, f"スライド{sl.index} | {sl.path}")]
    if sl.hidden:
        out.append(note("このスライドは非表示スライド(show=0)"))
    if imgs and sl.index <= len(imgs):
        out.append(note(f"スライド画像: {IMG_REL_DIR}/{imgs[sl.index - 1].name}"))
    lanes, seq = order(sl.shapes, sl.size[0])
    ctx = _Ctx({s.id: s for s in sl.shapes}, frozenset(x.id for _, _, f, h in lanes for x in (f, h)),
               media_by_shape, stats, frozenset(f.id for _, _, f, _ in lanes), z,
               done if done is not None else set())
    byid = ctx.byid
    if lanes:
        stats.lane_slides += 1
        stats.lanes += len(lanes)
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
            out += _shape_block(s, sl, fname, lane if lane != "__nobox__" else None, ctx)
    edges = [s for s in sl.shapes if s.kind == "cxn"]
    if edges:
        un = [s for s in edges if s.begin_id is None or s.end_id is None]
        out.append(struct_heading("矢印・接続の一覧", 3))
        out.append(note(f"コネクタ{len(edges)}本（うち片側または両側が未接続 {len(un)}本）"))
        for s in edges:
            out.append(note(edge_text(s, byid)))
        out.append("")
    if sl.notes:
        out.append(struct_heading("スピーカーノート", 3))
        out.append(src(fname, f"スライド{sl.index} | ノート"))
        out += sl.notes
        out.append("")
    return out
