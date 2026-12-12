"""画像転記の優先順位表（`<出力>/_image-priority.md` と `.json`）。

実務リハーサル（docs/practical-rehearsal-2026-12-12.md）で埋め込み画像342件が
優先順位の材料なしに未転記のまま残った反省から、変換のたびに機械的に取れる材料だけの
表を作る。人間とエージェントの両方が読めるよう、同じ内容を MD（未転記を上から）と
JSON（全材料と根拠）で出す。置き場所は `_loss.json` 等と同じ出力ルート。

**スコアは「重要さ」ではない。** 配置の大きさ・画素数・文字らしさ（画素の分布）・
文脈・参照回数を足した、転記の順序を決めるための材料で、各成分の点と元の数値を
必ず併記する。小さなロゴに決定的な文字があることも、大きな写真に文字が無いことも
ある。順序の最終判断と、どこまで転記するかは用途を知る人間・エージェントが決める。

OCR は導入しない。文字らしさは既存依存の Pillow で取れる範囲だけ:
標本化した画像（長辺256px、最近傍）の縁の密度（隣接画素の輝度差）、
最も多い色の割合（図・スクリーンショットは背景が平ら）、色数（写真は多い）。
復号できない形式（EMF/WMF 等）・SVG・大きすぎる画像は測らず、中立値と理由を書く
（0点にするとベクタの図が表の底に沈むため）。画像内の文字そのものは読んでいない。

成分（合計100点。式の正本はこのファイルで、表にも要約を出す）:
- 配置サイズ 30: 最大配置の面積（平方インチ）の対数。0.1で0点、50で30点。
  不明は中立値10点、背景だけの画像は6点（全面だが装飾・透かしのことが多い）。
- 画素数 10: 対数。5千画素で0点、200万画素で10点。不明（SVG・EMF等）は中立値5点。
- 文字らしさ 30: 縁の密度12＋平らな背景9＋色数の少なさ9。ほぼ一色は0点。
  SVG に空でない <text> があれば30点（文字要素の実在）、測れなければ中立値12点。
- 文脈 20: 資料・頁全体が画像（単独png・テキスト層の無い頁）は20点。
  それ以外は通常の配置8点（ヘッダー/フッター・背景・非表示だけなら0点）
  ＋代替テキスト/題名あり6点。
- 参照回数 10: 1箇所3点から対数で増え、約12箇所で10点。1回の転記で
  何箇所を賄えるかの材料で、繰り返し自体はロゴの手がかりでもあるため
  「小さな配置の繰り返し」等の手がかりを別に併記する。
"""
from __future__ import annotations

import math
from pathlib import Path

from .incremental import atomic_write_json, atomic_write_text
from .markup import cell_text
from .pptx_media import probe_image

MAX_DECODE_PIXELS = 64_000_000
MAX_DECODE_BYTES = 128 * 1024 * 1024
SAMPLE_PX = 256
EDGE_DIFF = 32

METHOD = {
    "meaning": "スコアは転記の順序の材料で、重要さや文字の有無の判定ではない。"
               "各成分の点と元の数値を併記する。OCR は使わず、画像内の文字は読んでいない",
    "components": {
        "placement_size": "30点。最大配置の面積（平方インチ）の対数（0.1で0、50で30）。"
                          "不明は中立値10、背景だけは6",
        "pixels": "10点。画素数の対数（5千で0、200万で10）。不明は中立値5",
        "text_likeness": "30点。標本（長辺256px）の縁の密度12＋最も多い色の割合9＋色数の少なさ9。"
                         "ほぼ一色は0、SVG の空でない <text> ありは30、測れなければ中立値12",
        "context": "20点。単独png・テキスト層の無い頁の画像は20。それ以外は通常の配置8"
                   "（ヘッダー/フッター・背景・非表示だけなら0）＋代替テキスト/題名6",
        "coverage": "10点。配置箇所数の対数（1箇所3、約12箇所で10）。"
                    "繰り返しはロゴ・装飾の手がかりでもあるため hints を併せて見る",
    },
    "limits": "配置サイズはグループ縮尺までの近似（回転・切り抜き・列幅依存のものがある）。"
              "文字らしさは標本化した画素の分布で、細い文字・淡い図・写真の中の文字を取りこぼす。"
              "EMF/WMF 等は復号できないため中立値。同じ絵の代替表現（SVG＋ラスター等）は別行になる",
}


def _clamp(v, lo=0.0, hi=1.0):
    return max(lo, min(hi, v))


def _log_points(v, lo, hi, points):
    return points * _clamp((math.log2(v) - math.log2(lo)) / (math.log2(hi) - math.log2(lo)))


# ------------------------------------------------------------------ 画素の材料
def raster_metrics(path: Path, pixels, size_bytes) -> dict:
    """標本化した画素の分布。復号できない・大きすぎる場合は理由だけ返す。"""
    if pixels and pixels[0] * pixels[1] > MAX_DECODE_PIXELS:
        return {"measured": False, "reason": f"画素数が上限（{MAX_DECODE_PIXELS}）を超えるため未測定"}
    if size_bytes and size_bytes > MAX_DECODE_BYTES:
        return {"measured": False, "reason": "バイト数が上限を超えるため未測定"}
    try:
        from PIL import Image, ImageChops
        with Image.open(path) as im:
            frames = getattr(im, "n_frames", 1)
            im.seek(0)
            if im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info):
                rgba = im.convert("RGBA")
                bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                im = Image.alpha_composite(bg, rgba).convert("RGB")
            else:
                im = im.convert("RGB")
            if max(im.size) > SAMPLE_PX:
                scale = SAMPLE_PX / max(im.size)
                im = im.resize((max(1, round(im.size[0] * scale)),
                                max(1, round(im.size[1] * scale))), Image.NEAREST)
            gray = im.convert("L")
            edges = total = 0
            for a, b in ((gray.crop((0, 0, gray.width - 1, gray.height)),
                          gray.crop((1, 0, gray.width, gray.height))) if gray.width > 1 else (None, None),
                         (gray.crop((0, 0, gray.width, gray.height - 1)),
                          gray.crop((0, 1, gray.width, gray.height))) if gray.height > 1 else (None, None)):
                if a is None:
                    continue
                hist = ImageChops.difference(a, b).histogram()
                edges += sum(hist[EDGE_DIFF + 1:])
                total += sum(hist)
            colors = im.getcolors(maxcolors=im.width * im.height) or []
            n_px = im.width * im.height
            return {"measured": True, "sample_px": list(im.size), "frames": frames,
                    "edge_ratio": round(edges / total, 4) if total else 0.0,
                    "flat_ratio": round(max((c for c, _ in colors), default=0) / n_px, 4),
                    "sampled_colors": len(colors),
                    "bytes_per_pixel": round(size_bytes / (pixels[0] * pixels[1]), 3)
                    if pixels and size_bytes else None}
    except Exception as ex:
        return {"measured": False, "reason": f"復号できない（{type(ex).__name__}）"}


# ------------------------------------------------------------------ スコア
def _text_likeness(rec) -> tuple:
    if rec.get("svg_text_nonempty"):
        return 30.0, "SVG に空でない <text> 要素がある"
    m = rec.get("metrics") or {}
    if not m.get("measured"):
        return 12.0, "未測定のため中立値（" + (m.get("reason") or rec.get("undecodable")
                                              or "画素を持たない") + "）"
    edge, flat, colors = m["edge_ratio"], m["flat_ratio"], m["sampled_colors"]
    if edge < 0.002:
        return 0.0, "ほぼ一色（縁がほとんど無い）"
    if edge < 0.03:
        e = 12 * edge / 0.03
    elif edge <= 0.30:
        e = 12.0
    else:
        e = 12 * max(0.3, 1 - (edge - 0.30) / 0.5)
    f = 9 * _clamp((flat - 0.1) / 0.5)
    c = 9.0 if colors <= 256 else 9 * _clamp(1 - (math.log2(colors) - 8) / 5)
    return e + f + c, (f"縁の密度{edge}（{e:.1f}/12）・最多色の割合{flat}（{f:.1f}/9）・"
                       f"標本の色数{colors}（{c:.1f}/9）")


def score(rec) -> dict:
    places = rec["placements"]
    areas = [p["size_in"][0] * p["size_in"][1] for p in places if p.get("size_in")]
    flags = {f for p in places for f in p.get("flags", [])}
    kinds = {p["kind"] for p in places}
    if kinds == {"background"}:
        size, size_why = 6.0, "背景だけの配置"
    elif areas:
        size = _log_points(max(areas), 0.1, 50, 30)
        size_why = f"最大配置 {max(areas):.2f}平方インチ"
    else:
        size, size_why = 10.0, "配置サイズ不明のため中立値"
    px = rec.get("pixels")
    pixels = _log_points(px[0] * px[1], 5000, 2_000_000, 10) if px else 5.0
    text, text_why = _text_likeness(rec)
    if flags & {"standalone", "textless_page"}:
        context, ctx_why = 20.0, "資料・頁全体が画像（転記しないと本文が無い）"
    else:
        ordinary = [p for p in places if not (set(p.get("flags", []))
                                              & {"header_footer", "background", "hidden"})]
        context = 8.0 if ordinary else 0.0
        ctx_why = "通常の配置" if ordinary else "ヘッダー/フッター・背景・非表示だけ"
        if rec.get("alt_texts"):
            context += 6.0
            ctx_why += "＋代替テキスト/題名あり"
    coverage = min(10.0, 3 + 2 * math.log2(max(1, len(places))))
    parts = {"placement_size": round(size, 1), "pixels": round(pixels, 1),
             "text_likeness": round(text, 1), "context": round(context, 1),
             "coverage": round(coverage, 1)}
    return {"total": round(sum(parts.values()), 1), "components": parts,
            "basis": {"placement_size": size_why,
                      "pixels": f"{px[0]}x{px[1]}画素" if px else "画素数不明のため中立値",
                      "text_likeness": text_why, "context": ctx_why,
                      "coverage": f"{len(places)}箇所"}}


def hints(rec) -> list:
    out, places = [], rec["placements"]
    areas = [p["size_in"][0] * p["size_in"][1] for p in places if p.get("size_in")]
    flags = {f for p in places for f in p.get("flags", [])}
    m = rec.get("metrics") or {}
    if flags & {"standalone", "textless_page"}:
        out.append("資料・頁全体が画像")
    if areas and max(areas) >= 10:
        out.append("大きな配置（図・スクリーンショットの可能性）")
    if areas and max(areas) < 2 and len(places) >= 3:
        out.append("小さな配置の繰り返し（ロゴ・装飾の可能性）")
    if "header_footer" in flags:
        out.append("ヘッダー/フッター")
    if {p["kind"] for p in places} == {"background"}:
        out.append("背景（装飾・透かしの可能性）")
    if "hidden" in flags:
        out.append("非表示の配置を含む")
    if rec.get("svg_text_nonempty"):
        out.append(f"SVG の文字要素{rec['svg_text_nonempty']}件")
    if rec.get("undecodable"):
        out.append(rec["undecodable"].split("（")[0] + "（描画しないと読めない）")
    if m.get("measured"):
        if m["edge_ratio"] < 0.002:
            out.append("ほぼ一色")
        elif rec["score"]["components"]["text_likeness"] >= 20:
            out.append("文字・図らしい画素の分布")
        if m["sampled_colors"] >= 4096 and m["flat_ratio"] < 0.2:
            out.append("色数が多い（写真の可能性。文字が無い証明ではない）")
    if rec.get("alt_texts"):
        out.append("代替テキストあり")
    px = rec.get("pixels")
    if px and (min(px) <= 4 or px[0] * px[1] < 100):
        # 実物342件の独立検証: 2画素幅の線の断片は縁の密度が高く文字らしさが満点に
        # なり中位に来た。スコアの式は未測定のまま作り替えず、手がかりで見えるようにする
        out.append("極小画像（線の断片等の可能性。文字らしさは標本が小さく当てにならない）")
    return out


# ------------------------------------------------------------------ 形式ごとの収集
def _out_rel(md_dir: Path, out_dir: Path, rel_path: str) -> str:
    base = md_dir.relative_to(out_dir).as_posix()
    return rel_path if base == "." else f"{base}/{rel_path}"


def _placement(location, kind, size_in=None, alt="", flags=(), facts=(), ratio=None):
    return {"location": location, "kind": kind,
            "size_in": [round(v, 3) for v in size_in] if size_in else None,
            "area_ratio": round(ratio, 4) if ratio else None,
            "alt": alt, "flags": list(flags), "facts": list(facts)}


def _finish(rec, local: Path = None):
    rec["alt_texts"] = list(dict.fromkeys(
        [p["alt"] for p in rec["placements"] if p.get("alt")]))
    if local is not None and local.is_file() and not rec.get("undecodable") \
            and rec.get("image_format") != "SVG":
        rec["metrics"] = raster_metrics(local, rec.get("pixels"), rec.get("size_bytes"))
    elif rec.get("image_format") == "SVG":
        rec["metrics"] = {"measured": False, "reason": "SVG（画素を持たない）"}
    else:
        rec["metrics"] = {"measured": False,
                          "reason": rec.get("undecodable") or "抽出ファイルが無い"}
    rec["score"] = score(rec)
    rec["hints"] = hints(rec)
    return rec


def _registry_records(rel, kind, registry, md_dir, out_dir, page_size=None, embedded_part=None):
    images, unavailable = [], []
    for e in registry.entries:
        places = []
        for role, p in e.refs:
            flags = list(p.flags) + (["hidden"] if any("非表示" in f for f in p.facts) else [])
            ratio = (p.size_in[0] * p.size_in[1] / (page_size[0] * page_size[1])
                     if p.size_in and page_size else None)
            places.append(_placement(p.location, p.kind, p.size_in,
                                     p.alt or p.title, flags, p.facts, ratio))
        base = {"document": rel, "document_kind": kind, "embedded_part": embedded_part,
                "sha16": e.sha16 or None, "parts": e.parts or [e.part], "ext": e.ext,
                "size_bytes": e.size_bytes or None,
                "pixels": list(e.pixels) if e.pixels else None,
                "image_format": e.image_format, "undecodable": e.undecodable,
                "svg_text_nonempty": e.svg_text_nonempty, "placements": places}
        if e.is_target:
            base.update(status="transcribed" if e.transcribed else
                        ("unchecked" if e.transcribed is None else "untranscribed"),
                        path=_out_rel(md_dir, out_dir, e.rel_path) if e.rel_path else None,
                        transcript_path=_out_rel(md_dir, out_dir, e.transcript_rel)
                        if e.transcript_rel else None)
            images.append(_finish(base, md_dir / e.rel_path if e.rel_path else None))
        else:
            why = {"external": "外部リンク（ファイルに無い）", "missing_part": "参照先パーツが無い",
                   "unresolved_rel": "rels に無い rId", "no_reference": "表示用参照が無い配置"}.get(
                e.status, "OLE代替表示・画像レイヤーだけ（記録のみ）")
            unavailable.append({**base, "status": e.status, "reason": why})
    return images, unavailable


def _pptx_records(rel, stats, md_dir, out_dir):
    from .pptx_model import EMU_IN
    images, unavailable = [], []
    for md in stats.media:
        places = []
        for si, s, role in md.refs:
            size = (s.box[2] / EMU_IN, s.box[3] / EMU_IN) if s.box else None
            page = stats.slide_sizes.get(si)
            ratio = (size[0] * size[1] / (page[0] / EMU_IN * page[1] / EMU_IN)
                     if size and page else None)
            flags = (["hidden"] if s.hidden or si in stats.hidden_slides else [])
            places.append(_placement(f"スライド{si} id={s.id}", "picture", size,
                                     s.alt, flags, ratio=ratio))
        base = {"document": rel, "document_kind": "pptx", "embedded_part": None,
                "sha16": md.sha16 or None, "parts": md.parts or [md.part], "ext": md.ext,
                "size_bytes": md.size_bytes or None,
                "pixels": list(md.pixels) if md.pixels else None,
                "image_format": md.image_format, "undecodable": md.undecodable,
                "svg_text_nonempty": md.svg_text_nonempty, "placements": places}
        if md.status == "embedded" and md.is_display:
            base.update(status="transcribed" if md.transcribed else
                        ("unchecked" if md.transcribed is None else "untranscribed"),
                        path=_out_rel(md_dir, out_dir, md.rel_path) if md.rel_path else None,
                        transcript_path=_out_rel(md_dir, out_dir, md.transcript_rel)
                        if md.transcript_rel else None)
            images.append(_finish(base, md_dir / md.rel_path if md.rel_path else None))
        else:
            unavailable.append({**base, "status": md.status,
                                "reason": "外部リンク・参照切れ・表示用参照なし・画像レイヤーだけ"
                                          "（マスタ/レイアウト・ノート・OLE代替表示のメディアは"
                                          "正本の画像一覧の末尾に列挙）"})
    return images, unavailable


def _pdf_records(rel, stats, md_dir, out_dir):
    images, unavailable, by_sha = [], [], {}
    for r in stats.images:
        rect, page = r.get("rect_pt"), r.get("page_pt")
        size = (abs(rect[2] - rect[0]) / 72.0, abs(rect[3] - rect[1]) / 72.0) if rect else None
        ratio = (size[0] * size[1] / (page[0] / 72.0 * page[1] / 72.0)
                 if size and page and page[0] and page[1] else None)
        flags = ["textless_page"] if r["page"] in stats.textless_pages else []
        place = _placement(f"ページ{r['page']}", "picture", size, "", flags, ratio=ratio)
        if r["extracted"] and r.get("sha16"):
            rec = by_sha.setdefault(r["sha16"], {
                "document": rel, "document_kind": "pdf", "embedded_part": None,
                "sha16": r["sha16"], "parts": [], "ext": r.get("ext") or "",
                "size_bytes": r.get("size_bytes"), "pixels": list(r["pixels"]),
                "image_format": "JPEG" if r.get("ext") == ".jpg" else "PNG",
                "undecodable": "", "svg_text_nonempty": None, "placements": [],
                "status": "transcribed" if r["transcribed"] else "untranscribed",
                "path": _out_rel(md_dir, out_dir, r["extracted"]),
                "transcript_path": _out_rel(md_dir, out_dir, r["transcript"]),
                "_local": r["extracted"]})
            rec["placements"].append(place)
        else:
            unavailable.append({"document": rel, "document_kind": "pdf", "embedded_part": None,
                                "sha16": None, "parts": [], "ext": "",
                                "size_bytes": None, "pixels": list(r["pixels"]),
                                "image_format": "", "undecodable": "", "svg_text_nonempty": None,
                                "placements": [place], "status": "unextracted",
                                "reason": r["reason"] or "出力先未指定のため未抽出"})
    for rec in by_sha.values():
        images.append(_finish(rec, md_dir / rec.pop("_local")))
    return images, unavailable


def collect(rel, ext, stats, md_dir: Path, out_dir: Path, src: Path = None):
    """資料1件分の (転記対象, 転記できないもの)。埋め込みブック内も含む。"""
    if ext == ".png":
        class _E:
            pass
        e = _E()
        e.ext, e.image_format, e.pixels, e.undecodable = ".png", "", None, ""
        data = src.read_bytes()
        probe_image(e, data)
        import hashlib
        rec = {"document": rel, "document_kind": "png", "embedded_part": None,
               "sha16": hashlib.sha256(data).hexdigest()[:16], "parts": [],
               "ext": ".png", "size_bytes": len(data),
               "pixels": list(e.pixels) if e.pixels else None,
               "image_format": e.image_format, "undecodable": e.undecodable,
               "svg_text_nonempty": None,
               "placements": [_placement("単独の画像ファイル", "picture",
                                         flags=["standalone"])],
               "status": "transcribed" if (stats or {}).get("transcribed") else "untranscribed",
               "path": (rel.rsplit("/", 1)[0] + "/" if "/" in rel else "")
                       + f"media/{src.name}/{src.name}",
               "transcript_path": rel + ".transcript.md",
               "source": rel}
        return [_finish(rec, src)], []
    if ext == ".pdf":
        return _pdf_records(rel, stats, md_dir, out_dir)
    if ext == ".pptx":
        images, unavailable = _pptx_records(rel, stats, md_dir, out_dir)
    else:
        images, unavailable = _registry_records(
            rel, ext.lstrip("."), stats.registry, md_dir, out_dir,
            page_size=getattr(stats, "page_size_in", None))
    for book in getattr(stats, "embedded_books", []) or []:
        i, u = _registry_records(rel, ext.lstrip("."), book["registry"], md_dir, out_dir,
                                 embedded_part=book["part"])
        images += i
        unavailable += u
    return images, unavailable


# ------------------------------------------------------------------ 表の出力
def _places_text(rec) -> str:
    locs = [p["location"] for p in rec["placements"]]
    head = "、".join(locs[:3])
    return head + (f" 他{len(locs) - 3}箇所" if len(locs) > 3 else "")


def _size_text(rec) -> str:
    sizes = [p["size_in"] for p in rec["placements"] if p.get("size_in")]
    if not sizes:
        return "不明"
    w, h = max(sizes, key=lambda s: s[0] * s[1])
    return f"{w:.2f}x{h:.2f}in"


def write(out_dir: Path, images, unavailable, documents: int) -> dict:
    order = {"untranscribed": 0, "unchecked": 1, "transcribed": 2}
    images = sorted(images, key=lambda r: (order.get(r["status"], 3), -r["score"]["total"],
                                           r["document"], r["sha16"] or ""))
    for i, r in enumerate([x for x in images if x["status"] != "transcribed"], 1):
        r["rank"] = i
    summary = {"documents": documents,
               "untranscribed": sum(1 for r in images if r["status"] == "untranscribed"),
               "transcribed": sum(1 for r in images if r["status"] == "transcribed"),
               "unchecked": sum(1 for r in images if r["status"] == "unchecked"),
               "unavailable": len(unavailable),
               "undecodable": sum(1 for r in images if r.get("undecodable")),
               "unique_targets": len(images),
               "target_placement_references": sum(len(r.get("placements") or []) for r in images),
               "unavailable_placements": sum(len(r.get("placements") or []) for r in unavailable)}
    atomic_write_json(out_dir / "_image-priority.json",
                      {"method": METHOD, "summary": summary, "images": images,
                       "unavailable": unavailable})

    lines = ["# 画像転記の優先順位表", "",
             "機械的に取れる材料だけの表で、**スコアは重要さや文字の有無の判定ではない**"
             "（OCR は使わず、画像内の文字は読んでいない）。小さなロゴに決定的な文字が"
             "あることも、大きな写真に文字が無いこともある。順序の最終判断と、どこまで"
             "転記するかは用途を知る人間・エージェントが決める。転記しなかった分は"
             "件数と絞り込み基準を報告すること（docs/reading-guide.md）。", "",
             f"画像を収集できた資料 {documents}件（変換失敗・未処理は _convert-report.json） / 未転記 {summary['untranscribed']}件 / "
             f"転記済み {summary['transcribed']}件 / 未確認 {summary['unchecked']}件 / "
             f"転記できない・対象外 {summary['unavailable']}件 / "
             f"うち復号できない形式 {summary['undecodable']}件"
             f"（転記対象は一意バイト列{summary['unique_targets']}件・配置参照"
             f"{summary['target_placement_references']}件。転記できないものの配置は"
             f"{summary['unavailable_placements']}件。配置注記の出現回数を一意画像数と読まない）", "",
             "## スコアの根拠（合計100点）", ""]
    lines += [f"- {k}: {v}" for k, v in METHOD["components"].items()]
    lines += [f"- 限界: {METHOD['limits']}", "", "## 未転記（上から）", ""]
    todo = [r for r in images if r["status"] != "transcribed"]
    if todo:
        lines.append("| 順 | スコア | 資料 | 画像 | 配置 | 大きさ | 画素 | 手がかり | 根拠 |")
        lines.append("|---|---|---|---|---|---|---|---|---|")
        for r in todo:
            c = r["score"]["components"]
            doc = r["document"] + (f"（埋め込み {r['embedded_part']}）" if r.get("embedded_part") else "")
            alt = r["alt_texts"][0][:40] if r.get("alt_texts") else ""
            lines.append("| " + " | ".join(cell_text(x) for x in (
                str(r["rank"]), str(r["score"]["total"]), doc,
                f"`{r.get('path') or r.get('source') or '未抽出'}`",
                _places_text(r) + (f" 代替テキスト「{alt}」" if alt else ""),
                _size_text(r),
                f"{r['pixels'][0]}x{r['pixels'][1]}" if r.get("pixels") else "不明",
                "、".join(r["hints"]) or "-",
                f"配置{c['placement_size']}/画素{c['pixels']}/文字らしさ{c['text_likeness']}"
                f"/文脈{c['context']}/参照{c['coverage']}")) + " |")
    else:
        lines.append("未転記の転記対象画像は無い（下の「転記できない・対象外」は別）。")
    done = [r for r in images if r["status"] == "transcribed"]
    lines += ["", f"## 転記済み（{len(done)}件）", ""]
    lines += [f"- {r['document']}: `{r.get('path') or r.get('source')}` "
              f"（{_places_text(r)}。転記 `{r.get('transcript_path')}`）" for r in done] or ["なし"]
    lines += ["", f"## 転記できない・対象外（{len(unavailable)}件）", "",
              "外部リンク・参照切れ・未抽出（pdf の JBIG2 等）・OLE代替表示や画像レイヤーだけのもの。"
              "未転記0件でもここが非0なら、画像は残っている。", ""]
    lines += [f"- {r['document']}: {_places_text(r)}（{r['reason']}"
              + (f"。{','.join(r['parts'])}" if r.get("parts") else "") + "）"
              for r in unavailable] or ["なし"]
    atomic_write_text(out_dir / "_image-priority.md", "\n".join(lines) + "\n")
    return summary
