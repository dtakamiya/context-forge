"""喪失レポート（最小版）: MDに写せなかった・写しきれていないものを XML から機械的に数える。

`md/_loss.json` と標準出力に出す（変換MD本文には入れない）。各項目は {count, method}。
喪失ゼロは「何も失っていない」ではなく「数えた範囲では無い」という意味（DESIGN.md「喪失レポート」）。
mc:Fallback（mc:Choice と同内容の互換用コピー）内は数えない。
"""
from __future__ import annotations

import re
import zipfile
from collections import Counter
from pathlib import Path
from typing import Dict, Optional

from lxml import etree

from . import embedded, office_media, pptx_media, xlsx_xml

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
WP15 = "http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
URI_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
URI_CHARTEX = "http://schemas.microsoft.com/office/drawing/2014/chartex"


def _embedded_items(z, prefix: str, uris) -> dict:
    """グラフ/SmartArt は文字・参照式・キャッシュを出力済み（embedded.py）。

    count は未出力数。参照（graphicData）とパーツの両方を見て、多い方を母数にする
    （ChartEx は uri が別で、旧版は数え落としていた。参照切れパーツは未出力に数える）。
    埋め込みブックと軸目盛り等の描画文字列は残る喪失として別に数える。
    """
    charts, diagrams = embedded.chart_parts(z, prefix), embedded.diagram_parts(z, prefix)
    refs_c, refs_d = uris[URI_CHART] + uris[URI_CHARTEX], uris[URI_DGM]
    book_parts = []
    for part in charts:
        for e in etree.fromstring(z.read(part)).iter():
            if e.tag.split("}")[1] == "externalData":
                rid = e.get(f"{{{embedded.R}}}id")
                book_parts.append(embedded.rels(z, part).get(rid, ("", f"unresolved:{rid}"))[1])
    books_un, books_out = _book_counts(z, book_parts)
    part_names = [n for n in sorted(z.namelist()) if embedded.is_embed_candidate(n)
                  and embedded.book_status(z, n)[0] in ("xlsx", "too_large")]
    parts_un, parts_out = _book_counts(z, part_names)
    return {
        "charts": _item(max(0, refs_c - len(charts)),
                        "未出力のグラフ参照（参照先パーツが無い分）。output はグラフパーツ数で、"
                        "タイトル等の段落・参照式・キャッシュ値を出力済み。chartex は cx: の件数。"
                        "軸目盛り・データラベルの描画文字列と色・配置は未出力（数えていない）",
                        output=len(charts), references=refs_c,
                        chartex=sum(1 for c in charts if etree.fromstring(z.read(c)).tag.startswith(f"{{{URI_CHARTEX}}}"))),
        "chart_embedded_workbooks": _item(books_un, "未展開のグラフ externalData（埋め込みブック）。"
                                          "output は xlsx として展開した数（キャッシュも別に出力し、"
                                          "食い違いは直さない）。未展開は参照切れ・xlsx でない・上限超過・変換失敗で、"
                                          "理由はMDに書く", output=books_out, total=len(book_parts)),
        "smartart": _item(max(0, refs_d - len(diagrams)),
                          "未出力の SmartArt 参照（データパーツが無い分）。output はデータパーツ数で、"
                          "図形テキストと接続 id 関係を出力済み。描画パーツは同じ文字のコピーのため本文未出力、"
                          "レイアウトの意味は解釈していない",
                          output=len(diagrams), references=refs_d),
        "embedded_workbook_parts": _item(
            parts_un, "未展開の埋め込みブック・パーツ（上限超過・変換失敗。上限超過は中身未確認の"
            "候補を含む）。OLE/グラフの項目が参照数なのに対し、こちらはパッケージ内のパーツ数で、"
            "参照から辿れない孤児やマスタ/コメント内参照だけのブックもここに現れる"
            "（同じパーツへの複数参照は1つ）。output は展開できるパーツ数、理由はMD",
            output=parts_out, total=len(part_names), parts=part_names),
    }
URI_DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
DOCX_STORY = re.compile(r"word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")


def _book_counts(z, parts):
    """(未展開, 展開)。形と上限だけでなく、実際に xlsx 変換できるかで決める（壊れたブックを展開済みにしない）。"""
    out = sum(1 for p_ in parts if embedded.book_convertible(z, p_))
    return len(parts) - out, out


def _ole_item(z, parts, method):
    un, out = _book_counts(z, parts)
    return _item(un, method + "。count は未展開（任意 OLE・参照切れ・上限超過・変換失敗。理由はMD）、"
                 "output は埋め込み xlsx として展開した数", output=out, total=len(parts))


def _ole_parts(z, part_names, tag, rid_attr):
    parts = []
    for name in part_names:
        rels = embedded.rels(z, name)
        for el in _no_fb(list(etree.fromstring(z.read(name)).iter(tag))):
            rid = el.get(rid_attr)
            parts.append(rels.get(rid, ("", f"unresolved:{rid}"))[1])
    return parts


def _item(count: int, method: str, **extra) -> dict:
    return {"count": count, "method": method, **extra}


def _no_fb(els):
    fb = f"{{{MC}}}Fallback"
    return [e for e in els if not any(a.tag == fb for a in e.iterancestors())]


def _count(roots, xpath_tag: str) -> int:
    return sum(len(_no_fb(list(r.iter(xpath_tag)))) for r in roots)


def _graphic_uris(roots) -> Counter:
    c = Counter()
    for r in roots:
        for gd in _no_fb(list(r.iter(f"{{{A}}}graphicData"))):
            c[gd.get("uri", "")] += 1
    return c


def _media(z, prefix: str) -> int:
    return sum(1 for n in z.namelist() if n.startswith(prefix) and not n.endswith("/"))


def _image_items(registry, scope: str) -> dict:
    """docx / xlsx 共通の画像項目。数え方の正本は office_media.py 冒頭の範囲の線引き。"""
    ms = office_media.summary(registry)
    targets = [e for e in registry.entries if e.is_target]
    svgs = [e for e in targets if e.svg_text_total is not None or e.svg_parse_error]
    return {
        "image_transcripts": _item(
            ms["untranscribed"],
            "転記ファイル（<抽出先>/<sha256先頭16>.transcript.md）が無い転記対象画像"
            "（一意バイト列）の数。" + scope +
            "placements は配置数（種類別内訳あり）、unique_media は転記対象の一意バイト列、"
            "unchecked は出力先未指定で未確認。a14:imgLayer・OLE代替表示・外部リンク・参照切れは"
            "母数に入れず別項目/内訳に数える。転記の順序の材料は _image-priority.md / .json", **ms),
        "svg_text_elements": _item(
            sum(e.svg_text_nonempty or 0 for e in svgs),
            "転記対象 SVG（一意バイト列）内の空でない <text> 要素の総数。本文は正本に抽出していない"
            "（pptx と同じ理由）。<text> の無い SVG も文字が無い証明ではない",
            svg_media=len(svgs), parse_failures=sum(1 for e in svgs if e.svg_parse_error)),
        "image_layer_references": _item(
            ms["img_layer_references"],
            "a:blip 拡張 a14:imgLayer の参照数（記録のみで、抽出・転記の対象にしていない）"),
        "image_references_unresolved": _item(
            ms["missing_part_references"] + ms["unresolved_rel_references"] + ms["unreferenced_pictures"],
            "絵を特定できない画像参照/配置の数: 参照先パーツが無い参照＋rels に無い rId の参照＋"
            "表示用参照そのものが無い配置（配置ごとに1つ）",
            missing_part_references=ms["missing_part_references"],
            unresolved_rel_references=ms["unresolved_rel_references"],
            unreferenced_pictures=ms["unreferenced_pictures"],
            external_links=ms["external_links"]),
        "images_not_decodable": _item(
            ms["undecodable"],
            "抽出はしたがそのままでは画素へ復号できない転記対象画像（一意バイト列）の数"
            "（EMF/WMF・HD Photo・壊れた画像等。Pillow のヘッダー判定。転記には Office 等での"
            "描画が別に要る。理由はMDの画像一覧）",
            reasons=dict(Counter(e.undecodable.split("（")[0] for e in targets if e.undecodable))),
        "ole_preview_images": _item(
            ms["ole_preview_placements"],
            "OLE の代替表示プレビュー配置の数（存在・パーツ・大きさはMDに記録するが、抽出・転記の"
            "対象にしていない。任意 OLE の見た目はここにしか無いことがある）"),
        "image_references_out_of_scope": _item(
            ms["out_of_scope_references"],
            "テーマ・スタイル・glossary 等の書式定義や文書部品の中の画像参照"
            "（a:blip / v:imagedata の粗い数。配置として抽出していない）",
            parts=[{"part": p_, "references": n} for p_, n in registry.out_of_scope]),
    }


def _embedded_image_item(stats) -> dict:
    books = getattr(stats, "embedded_books", []) or []
    if not books:
        return {}
    sums = [office_media.summary(b["registry"]) for b in books]
    return {"embedded_book_image_transcripts": _item(
        sum(x["untranscribed"] for x in sums),
        "展開した埋め込みブック内の未転記画像（一意バイト列、ブックごと）の合計。"
        "抽出先は <メディア置き場>/embedded-<ブックのsha256先頭16>/ で、優先順位表にも出る。"
        "未展開のブック・任意 OLE の中身の画像は数えていない",
        books=[{"part": b["part"], "depth": b["depth"], "placements": x["placements"],
                "unique_media": x["unique_media"], "untranscribed": x["untranscribed"],
                "unchecked": x["unchecked"]} for b, x in zip(books, sums)])}


# ------------------------------------------------------------------ docx
def _fields_without_result(roots) -> Counter:
    """結果テキストの無いフィールドを命令の種類別に数える。"""
    out = Counter()
    for r in roots:
        stack = []
        for el in _no_fb(list(r.iter(f"{{{W}}}fldChar", f"{{{W}}}instrText", f"{{{W}}}t", f"{{{W}}}fldSimple"))):
            tag = el.tag.split("}")[1]
            if tag == "fldSimple":
                if not any((t.text or "").strip() for t in el.iter(f"{{{W}}}t")):
                    out[((el.get(f"{{{W}}}instr") or "").split() or ["?"])[0]] += 1
            elif tag == "fldChar":
                kind = el.get(f"{{{W}}}fldCharType")
                if kind == "begin":
                    stack.append({"instr": "", "sep": False, "text": False})
                elif kind == "separate" and stack:
                    stack[-1]["sep"] = True
                elif kind == "end" and stack:
                    f = stack.pop()
                    if not f["text"]:
                        out[(f["instr"].split() or ["?"])[0]] += 1
            elif tag == "instrText" and stack:
                stack[-1]["instr"] += el.text or ""
            elif tag == "t" and (el.text or "").strip():
                for f in stack:
                    if f["sep"]:
                        f["text"] = True
    return out


def docx(path: Path, stats) -> Dict[str, dict]:
    z = zipfile.ZipFile(path)
    story = [n for n in sorted(z.namelist()) if DOCX_STORY.match(n)]
    roots = [etree.fromstring(z.read(n)) for n in story]
    uris = _graphic_uris(roots)
    fields = _fields_without_result(roots)
    unsup = Counter(u.split(" @ ")[0] for u in stats.unsupported)
    return {
        "tracked_changes": _item(0, "未確定の変更履歴要素（挿入・削除・移動・customXml・セル・"
                                 "プロパティ変更・競合。word/*.xml と word/glossary/*.xml、"
                                 "mc:Fallback 除く）。1つでもあれば変換自体を止めるため、変換できた資料では"
                                 "常に0（tools/docx_revisions.py）。track_revisions_setting は"
                                 "settings.xml の記録設定が ON か（ON だけでは止めない）",
                                 track_revisions_setting=bool(getattr(stats, "track_revisions", False))),
        "images": _item(office_media.summary(stats.registry)["placements"] if stats.registry else 0,
                        "画像配置の数（本文・表・テキストボックス・ヘッダー/フッター・脚注・コメント・背景・"
                        "グラフ/SmartArt/描画パーツ。mc:Fallback のコピーは除く）。抽出と転記対応は "
                        "image_transcripts、画像内の文字自体は正本に無い"),
        **(_image_items(stats.registry,
                        "対象は pic・図形/線の塗り・VML画像・文書背景・グラフ/SmartArt/描画パーツ内の参照。")
           if stats.registry else {}),
        **_embedded_image_item(stats),
        "media_files": _item(_media(z, "word/media/"), "word/media/ 配下のファイル数"),
        **_embedded_items(z, "word/", uris),
        "ole_objects": _ole_item(z, _ole_parts(z, story, f"{{{O}}}OLEObject", f"{{{embedded.R}}}id"),
                                 "o:OLEObject の数"),
        "video": _item(_count(roots, f"{{{WP15}}}webVideoPr") + _count(roots, f"{{{A}}}videoFile"),
                       "wp15:webVideoPr（オンラインビデオ）と a:videoFile の数"),
        "unsupported_numbering": _item(sum(unsup.values()), "変換器が採番ラベルを再現できなかった段落数（書式別内訳あり。"
                                       "MD に変換器注記あり）", by_format=dict(unsup)),
        "fields_without_result": _item(sum(fields.values()), "結果テキストの無いフィールド（fldChar begin〜end で separate 後に"
                                       "文字が無いもの、文字の無い fldSimple）。命令の種類別内訳あり", by_type=dict(fields)),
        "hidden_white_text": _item(0, "無印のまま本文化した隠し・白文字。output は変換器行で名指しした"
                                   "隠し文字（w:vanish/w:webHidden）の run 数、white は白文字"
                                   "（w:color=FFFFFF の直接書式）。スタイル継承・テーマ色・背景との"
                                   "組合せで見えない文字は未判定（数えていない）",
                                   output=stats.hidden_runs, white=stats.white_runs),
        "fields": _item(0, "出所不明のまま本文化したフィールド結果。output は命令と保存された結果を"
                        "変換器行に書いたフィールド数（結果は写しで再計算していない）",
                        output=stats.fields),
        "nested_tables": _item(stats.nested_tables, "入れ子表の数（本文・付随パーツ・コメント・テキストボックス）。文字は外側セルまたは"
                               "段落の並びに保持するが、行・列の対応は平文化で失われている（存在・場所・行列数はMDに注記）"),
        "denominators": _item(0, "分母（喪失ではない）: 走査したパーツ・段落・表・メディアの総数。"
                              "各項目の count はこの母数に対する未出力・未展開の数",
                              story_parts=len(story), paragraphs=_count(roots, f"{{{W}}}p"),
                              tables=_count(roots, f"{{{W}}}tbl"), media_files=_media(z, "word/media/")),
        "unanchored_comments": _item(len(stats.comments_unanchored), "本文中に commentReference も commentRangeStart も"
                                     "無く、末尾『アンカー不明』に置いたコメント数", ids=stats.comments_unanchored),
    }


def _pptx_comment_count(z):
    n = 0
    for part in sorted(x for x in z.namelist() if re.match(r"ppt/comments/.*\.xml$", x)):
        try:
            n += sum(1 for e in etree.fromstring(z.read(part)).iter()
                     if e.tag.split("}")[-1] in ("cm", "comment"))
        except Exception:
            continue
    return n


# ------------------------------------------------------------------ pptx
def _endpoint_item(eps, method) -> dict:
    return _item(len(eps), method,
                 with_candidate=sum(1 for e in eps if e.cands),
                 tie=sum(1 for e in eps if e.tie),
                 no_candidate=sum(1 for e in eps if not e.cands),
                 arrowhead_ends=sum(1 for e in eps if e.has_head))


def _pptx_stats_items(stats) -> Dict[str, dict]:
    from .pptx_geom import CAND_MAX_IN, TIE_MARGIN_IN
    rule = (f"候補=外接矩形まで{CAND_MAX_IN}インチ以内（内部は0）の図形、拮抗=1位との距離差{TIE_MARGIN_IN}インチ以内に"
            "2つ以上。with_candidate+no_candidate=count、tie は with_candidate の内数、arrowhead_ends は矢尻のある端の数")
    ms = pptx_media.summary(stats.media)
    out = {
        "connector_open_endpoints": _endpoint_item(stats.open_ends, "接続情報(stCxn/endCxn)の無いコネクタ端点の数（1本で最大2。非表示・位置不明のコネクタは除く）。"
                                                   + rule),
        "arrow_shape_endpoints": _endpoint_item(stats.arrow_shape_ends, "矢印オートシェイプ（rightArrow等）の端点の数。"
                                                "接続情報は元々無い。" + rule),
        "arrow_shapes_undetermined": _item(stats.arrow_shapes_undetermined, "端点・向きを計算していない矢印図形"
                                           "（曲線・円弧・U字・折れ・四方向等）の数"),
        "slides_without_detected_lanes": _item(
            stats.slides - stats.lane_slides,
            "幾何条件（幅70%以上の文字なし矩形＋左端に接する同高の見出し）でレーンを検出できなかったスライド数。"
            "レーンが無いことの証明ではない（表の格子・見出し帯だけの列レイアウトは対象外。docs/stage2-pptx-2026-12-11.md）。"
            "MD本文には毎スライド書かず、ここにだけ数える",
            slides=stats.slides, lane_slides=stats.lane_slides, lanes=stats.lanes),
    }
    out["image_transcripts"] = _item(
        ms["untranscribed"],
        "転記ファイル（<抽出先>/<sha256先頭16>.transcript.md）が無い、表示用（a:blip/@r:embed と "
        "asvg:svgBlip/@r:embed）の埋め込み画像メディアの数（同じバイト列は1つ。1配置に両方あれば両方数える"
        "ので、同じ絵の代替表現が二重に数えられることがある）。pictures は p:pic 配置数、"
        "unique_media は表示用の一意バイト列、unchecked は出力先未指定で未確認。"
        "a14:imgLayer・外部リンク・参照切れは母数に入れず別項目/内訳に数える", **ms)
    svgs = [md for md in stats.media if md.svg_text_total is not None or md.svg_parse_error]
    out["svg_text_elements"] = _item(
        sum(md.svg_text_nonempty or 0 for md in svgs),
        "表示用 SVG メディア（一意バイト列）内の、空でない <text> 要素の総数。本文は正本に抽出していない"
        "（表示/非表示・tspan・textPath・CSS を解釈しないまま出すと見えている文字と言えず、検証器にも"
        "同じ定義が要るため。転記の対象で、次段課題）。配置数では数えていない。"
        "<text> の無い SVG（輪郭化された文字・アイコン）も文字が無い証明ではない",
        svg_media=len(svgs), svg_media_with_text=sum(1 for md in svgs if md.svg_text_nonempty),
        text_elements_total=sum(md.svg_text_total or 0 for md in svgs),
        parse_failures=sum(1 for md in svgs if md.svg_parse_error))
    out["image_layer_references"] = _item(
        ms["img_layer_references"],
        "a:blip 拡張 a14:imgLayer の参照数（表示用メディアとは別の画像レイヤー。パーツ名と参照箇所は"
        "正本の画像一覧に記録するが、抽出・転記の対象にしていない）",
        unique_media=ms["img_layer_unique_media"])
    out["image_references_unresolved"] = _item(
        ms["missing_part_references"] + ms["unresolved_rel_references"] + ms["unreferenced_pictures"],
        "絵を特定できない画像参照/配置の数: 参照先パーツが無い参照＋スライドの rels に無い rId の参照＋"
        "表示用参照（a:blip / asvg:svgBlip）そのものが無い配置（配置ごとに1つ。図形idでは集約しない）",
        missing_part_references=ms["missing_part_references"],
        unresolved_rel_references=ms["unresolved_rel_references"],
        unreferenced_pictures=ms["unreferenced_pictures"])
    out["images_not_decodable"] = _item(
        ms.get("undecodable", 0),
        "抽出はしたがそのままでは画素へ復号できない表示用画像（一意バイト列）の数"
        "（EMF/WMF・HD Photo・壊れた画像等。Pillow のヘッダー判定）")
    out.update(_embedded_image_item(stats))
    return out


def pptx(path: Path, stats=None) -> Dict[str, dict]:
    z = zipfile.ZipFile(path)
    names = z.namelist()
    slide_names = [n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)]
    slides = [etree.fromstring(z.read(n)) for n in slide_names]
    masters = [etree.fromstring(z.read(n)) for n in names
               if re.match(r"ppt/(slideMasters/slideMaster|slideLayouts/slideLayout)\d+\.xml$", n)]
    uris = _graphic_uris(slides)
    both = half = none = 0
    for cx in _no_fb([c for s in slides for c in s.iter(f"{{{P}}}cxnSp")]):
        ends = sum(1 for t in ("stCxn", "endCxn") if cx.find(f".//{{{A}}}{t}") is not None)
        both, half, none = both + (ends == 2), half + (ends == 1), none + (ends == 0)
    master_text = 0
    for m in masters:
        for el in _no_fb(list(m.iter(f"{{{P}}}sp", f"{{{P}}}cxnSp", f"{{{P}}}graphicFrame"))):
            if el.find(f".//{{{P}}}ph") is not None:
                continue
            target = el.find(f".//{{{A}}}tbl") if el.tag == f"{{{P}}}graphicFrame" else el.find(f"{{{P}}}txBody")
            if target is not None and any((t.text or "").strip() for t in target.iter(f"{{{A}}}t")):
                master_text += 1
    pics = _no_fb([e for sl in slides for e in sl.iter(f"{{{P}}}pic")])
    ole_pics = sum(1 for e in pics if any(a.tag == f"{{{P}}}oleObj" for a in e.iterancestors()))
    placements = pptx_media.summary(stats.media)["pictures"] if stats is not None else None
    # スライド上の p:pic 以外（図形/線の塗り・背景・マスタ/レイアウト・ノート・テーマ・
    # グラフ/SmartArt）は既存の転記対象に入れていない。黙って落とさず参照数を残す
    out_scope = sum(1 for sl in slides for e in _no_fb(list(sl.iter(f"{{{A}}}blip")))
                    if not any(a.tag == f"{{{P}}}pic" for a in e.iterancestors()))
    out_parts = []
    for n in sorted(names):
        if re.match(r"ppt/(slideMasters|slideLayouts|notesSlides|notesMasters|handoutMasters|theme|charts|diagrams|drawings|comments)/[^/]+\.xml$", n):
            try:
                c = office_media.count_references(etree.fromstring(z.read(n)))
            except Exception:
                continue
            if c:
                out_parts.append({"part": n, "references": c}); out_scope += c
    return {
        "images": _item(len(pics), "スライド XML 上の p:pic の数（mc:Fallback 除く。画像内の文字は出力されない）。"
                        "image_transcripts.pictures は図形配置として歩いた数で、差"
                        "（difference_from_picture_placements）は通常 OLE のプレビュー画像"
                        "（ole_preview_pictures）など配置として出ない p:pic",
                        ole_preview_pictures=ole_pics, picture_placements=placements,
                        difference_from_picture_placements=None if placements is None else len(pics) - placements),
        "media_files": _item(_media(z, "ppt/media/"), "ppt/media/ 配下のファイル数"),
        "image_references_out_of_scope": _item(
            out_scope,
            "転記対象（スライド上の p:pic）以外の画像参照の粗い数: スライドの図形/線の塗り・背景等"
            "（p:pic の外の a:blip）＋マスタ/レイアウト・ノート・テーマ・グラフ/SmartArt パーツ内の"
            "a:blip / v:imagedata。メディア自体はMD画像一覧の末尾に列挙するが抽出していない",
            parts=out_parts),
        "connectors_unconnected": _item(none, "p:cxnSp のうち stCxn も endCxn も無いもの（接続先が不明）"),
        "connectors_half_connected": _item(half, "p:cxnSp のうち片端だけ接続のもの"),
        "connectors_connected": _item(both, "参考: 両端接続の p:cxnSp（喪失ではない）"),
        **_embedded_items(z, "ppt/", uris),
        "ole_objects": _ole_item(z, _ole_parts(z, slide_names, f"{{{P}}}oleObj", f"{{{embedded.R}}}id"),
                                 "p:oleObj の数"),
        "video_audio": _item(_count(slides, f"{{{A}}}videoFile") + _count(slides, f"{{{A}}}audioFile"),
                             "a:videoFile と a:audioFile の数"),
        "master_layout_ole_objects": _item(_count(masters, f"{{{P}}}oleObj"),
                                           "スライドマスタ/レイアウト上の p:oleObj（mc:Fallback 除く）。"
                                           "スライド上の OLE とは別に数える。配置・progId 等の事実はMDに出さないが、"
                                           "埋め込み xlsx のブック自体は参照から辿れないブックとして末尾に展開されうる"
                                           "（embedded_workbook_parts）。任意 OLE の中身は未転記"),
        "master_layout_text_shapes": _item(0, "未出力のマスタ/レイアウト文字。output はプレースホルダでない"
                                           "文字入りの図形・コネクタ・表の数で、文字をパーツごとに末尾へ出力済み"
                                           "（どのスライドに描画されるかは言わない）", output=master_text),
        "comments": _item(_pptx_comment_count(z), "ppt/comments/ のコメント数（件数だけMDに記録し、"
                          "本文・作者・アンカーは未転記）"),
        "denominators": _item(0, "分母（喪失ではない）: スライド・マスタ/レイアウト・メディア・図形の総数",
                              slides=len(slides), masters_layouts=len(masters),
                              media_files=_media(z, "ppt/media/"),
                              shapes=sum(_count([sl], f"{{{P}}}{t}") for sl in slides
                                         for t in ("sp", "cxnSp", "pic", "graphicFrame", "oleObj"))),
        **(_pptx_stats_items(stats) if stats is not None else {}),
    }


def _other_font(book, cell_el) -> bool:
    s = cell_el.get("s")
    if s is None or not s.isdigit() or int(s) >= len(book.cell_xfs):
        return False
    fid = book.cell_xfs[int(s)].get("fontId", "0")
    if not fid.isdigit() or int(fid) >= len(book.fonts):
        return False
    font = book.fonts[int(fid)]
    return any((e := font.find(f"{{{S}}}{t}")) is not None and e.get("val") not in ("0", "false", "none")
               for t in ("b", "i", "strike", "u"))


# ------------------------------------------------------------------ xlsx
def xlsx(path: Path, stats=None) -> Dict[str, dict]:
    z = zipfile.ZipFile(path)
    names = z.namelist()
    book = xlsx_xml.BookXml(path)
    sheets = list(book.sheets.values())
    drawings = [etree.fromstring(z.read(n)) for n in names if re.match(r"xl/drawings/drawing\d+\.xml$", n)]
    cells = [c for sh in sheets for c in book.cells(sh).values()]
    solid = [(c, book.solid_fill_token(c)) for c in cells]
    solid = [(c, t) for c, t in solid if t]
    empty_fill = sum(1 for c, _ in solid if book.is_empty(c))
    dv = [d for sh in sheets for d in sh.iter(f"{{{S}}}dataValidation")]
    cf = [b for sh in sheets for b in sh.iter(f"{{{S}}}conditionalFormatting")]
    ext = lambda tag: sum(len(list(sh.iter(f"{{{xlsx_xml.X14}}}{tag}"))) for sh in sheets)
    titles = [d for d in book.defined_names if d["name"] == "_xlnm.Print_Titles"]
    shape_text = sum(1 for d in drawings for tag in ("sp", "cxnSp") for sp in d.iter(f"{{{XDR}}}{tag}")
                     if any((t.text or "").strip() for t in sp.iter(f"{{{A}}}t")))
    threaded = sum(len(list(etree.fromstring(z.read(n)).iter(
        "{http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments}threadedComment")))
        for n in names if re.match(r"xl/threadedComments/.*\.xml$", n))
    return {
        "images": _item(office_media.summary(stats.registry)["placements"]
                        if stats is not None and stats.registry else _count(drawings, f"{{{XDR}}}pic"),
                        "画像配置の数（描画 pic・図形/線の塗り・シート背景・ヘッダー/フッターやコメントの"
                        "VML・セル内画像・グラフ/描画パーツ。mc:Fallback のコピーは除く。"
                        "変換統計が無い単独呼び出しでは描画パーツ上の xdr:pic 数だけ）。"
                        "抽出と転記対応は image_transcripts、画像内の文字自体は正本に無い"),
        **(_image_items(stats.registry,
                        "対象は描画 pic・図形/線の塗り・シート背景・VML画像・セル内画像（richData、"
                        "セル対応は未解析）・グラフ/描画パーツ内の参照。")
           if stats is not None and stats.registry else {}),
        **(_embedded_image_item(stats) if stats is not None else {}),
        "media_files": _item(_media(z, "xl/media/"), "xl/media/ 配下のファイル数"),
        **_embedded_items(z, "xl/", _graphic_uris(drawings)),
        "drawing_text_shapes": _item(0, "未出力の描画図形文字。output は文字入り図形 xdr:sp / xdr:cxnSp の数で、"
                                     "文字とアンカーを出力済み（文字なし図形・コネクタは数だけ）", output=shape_text),
        "ole_objects": _ole_item(z, _ole_parts(z, list(book.sheet_parts.values()),
                                               f"{{{S}}}oleObject", f"{{{embedded.R}}}id"),
                                 "シートの oleObject の数（progId・パーツはMDに記録）"),
        "font_colors": _item(0, "未出力の文字色。output は既定書式と違う文字色をタグに書いた、値・数式の"
                             "ある明示セル数、rich_runs は部分文字色の run 数、white はうち白文字セル数。"
                             "empty_colored_cells は値なしの色つきセル（コメントだけのセルはタグが出るが"
                             "こちらに含む）。行・列の既定書式だけのセル（c 要素なし）は数えていない",
                             output=sum(1 for c in cells if book.font_color_token(c) and not book.is_empty(c)),
                             rich_runs=sum(len(book.rich_color_runs(c)) for c in cells),
                             white=sum(1 for c in cells if not book.is_empty(c)
                                       and (book.font_color_token(c) or "").startswith("FFFFFF")),
                             empty_colored_cells=sum(1 for c in cells
                                                     if book.font_color_token(c) and book.is_empty(c))),
        "other_text_formatting": _item(
            sum(1 for c in cells if _other_font(book, c)),
            "太字・斜体・取り消し線・下線のいずれかがある明示セル数（文字色以外はMDに出していない。"
            "フォント名・大きさも出していないが数えていない）"),
        "denominators": _item(0, "分母（喪失ではない）: シート・明示セル・描画パーツ・メディアの総数",
                              sheets=len(sheets), explicit_cells=len(cells),
                              drawings=len(drawings), media_files=_media(z, "xl/media/")),
        "hyperlinks": _item(sum(len(list(sh.iter(f"{{{S}}}hyperlink"))) for sh in sheets),
                            "セルハイパーリンクの数（表示文字はセル値として出るが、リンク先は出力されない）"),
        "threaded_comments": _item(threaded, "スレッドコメント（xl/threadedComments）の数（通常のセルコメントは出力するが、"
                                   "こちらは未対応）"),
        "empty_filled_cells": _item(0, "未出力の値なし solid 塗りセル（明示セルのみ。空文字列セルを含む）。"
                                    "cells は出力済み（行表現のタグ、またはシート末尾の矩形集約）", cells=empty_fill),
        "default_style_solid_fills": _item(sum(book.default_solid_styles(sh) for sh in sheets),
                                           "solid 塗りの行・列既定書式の数（セル数ではない。XMLに c 要素の無いセルへの"
                                           "塗りは出力されない）"),
        "non_solid_filled_cells": _item(sum(1 for c in cells if book.fill_pattern(c) not in (None, "none", "solid")),
                                        "solid 以外のパターン塗り（斜線・網掛け等）の明示セル数（塗りは出力されない）"),
        "fill_colors_without_rrggbb": _item(sum(1 for _, t in solid if not re.match(r"[0-9A-F]{6}", t)),
                                            "solid 塗りだが RRGGBB に解決できないセル数（theme欠落・システム色・auto等。"
                                            "元の指定自体はMDに残す）"),
        "data_validations": _item(0, "未出力のデータ検証。標準（output / list_type）と拡張 x14（x14_output。"
                                  "シート跨ぎリスト等）の両方を式・メッセージ含め出力済み",
                                  output=len(dv), list_type=sum(1 for d in dv if d.get("type") == "list"),
                                  x14_output=ext("dataValidation")),
        "conditional_formats": _item(ext("conditionalFormatting"),
                                     "未出力の条件付き書式＝拡張（x14:conditionalFormatting）。標準分はルール・式・dxfの"
                                     "塗り/文字色を出力済みだが評価はしておらず、dxfの罫線等の詳細は要素名のみ"
                                     "（output_blocks / output_rules）",
                                     output_blocks=len(cf),
                                     output_rules=sum(len(b.findall(f"{{{S}}}cfRule")) for b in cf)),
        "print_titles": _item(0, "未出力の印刷タイトル。output は出力済みの定義名 _xlnm.Print_Titles、"
                              "print_areas は _xlnm.Print_Area", output=len(titles),
                              print_areas=sum(1 for d in book.defined_names if d["name"] == "_xlnm.Print_Area")),
    }


# ------------------------------------------------------------------ pdf
def pdf(stats) -> Dict[str, dict]:
    """変換時の統計（pdf_md.PdfStats）から。数え方は各 method。"""
    imgs = stats.images
    extracted = {r["extracted"]: r for r in imgs if r["extracted"]}
    return {
        "pages_without_text": _item(
            len(stats.textless_pages),
            "テキスト層の文字（空白以外）が無いページ数（白紙・スキャン・全面画像・輪郭化。"
            "全ページなら変換自体を no_text_layer の失敗にする）。OCR はしていない",
            pages=stats.textless_pages, total_pages=stats.pages),
        "unmapped_chars": _item(
            sum(stats.undefined.values()),
            "ToUnicode 等で Unicode に対応付けられず U+FFFD で出した文字数（フォント別）。"
            "検証の文字多重集合からも U+FFFD は除くため、この数が正しさの上限を決める",
            by_font=dict(stats.undefined), control_chars=stats.control_chars,
            private_use_chars=stats.private_use_chars),
        "image_transcripts": _item(
            sum(1 for r in extracted.values() if r["transcribed"] is False),
            "転記ファイルが無い抽出画像（一意バイト列）の数。placements は配置数。"
            "抽出できなかった画像はここに埋めず unextracted_images に別に数える"
            "（内訳にだけあると count と標準出力の要約から消え、『喪失なし』に見えるため）。"
            "CMYK は RGB へ近似変換、SMask 等の合成はしない",
            placements=len(imgs), unique_extracted=len(extracted),
            unextracted=sum(1 for r in imgs if r["reason"])),
        "unextracted_images": _item(
            sum(1 for r in imgs if r["reason"]),
            "理由つきで抽出できなかった画像配置の数（JBIG2・JPEG2000・CCITT・マスク・"
            "色空間の再現が保証できないもの・画像1件の画素/バイト数上限超過等）。"
            "上限超過でも資料全体は失敗にせず、その画像だけ未抽出にする。"
            "画像内の文字は転記の足場ごと無い（別ツールでの抽出や目視が要る）",
            reasons=dict(Counter(r["reason"] for r in imgs if r["reason"]))),
        "vector_graphics": _item(
            sum(stats.vectors.values()),
            "ベクタ描画（線・矩形・曲線。罫線・矢印・枠を含む）の数。再現していないので、"
            "表の格子やフローの矢印の関係は MD に無い（座標つき描画行と画像転記で補う）",
            by_kind=dict(stats.vectors)),
        "hidden_or_offpage_chars": _item(
            stats.white_chars + stats.invisible_chars + stats.outside_chars,
            "参考: 白文字・不可視（Tr 3）・ページ外の文字の合計（重複あり。MD にはタグつきで出力済み。"
            "クリッピング・レイヤーの表示状態・重なりは解釈していないため、見えていない文字は他にもありうる）",
            white=stats.white_chars, invisible=stats.invisible_chars, outside=stats.outside_chars,
            vertical=stats.vertical_chars, rotated=stats.rotated_chars),
        "annotation_appearances": _item(
            stats.annotation_appearances,
            "見た目（AP）を持つ注釈の数。Contents 等は出力済みだが、AP の中の文字・スタンプは"
            "ページ本文に無く未出力。annotations / links / outlines / fields は出力済み件数",
            annotations=stats.annotations, links=stats.links,
            outlines=stats.outlines, fields=stats.fields),
        "attachments": _item(
            len(stats.attachments), "埋め込みファイルの数（名前・バイト数のみ記録し、展開していない）",
            files=stats.attachments),
        "scripts_and_actions": _item(
            stats.javascript + stats.actions,
            "JavaScript と自動実行アクション（OpenAction/AA）の数（実行していない）",
            javascript=stats.javascript, actions=stats.actions, xfa=stats.xfa,
            signatures=stats.signatures, layers=stats.layers, xmp=stats.xmp,
            struct_tree=stats.struct_tree),
        "parse_warnings": _item(
            len(stats.parse_warnings) + len(stats.structure_errors),
            "抽出ライブラリの警告と、構造（注釈等）を読めなかった部分の数。"
            "多い資料は抽出が部分的に壊れている可能性がある",
            examples=(stats.parse_warnings + stats.structure_errors)[:5]),
        "reading_order": _item(
            0, "数えられない喪失の明記: 読み順は幾何の近似（多段組みは行ごとに混ざる）、"
            "段落・表のセル・見出し・ヘッダー/フッターの区別、書式（フォント名・太字・色の意味）、"
            "タグ付き構造ツリーの順序は写していない。0 は『喪失なし』ではない",
            chars=stats.chars, lines=stats.lines,
            encrypted_empty_password=stats.encrypted_empty_password),
    }


def report(path: Path, stats=None) -> Optional[Dict[str, dict]]:
    ext = path.suffix.lower()
    if ext == ".docx":
        return docx(path, stats)
    if ext == ".pptx":
        return pptx(path, stats)
    if ext == ".xlsx":
        return xlsx(path, stats)
    if ext == ".pdf":
        return pdf(stats)
    if ext == ".png":
        done = bool((stats or {}).get("transcribed")) if isinstance(stats, dict) else False
        return {"image_transcripts": _item(
            0 if done else 1,
            "単独 png の未転記（転記ファイルが無ければ資料全体が文字起こしされていない）。"
            "転記済みでも視覚読み取りで、機械検証の対象外", transcribed=done)}
    return None


def summary_line(name: str, items: Dict[str, dict]) -> str:
    nz = [f"{k}={v['count']}" for k, v in items.items() if v["count"] and k != "connectors_connected"]
    ep = items.get("connector_open_endpoints")
    if ep and ep["count"]:
        nz.append(f"（未接続端点: 候補あり{ep['with_candidate']}/うち拮抗{ep['tie']}/候補なし{ep['no_candidate']}）")
    return f"{name}: " + (", ".join(nz) if nz else "数えた範囲では喪失なし")
