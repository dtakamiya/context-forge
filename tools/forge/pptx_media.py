"""pptx の画像（p:pic）を抽出して一覧化し、エージェントの転記ファイルとの対応を取る。

参照の種類（pptx_model._pic_refs）と扱い:
- 表示用 a:blip / asvg:svgBlip: 両方ある配置でも片方に決めず**両方抽出**し、転記置き場も
  メディア（バイト列）ごとに別々に持つ。SVG と互換用ラスターが同じ内容とは限らず
  （片方だけ古い・切れていることがありうる）、表示優先を決める根拠も変換器には無いため。
  代償として同じ絵の代替表現が転記対象として二重に数えられることがある（喪失レポートの
  method に明記。転記するエージェントが見比べてよいが、変換器は同一と断定しない）。
- a14:imgLayer（blip 拡張の画像レイヤー）: パーツ名と参照箇所は記録するが、抽出・転記の
  対象にしない（表示用メディアではなく、HD Photo 等はそのままでは読めないこともある）。
  同じバイト列が表示用としても参照されていれば、表示用として抽出する。
- 外部リンク・参照先パーツ欠落・rels に無い rId・表示用参照そのものが無い配置は、
  それぞれ区別して記録する。表示用参照の無い配置は配置ごとに1項目にする
  （図形idが同じという理由で別のスライドの配置を集約しない）。

- 抽出先は `<media_dir>/<sha256先頭16><拡張子>`。同じバイト列のメディアは1ファイルにまとめ、
  参照（スライド・図形id・参照の種類）の一覧で関係を残す。ファイル名がハッシュなので元のパーツ名でパスを作らない。
- 転記は `<media_dir>/<sha256先頭16>.transcript.md` をエージェントが書く（変換器は書かない・上書きしない）。
  転記は視覚読み取りであり機械抽出ではないので、正本MDには取り込まず、存在の有無と相対パスだけを示す
  （DESIGN.md 原則9。正本の忠実度検証＝欠落0・余分0 を壊さないため）。
- SVG 内の <text> は機械で読める文字だが、正本へは出さず件数だけ数える（判断根拠は
  DESIGN.md「画像内文字」/ docs/stage2-pptx-2026-12-11.md。表示/非表示・tspan・textPath・
  CSS の解釈なしに出すと「見えている文字」と言えず、検証器側にも同じ定義を持たせる必要がある）。
"""
from __future__ import annotations

import hashlib
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree

TRANSCRIPT_SUFFIX = ".transcript.md"
_SAFE_EXT = re.compile(r"^\.[A-Za-z0-9]{1,8}$")
DISPLAY_ROLES = ("a:blip", "a:blip(r:link)", "asvg:svgBlip")
LAYER_ROLE = "a14:imgLayer"
_ROLE_ORDER = {r: i for i, r in enumerate(DISPLAY_ROLES + (LAYER_ROLE,))}
_SVG_NS = "http://www.w3.org/2000/svg"


@dataclass
class Media:
    part: str                       # ppt/media/imageN.png（外部は external:URL、未解決は unresolved:rId、参照なしは説明文）
    status: str = "embedded"        # embedded | external | missing_part | unresolved_rel | no_reference
    parts: list = field(default_factory=list)  # 同じバイト列を持つ全パーツ名
    sha16: str = ""
    ext: str = ""
    refs: list = field(default_factory=list)   # [(スライド番号, Shape, 参照の種類|None)]
    rel_path: str = ""              # MD からの相対パス（抽出したときだけ）
    transcript_rel: str = ""        # 転記ファイルの相対パス（置き場。存在有無は transcribed）
    transcribed: bool = None        # None = 出力先未指定で確認していない
    svg_text_total: int = None      # SVG の <text> 要素数（SVGでない/読めないとき None）
    svg_text_nonempty: int = None   # うち文字のあるもの
    svg_parse_error: bool = False
    size_bytes: int = 0
    image_format: str = ""          # Pillow が判定した形式（SVG は "SVG"）
    pixels: tuple = None
    undecodable: str = ""           # そのままでは画素へ復号できない理由（EMF/WMF 等）

    @property
    def external(self):
        return self.status == "external"

    @property
    def roles(self):
        return {r for _, _, r in self.refs if r}

    @property
    def is_display(self):
        """表示用（a:blip / asvg:svgBlip）として参照されているか。抽出・転記の母数はこれ。"""
        return bool(self.roles & set(DISPLAY_ROLES))


def collect(path: Path, slides, media_dir: Path = None, rel_prefix: str = "") -> list:
    """全スライドの p:pic をメディア単位にまとめる。media_dir があれば表示用を抽出し転記の有無も見る。"""
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    by_key, order, cache = {}, [], {}

    def entry(key, make):
        if key not in by_key:
            by_key[key] = make()
            order.append(key)
        return by_key[key]

    for sl in slides:
        for s in sl.shapes:
            if s.kind != "pic":
                continue
            if not any(r in DISPLAY_ROLES for r, _ in s.media_refs):
                # 配置ごとに1項目（id はスライド内でしか一意でない。集約すると別の絵が混ざる）
                md = entry(("no_reference", sl.index, s.z),
                           lambda sl=sl, s=s: Media(part=f"(表示用参照なし スライド{sl.index} id={s.id})",
                                                    status="no_reference"))
                md.refs.append((sl.index, s, None))
            for role, target in s.media_refs:
                if target.startswith("external:"):
                    md = entry(target, lambda t=target: Media(part=t, status="external"))
                elif target.startswith("unresolved:"):
                    # rId はスライドごとの名前空間なのでスライドを分ける
                    md = entry((sl.index, target), lambda t=target: Media(part=t, status="unresolved_rel"))
                elif target not in names:
                    md = entry(("missing", target), lambda t=target: Media(part=t, status="missing_part"))
                else:
                    if target not in cache:
                        data = z.read(target)
                        cache[target] = (hashlib.sha256(data).hexdigest(), data)  # 内部キーは全長（先頭16の衝突で混ぜない）
                    sha, _ = cache[target]

                    def make(t=target, sha=sha):
                        ext = Path(t).suffix.lower()
                        md = Media(part=t, sha16=sha[:16],
                                   ext=ext if _SAFE_EXT.match(ext) else ".bin",
                                   size_bytes=len(cache[t][1]))
                        probe_image(md, cache[t][1])
                        return md
                    md = entry(sha, make)
                    if target not in md.parts:
                        md.parts.append(target)
                md.refs.append((sl.index, s, role))
    out = [by_key[k] for k in order]
    for md in out:                       # 役割が全部そろってから決める（レイヤーが先に現れることがある）
        if md.status != "embedded":
            continue
        if md.is_display and _is_svg(md):
            _count_svg_text(md, cache[md.part][1])
        if md.is_display:
            _store(md, cache[md.part][1], media_dir, rel_prefix)
    return out


def probe_image(e, data: bytes):
    """形式と画素数をヘッダーだけで見る（全画素は復号しない）。

    EMF/WMF は Pillow が大きさだけ読めても画素への復号ができない（loader が無い）。
    壊れた画像・未知の形式も理由を残す。SVG は XML として別に扱う。
    """
    head = data[:512].lstrip()
    if e.ext == ".svg" or (head.startswith(b"<") and b"<svg" in data[:4096]):
        e.image_format = "SVG"
        return
    try:
        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            fmt, size = im.format or "", im.size
    except Exception as ex:
        e.undecodable = f"画像として判定できない（{type(ex).__name__}。EMF/WMF/HD Photo・壊れた画像等）"
        return
    e.image_format = fmt
    if fmt == "WMF" or e.ext in (".emf", ".wmf"):
        e.undecodable = "EMF/WMF（ベクタ形式。Pillow で画素へ復号できない。Office 等で描画して確認する）"
        return
    e.pixels = tuple(size)

def _is_svg(md: Media) -> bool:
    return "asvg:svgBlip" in md.roles or any(p.lower().endswith(".svg") for p in md.parts)


def _count_svg_text(md: Media, data: bytes):
    """SVG の <text> 要素数だけ数える（本文は取り出さない）。外部実体・DTD は読まない。"""
    try:
        root = etree.fromstring(data, parser=etree.XMLParser(
            resolve_entities=False, no_network=True, load_dtd=False, dtd_validation=False))
    except etree.XMLSyntaxError:
        md.svg_parse_error = True
        return
    texts = [e for e in root.iter() if isinstance(e.tag, str)
             and etree.QName(e).localname == "text" and etree.QName(e).namespace in (_SVG_NS, None)]
    md.svg_text_total = len(texts)
    md.svg_text_nonempty = sum(1 for e in texts if "".join(e.itertext()).strip())


def _store(md: Media, data: bytes, media_dir: Path, rel_prefix: str):
    if media_dir is None:
        return
    media_dir.mkdir(parents=True, exist_ok=True)
    dest = media_dir / (md.sha16 + md.ext)
    if not dest.exists() or dest.read_bytes() != data:
        dest.write_bytes(data)   # ハッシュ名でも中身が違えば（壊れた既存等）書き直す
    md.rel_path = f"{rel_prefix}{dest.name}"
    md.transcript_rel = f"{rel_prefix}{md.sha16}{TRANSCRIPT_SUFFIX}"
    tr = media_dir / (md.sha16 + TRANSCRIPT_SUFFIX)
    md.transcribed = tr.exists() and bool(tr.read_text(encoding="utf-8", errors="replace").strip())   # 空・空白だけは転記済みにしない


def by_shape(media_list) -> dict:
    """(スライド番号, 図形id) -> [(参照の種類|None, Media)]（a:blip → svgBlip → imgLayer の順）"""
    out = {}
    for md in media_list:
        for si, s, role in md.refs:
            out.setdefault((si, s.id), []).append((role, md))
    for v in out.values():
        v.sort(key=lambda t: _ROLE_ORDER.get(t[0], -1))
    return out


def status_text(md: Media) -> str:
    if md.status == "no_reference":
        return "表示用メディア参照が無い（a:blip/@r:embed・@r:link も asvg:svgBlip も無い）。抽出・転記の対象なし"
    if md.external:
        return f"外部リンク画像={md.part[len('external:'):]}（ファイルに埋め込まれていない。抽出・転記の対象外）"
    if md.status == "unresolved_rel":
        return f"参照先が解決できない（{md.part[len('unresolved:'):]} がこのスライドの rels に無い）"
    if md.status == "missing_part":
        return f"メディアが見つからない（参照先パーツ {md.part} が無い）"
    base = f"メディア={','.join(md.parts or [md.part])} sha256先頭16={md.sha16}"
    if md.pixels:
        base += f" {md.pixels[0]}x{md.pixels[1]}画素"
    if md.undecodable:
        base += f"; {md.undecodable}"
    if md.svg_parse_error:
        base += "; SVGをXMLとして読めなかった（<text>要素数は未計数）"
    elif md.svg_text_total is not None:
        base += (f"; SVG内<text>要素={md.svg_text_total}（うち空でない{md.svg_text_nonempty}。"
                 "本文は正本に抽出していない。転記の対象）")
    if not md.is_display:
        return base + "; blip拡張の画像レイヤー参照のため抽出・転記の対象外（記録のみ）"
    if not md.rel_path:
        return base + "; 抽出先=未抽出（出力先が指定されていない）"
    tr = (f"転記あり={md.transcript_rel}（エージェントの視覚読み取り。機械抽出ではなく検証対象外。正本には取り込まない）"
          if md.transcribed else f"転記なし（置き場={md.transcript_rel}）")
    return f"{base}; 抽出先={md.rel_path}; {tr}"


def ref_text(role, md: Media) -> str:
    return (f"画像参照[{role}]: " if role else "") + status_text(md)


def summary(media_list) -> dict:
    """unique_media 等の母数は表示用（a:blip / asvg:svgBlip）の埋め込みメディア。"""
    emb = [md for md in media_list if md.status == "embedded" and md.is_display]
    layers = [md for md in media_list if md.status == "embedded" and LAYER_ROLE in md.roles]
    refs = [(si, s, r, md) for md in media_list for si, s, r in md.refs]
    return {
        "pictures": len({(si, s.z) for si, s, _, _ in refs}),
        "media_references": sum(1 for _, _, r, _ in refs if r),
        "display_references": sum(1 for _, _, r, _ in refs if r in DISPLAY_ROLES),
        "svg_references": sum(1 for _, _, r, _ in refs if r == "asvg:svgBlip"),
        "unique_media": len(emb),
        "unique_svg_media": sum(1 for md in emb if _is_svg(md)),
        "external_links": sum(1 for _, _, _, md in refs if md.external),
        "img_layer_references": sum(1 for _, _, r, _ in refs if r == LAYER_ROLE),
        "img_layer_unique_media": len(layers),
        "missing_part_references": sum(1 for _, _, _, md in refs if md.status == "missing_part"),
        "unresolved_rel_references": sum(1 for _, _, _, md in refs if md.status == "unresolved_rel"),
        "unreferenced_pictures": sum(1 for md in media_list if md.status == "no_reference"),
        "extracted": sum(1 for md in emb if md.rel_path),
        "transcribed": sum(1 for md in emb if md.transcribed),
        "untranscribed": sum(1 for md in emb if md.transcribed is False),
        "unchecked": sum(1 for md in emb if md.transcribed is None),
        "undecodable": sum(1 for md in emb if md.undecodable),
    }
