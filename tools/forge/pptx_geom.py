"""未接続の端点と「候補」図形（DESIGN.md「未接続矢印の候補」）。

事実だけを出す: 端点の座標と、閾値内にある図形までの距離。接続しているとは言わない。

距離の定義:
- 図形側は描画上の外接矩形（回転を反映した軸平行の箱 `Shape.vis_box()`）。楕円・角丸等の実際の輪郭ではない。
- 端点が矩形の外: 矩形までの最短ユークリッド距離。
- 端点が矩形の内部または境界上: 距離 0 として扱い、「内部（境界上を含む）」と明記する（矢尻が図形に食い込んで終わる描き方が実物にあるため。
  境界までの距離にすると、食い込みが深い矢尻ほど候補から外れてしまう）。

候補から外す図形（理由）:
- 端点の持ち主（コネクタ/矢印図形）自身、他のコネクタ（線同士は「接続先」ではない）
- グループの外枠（子図形は個別に候補にする。外枠は子を囲むだけの箱）
- 非表示(hidden)図形（描画されない）
- レーン枠、および文字の無い幅70%以上の矩形（背景・帯。内部=距離0 で常に最近傍になる罠を避ける。
  レーン枠の幾何条件と同じ）
- 両端点を同時に内部に含む図形（矢印全体を囲む枠・背景であって、片端の指し先ではない）
非表示のコネクタ・矢印図形には候補を出さない（描画されておらず、見た目上の指し先が無い）。
文字の無い図形・画像・表は候補に含める（実物 identity では接続済み端点の接続先50件中16件が文字なし図形）。
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field

from . import pptx_model as m

CAND_MAX_IN = 0.35     # 候補にする最大距離（インチ）。根拠は DESIGN.md / docs の実測
TIE_MARGIN_IN = 0.05   # 1位との距離差がこれ以内の候補は「拮抗」として並べる（インチ）
FRAME_WIDTH_RATIO = 0.7

# 矢印オートシェイプの端点: prst ごとに単位箱 (0..1) 上の位置と、矢尻の有無。
# 位置は prst の定義上の先端（箱の辺の中点）。反転→回転の順に適用して描画上の位置を出す。
_H_TIP = {"rightArrow": ((1, .5), (0, .5)), "leftArrow": ((0, .5), (1, .5)),
          "upArrow": ((.5, 0), (.5, 1)), "downArrow": ((.5, 1), (.5, 0)),
          "notchedRightArrow": ((1, .5), (0, .5)), "stripedRightArrow": ((1, .5), (0, .5))}
_BOTH = {"leftRightArrow": ((0, .5), (1, .5)), "upDownArrow": ((.5, 0), (.5, 1))}


@dataclass
class Endpoint:
    owner: object                 # Shape（コネクタ or 矢印図形）
    label: str                    # 始点/終点/先端/後端/端A/端B
    pt: tuple
    other_pt: tuple
    connected_id: int = None
    has_head: bool = False        # この端に矢尻があるか
    basis: str = ""               # 位置・向きの根拠（矢印図形のみ）
    cands: list = field(default_factory=list)   # [(距離EMU, 内部か, Shape)] 近い順
    tie: bool = False


def _has_text(s):
    return any(t.strip() for t in s.paragraphs) or bool(s.table)


def _inside(pt, b):
    return b[0] <= pt[0] <= b[0] + b[2] and b[1] <= pt[1] <= b[1] + b[3]


def _dist(pt, b):
    if _inside(pt, b):
        return 0.0, True
    dx = max(b[0] - pt[0], 0, pt[0] - (b[0] + b[2]))
    dy = max(b[1] - pt[1], 0, pt[1] - (b[1] + b[3]))
    return math.hypot(dx, dy), False


def is_frame_like(s, slide_w) -> bool:
    return (s.kind == "sp" and s.box is not None and not _has_text(s) and s.prst in ("rect", "")
            and s.box[2] >= FRAME_WIDTH_RATIO * slide_w)


def candidates(ep: Endpoint, slide, excluded_ids=frozenset()):
    """端点の候補を (近い順リスト, 拮抗か) で返す。閾値の内側だけ。"""
    limit = CAND_MAX_IN * m.EMU_IN
    found = []
    for s in slide.shapes:
        if s is ep.owner or s.kind in ("cxn", "group") or not s.box or s.hidden or s.id in excluded_ids:
            continue
        if is_frame_like(s, slide.size[0]):
            continue
        vb = s.vis_box()
        if _inside(ep.pt, vb) and _inside(ep.other_pt, vb):
            continue
        d, ins = _dist(ep.pt, vb)
        if d <= limit:
            found.append((d, ins, s))
    found.sort(key=lambda t: (t[0], vb_area(t[2]), t[2].id))
    if len(found) >= 2 and found[1][0] - found[0][0] <= TIE_MARGIN_IN * m.EMU_IN:
        return found, True
    return found, False


def vb_area(s):
    b = s.vis_box()
    return b[2] * b[3]


def tied(ep: Endpoint) -> list:
    """拮抗している候補（1位との差が TIE_MARGIN_IN 以内）。拮抗でなければ1位だけ。"""
    if not ep.cands:
        return []
    d0 = ep.cands[0][0]
    return [c for c in ep.cands if c[0] - d0 <= TIE_MARGIN_IN * m.EMU_IN] if ep.tie else ep.cands[:1]


def _direction(pt, center) -> str:
    dx, dy = pt[0] - center[0], pt[1] - center[1]
    if abs(dx) < 1 and abs(dy) < 1:
        return "不明"
    ang = math.degrees(math.atan2(dy, dx)) % 360       # 0=右, 90=下（画面座標）
    names = ["右", "右下", "下", "左下", "左", "左上", "上", "右上"]
    return names[int(((ang + 22.5) % 360) // 45)]


def arrow_shape_endpoints(s):
    """矢印オートシェイプの端点。端点を決められない種類（曲線・U字・折れ等）は None。"""
    spec = _H_TIP.get(s.prst) or _BOTH.get(s.prst)
    if spec is None or not s.box:
        return None
    x, y, w, h = s.box
    cx, cy = x + w / 2.0, y + h / 2.0

    def place(u):
        fx = 1 - u[0] if s.flip_h else u[0]
        fy = 1 - u[1] if s.flip_v else u[1]
        return m._rotate(x + fx * w, y + fy * h, cx, cy, s.rot)

    a, b = place(spec[0]), place(spec[1])
    ops = [t for t, on in (("flipH", s.flip_h), ("flipV", s.flip_v), (f"回転{s.rot:g}°", bool(s.rot))) if on]
    how = "（prst=" + s.prst + " の定義上の端に" + ("・".join(ops) + "を適用" if ops else "反転・回転なし") + "）"
    if s.prst in _BOTH:
        return [Endpoint(s, "端A", a, b, has_head=True, basis=f"向き={_direction(a, (cx, cy))}{how}"),
                Endpoint(s, "端B", b, a, has_head=True, basis=f"向き={_direction(b, (cx, cy))}{how}")]
    return [Endpoint(s, "先端", a, b, has_head=True, basis=f"描画上の向き={_direction(a, (cx, cy))}{how}"),
            Endpoint(s, "後端", b, a, has_head=False, basis="")]


def connector_endpoints(s):
    if s.begin_pt is None or s.end_pt is None:
        return []
    return [Endpoint(s, "始点", s.begin_pt, s.end_pt, s.begin_id, s.head_arrow),
            Endpoint(s, "終点", s.end_pt, s.begin_pt, s.end_id, s.tail_arrow)]


def open_endpoints(s, slide, excluded_ids=frozenset()):
    """接続情報の無い端点に候補を付けて返す。矢印図形で端点を決められない場合は None。"""
    if s.hidden:
        return []
    if s.kind == "cxn":
        eps = [e for e in connector_endpoints(s) if e.connected_id is None]
    elif s.kind == "sp" and m.is_arrow_geom(s.prst):
        eps = arrow_shape_endpoints(s)
        if eps is None:
            return None
    else:
        return []
    for e in eps:
        e.cands, e.tie = candidates(e, slide, excluded_ids)
    return eps


def shape_label(s):
    t = " ".join(x.strip() for x in s.paragraphs if x.strip())  # 改行は残す（note/one_line が <br> 化）
    t = t if len(t) <= 24 else t[:24] + "…"
    if t:
        return f"「{t}」(id={s.id})"
    if s.kind == "pic":
        return f"画像(id={s.id})"
    if s.kind in ("table", "other-frame"):
        return f"{'表' if s.kind == 'table' else 'フレーム'}(id={s.id})"
    return f"文字なし図形(id={s.id}, {s.prst or s.kind})"


def _cand_text(c):
    d, ins, s = c
    where = "距離 0.00 インチ（端点がこの図形の外接矩形の内部（境界上を含む））" if ins else f"距離 {d / m.EMU_IN:.2f} インチ"
    return f"{shape_label(s)}（{where}。接続ではない）"


def endpoint_text(ep: Endpoint) -> str:
    head = f"id={ep.owner.id} {ep.label}" + ("（矢尻あり）" if ep.has_head and ep.owner.kind == "cxn" else "")
    if ep.basis:
        head += f" {ep.basis}"
    if ep.owner.rotated_in_group:
        head += "（回転/反転したグループ内のため端点座標は近似）"
    if not ep.cands:
        return f"{head}: {CAND_MAX_IN}インチ以内に候補なし"
    if ep.tie:
        ts = tied(ep)
        return (f"{head}: 候補が拮抗（1位との距離差{TIE_MARGIN_IN}インチ以内に{len(ts)}つ）: "
                + " / ".join(_cand_text(c) for c in ts))
    return f"{head}: 候補 {_cand_text(ep.cands[0])}"
