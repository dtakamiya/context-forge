"""読みガイド雛形の機械的部分へ添える、根拠つき「候補」（分岐ラベル・レーン等）。

置き場所は正本MDではなくガイド雛形の `forge:mechanical`（理由は docs/reading-guide.md）。
ここで出すのは幾何の事実から機械的に絞った候補だけで、ラベルの割当・レーン所属・
合流点であること・接続の正しさを断定しない。執筆役がスライド画像と正本で確かめる
ための手がかりであり、候補に無いことは「無い」ことの証明ではない（条件の外は拾わない）。

条件（実物のフローPPTで校正し、拾いすぎと断定の両方を避ける側に倒した）:

- 分岐ラベルらしい図形: 表示されスライド内にある、コネクタから参照されていない
  短い文字図形（空白を除いて16字以内、幅がスライドの25%以内、高さが6%以内、
  rect/roundRect/図形種なし。プレースホルダ・矢印・楕円等の終端図形は含めない）。
  線候補は、接続情報か矢尻のあるコネクタと端点を計算できる矢印図形のうち、
  ラベルの外接矩形から「線の両端を結ぶ直線」まで 0.50 インチ以内の近い順3本。
  折れ線（bentConnector 等）の折れ位置は未解析なので、実際の線までの距離ではない。
  未接続で矢尻も無い線（区切り線が多い）は線候補にしない。
- 箱の帯・パネル・見出し候補: コネクタ/矢印のあるスライドで、検出レーン枠
  （中心点が枠内）、背面の大きな図形への包含（中心点が内側、面積が箱の1.5倍超）、
  左側25%にある行見出しらしい図形・上側30%にある列見出しらしい図形との軸の重なり
  （箱の辺の20%以上）。見出しらしい図形は、コネクタ未参照・30字以内・ラベルらしく
  文字図形に限る（行見出しは高さがスライド高の6%超、列見出しは幅がスライド幅の
  8%以上。短い列見出しはラベル候補にも出うるが、どちらも候補である）。内側の見出しと外側の大枠が両方出るよう、区間の短い順に並べる。
  中央部だけにある見出しや、表の格子そのものは拾わない。
- 流れに効きそうな文字なし図形: コネクタから参照されるものと、0.50 インチ四方以内で
  上記の線から 0.35 インチ以内にあるもの。合流点・分岐点とは言わない。
- 接続事実と幾何が食い違う線: 接続先がスライド上に無い／位置が無い、または接続端点が
  接続先の外接矩形から 0.20 インチ超離れているもの（通常の接続は矩形上か内側にある）。
  どちらが正しいかは判定しない。回転/反転したグループ内は座標が近似である旨を添える。

肥大を防ぐ上限（スライドごと。超えた分は件数を明記して省略する）:
ラベル40行・箱60行（コネクタ接続先を優先）・文字なし図形40行・食い違い40行。
1行の中も線3本、包含2件・行見出し3件・列見出し2件までとし、省略分は件数で示す。
"""
from __future__ import annotations

import math
import re

from . import pptx_geom as g
from . import pptx_model as m

LABEL_MAX_CHARS = 16
LABEL_MAX_W_RATIO = 0.25
LABEL_MAX_H_RATIO = 0.06
LINE_CAND_MAX_IN = 0.50
TEXTLESS_NEAR_IN = 0.35
TEXTLESS_SMALL_IN = 0.50
MISMATCH_MIN_IN = 0.20
REGION_OVERLAP_MIN = 0.20
HEADING_MAX_CHARS = 30
ROW_HEADING_ZONE = 0.25        # 行見出しの右端がスライド幅のこの割合まで
COL_HEADING_ZONE = 0.30        # 列見出しの下端がスライド高のこの割合まで
CAPS = {"labels": 40, "regions": 60, "textless": 40, "mismatches": 40}
_E = m.EMU_IN


def _compact(s) -> str:
    return re.sub(r"\s+", "", "".join(s.paragraphs))


def _has_text(s) -> bool:
    return bool(_compact(s)) or bool(s.table)


def _visible(s, sl) -> bool:
    if s.hidden or not s.box:
        return False
    b = s.vis_box()
    return b[0] < sl.size[0] and b[1] < sl.size[1] and b[0] + b[2] > 0 and b[1] + b[3] > 0


def _refs(sl) -> dict:
    out = {}
    for c in sl.shapes:
        if c.kind == "cxn":
            for sid in (c.begin_id, c.end_id):
                if sid is not None:
                    out.setdefault(sid, []).append(c.id)
    return out


def _pt_seg(p, a, b) -> float:
    vx, vy = b[0] - a[0], b[1] - a[1]
    n = vx * vx + vy * vy
    t = 0.0 if not n else max(0.0, min(1.0, ((p[0] - a[0]) * vx + (p[1] - a[1]) * vy) / n))
    return math.hypot(p[0] - (a[0] + t * vx), p[1] - (a[1] + t * vy))


def _cross(o, a, b) -> float:
    return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])


def _seg_seg(a, b, c, d) -> float:
    d1, d2, d3, d4 = _cross(c, d, a), _cross(c, d, b), _cross(a, b, c), _cross(a, b, d)
    if ((d1 > 0) != (d2 > 0) and (d3 > 0) != (d4 > 0)
            and d1 and d2 and d3 and d4):
        return 0.0
    return min(_pt_seg(a, c, d), _pt_seg(b, c, d), _pt_seg(c, a, b), _pt_seg(d, a, b))


def rect_segment_distance(box, a, b) -> float:
    """軸平行の外接矩形から線分までの最短距離（交差・内包は0）。"""
    x, y, w, h = box
    if any(x <= p[0] <= x + w and y <= p[1] <= y + h for p in (a, b)):
        return 0.0
    corners = [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]
    return min(_seg_seg(a, b, corners[i], corners[(i + 1) % 4]) for i in range(4))


def _flow_lines(sl):
    """[(図形, 両端)] と、端点を計算できない矢印図形の件数。

    区切り線が多い「未接続で矢尻も無いコネクタ」は線候補にしない。
    """
    lines, undetermined = [], 0
    for s in sl.shapes:
        if not _visible(s, sl):
            continue
        if s.kind == "cxn":
            if (s.begin_id is not None or s.end_id is not None
                    or s.head_arrow or s.tail_arrow) and s.begin_pt and s.end_pt:
                lines.append((s, s.begin_pt, s.end_pt))
        elif s.kind == "sp" and m.is_arrow_geom(s.prst):
            eps = g.arrow_shape_endpoints(s)
            if eps is None:
                undetermined += 1
            else:
                lines.append((s, eps[0].pt, eps[1].pt))
    return lines, undetermined


def _line_text(s, dist) -> str:
    if s.kind == "cxn":
        who = (f"コネクタid={s.id}({s.prst or '種別不明'}、"
               f"stCxn={s.begin_id if s.begin_id is not None else 'なし'}、"
               f"endCxn={s.end_id if s.end_id is not None else 'なし'}")
    else:
        who = f"矢印図形id={s.id}({s.prst}、接続情報なし"
    return f"{who}、距離 {dist / _E:.2f} インチ）"


def _near_lines(s, lines, limit_in, cap=3):
    found = []
    for line, a, b in lines:
        if line is s:
            continue
        d = rect_segment_distance(s.vis_box(), a, b)
        if d <= limit_in * _E:
            found.append((d, line.id, line))
    found.sort(key=lambda t: (t[0], t[1]))
    return found[:cap], len(found)


def _is_label(s, sl, refs) -> bool:
    t = _compact(s)
    return (s.kind == "sp" and s.id not in refs and not s.placeholder
            and s.prst in ("rect", "roundRect", "") and 0 < len(t) <= LABEL_MAX_CHARS
            and s.box[2] <= LABEL_MAX_W_RATIO * sl.size[0]
            and s.box[3] <= LABEL_MAX_H_RATIO * sl.size[1])


def _label_lines(sl, refs, lines, undetermined):
    labels = [s for s in sl.shapes if _visible(s, sl) and _is_label(s, sl, refs)]
    if not labels or not lines:
        return []
    rows = []
    for s in labels:
        near, total = _near_lines(s, lines, LINE_CAND_MAX_IN)
        if near:
            body = " / ".join(_line_text(line, d) for d, _, line in near)
            if total > len(near):
                body += f"（{LINE_CAND_MAX_IN}インチ以内は計{total}本、近い順{len(near)}本まで）"
        else:
            body = f"{LINE_CAND_MAX_IN}インチ以内に線候補なし"
        rows.append(f"  - ラベル候補 {g.shape_label(s)}: {body}")
    head = (f"- 分岐ラベルらしい図形と線の候補{len(rows)}件（機械生成。距離は図形の外接矩形から"
            "線の両端を結ぶ直線までで、折れ線の折れ位置は未解析。候補であり、どの線に付くかの"
            "断定ではない"
            + (f"。端点を計算できない矢印図形{undetermined}件は線候補の対象外" if undetermined else "")
            + "）:")
    return _capped(head, rows, CAPS["labels"])


def _capped(head, rows, cap):
    if len(rows) <= cap:
        return [head] + rows
    return [head] + rows[:cap] + [f"  - （上限{cap}行のため残り{len(rows) - cap}行を省略。"
                                  "省略分が重要でないという意味ではない）"]


def _heading_kind(s, sl, refs):
    """'row' / 'col' / None。左端・上端の見出しらしい文字図形だけ（中央部は拾わない）。"""
    if (s.kind != "sp" or s.id in refs or s.placeholder or not _compact(s)
            or len(_compact(s)) > HEADING_MAX_CHARS
            or m.is_arrow_geom(s.prst) or "Callout" in s.prst):
        return None
    b = s.vis_box()
    if (b[0] + b[2] <= ROW_HEADING_ZONE * sl.size[0] and b[2] <= ROW_HEADING_ZONE * sl.size[0]
            and b[3] > LABEL_MAX_H_RATIO * sl.size[1]):
        return "row"
    if (b[1] + b[3] <= COL_HEADING_ZONE * sl.size[1]
            and 0.08 * sl.size[0] <= b[2] <= 0.50 * sl.size[0]):
        return "col"
    return None


def _overlap(a0, a1, b0, b1) -> float:
    return max(0.0, min(a1, b1) - max(a0, b0))


def _region_lines(sl, refs, lanes, has_flow):
    if not has_flow:
        return []
    lane_frames = {f.id for _, _, f, _ in lanes}
    headings = [(s, _heading_kind(s, sl, refs)) for s in sl.shapes if _visible(s, sl)]
    headings = [(s, k) for s, k in headings if k]
    heading_ids = {s.id for s, _ in headings}
    targets = [s for s in sl.shapes if _visible(s, sl) and s.kind not in ("cxn", "group")
               and not s.placeholder and s.id not in heading_ids and s.id not in lane_frames
               and not _is_label(s, sl, refs) and not m.is_arrow_geom(s.prst)
               and s.box[2] < 0.70 * sl.size[0]
               and (_has_text(s) or s.id in refs or s.kind != "sp")]
    targets.sort(key=lambda s: (s.id not in refs, s.z))   # 上限時はコネクタ接続先を優先
    rows = []
    for s in targets:
        b = s.vis_box()
        cx, cy = b[0] + b[2] / 2.0, b[1] + b[3] / 2.0
        parts, omitted = [], 0
        for name, fb, frame, head in lanes:
            if fb[0] <= cx <= fb[0] + fb[2] and fb[1] <= cy <= fb[1] + fb[3]:
                parts.append(f"検出レーン「{name}」（枠id={frame.id}、見出しid={head.id}、中心点が枠内）")
        containers = []
        for o in sl.shapes:
            if (o is s or not _visible(o, sl) or o.kind not in ("sp", "table") or o.z >= s.z
                    or o.id in lane_frames or m.is_arrow_geom(o.prst) or "Callout" in o.prst):
                continue
            ob = o.vis_box()
            if (ob[0] <= cx <= ob[0] + ob[2] and ob[1] <= cy <= ob[1] + ob[3]
                    and ob[2] * ob[3] > 1.5 * max(b[2] * b[3], 1)):
                ratio = (_overlap(b[0], b[0] + b[2], ob[0], ob[0] + ob[2])
                         * _overlap(b[1], b[1] + b[3], ob[1], ob[1] + ob[3])
                         / max(b[2] * b[3], 1))
                containers.append((ob[2] * ob[3], o.id,
                                   f"包含候補 {g.shape_label(o)}（中心点が内側、"
                                   f"重なりは箱の面積の約{round(ratio * 100)}%）"))
        containers.sort()
        parts += [t for _, _, t in containers[:2]]
        omitted += max(0, len(containers) - 2)
        for kind, cap, label in (("row", 3, "行見出し候補"), ("col", 2, "列見出し候補")):
            found = []
            for h, k in headings:
                if k != kind or h is s:
                    continue
                hb = h.vis_box()
                if kind == "row":
                    if hb[0] + hb[2] > b[0] + 0.05 * _E or not b[3]:
                        continue
                    ratio = _overlap(b[1], b[1] + b[3], hb[1], hb[1] + hb[3]) / b[3]
                    span, center_in = hb[3], hb[1] <= cy <= hb[1] + hb[3]
                    axis = "縦の重なりは箱の高さ"
                else:
                    if hb[1] + hb[3] > b[1] + 0.05 * _E or not b[2]:
                        continue
                    ratio = _overlap(b[0], b[0] + b[2], hb[0], hb[0] + hb[2]) / b[2]
                    span, center_in = hb[2], hb[0] <= cx <= hb[0] + hb[2]
                    axis = "横の重なりは箱の幅"
                if ratio >= REGION_OVERLAP_MIN:
                    found.append((span, -ratio, h.id,
                                  f"{label} {g.shape_label(h)}（{axis}の約{round(ratio * 100)}%、"
                                  f"中心点は{'区間内' if center_in else '区間外'}）"))
            found.sort()
            parts += [t for *_, t in found[:cap]]
            omitted += max(0, len(found) - cap)
        if parts:
            rows.append(f"  - {g.shape_label(s)}: " + " / ".join(parts)
                        + (f"（他{omitted}候補は上限で省略）" if omitted else ""))
    if not rows:
        return []
    head = (f"- 箱の帯・パネル・見出し候補{len(rows)}件（機械生成。対象{len(targets)}件中、"
            f"候補なし{len(targets) - len(rows)}件は行を省略。区間の短い見出しを先に並べるが、"
            "所属の断定ではない。中央部の見出し・表の格子は条件の外）:")
    return _capped(head, rows, CAPS["regions"])


def _textless_lines(sl, refs, lines):
    if not lines:
        return []
    rows = []
    for s in sl.shapes:
        if (not _visible(s, sl) or s.kind != "sp" or _has_text(s)
                or m.is_arrow_geom(s.prst)):
            continue
        small = s.box[2] <= TEXTLESS_SMALL_IN * _E and s.box[3] <= TEXTLESS_SMALL_IN * _E
        if not small and s.id not in refs:
            continue
        near, total = _near_lines(s, lines, TEXTLESS_NEAR_IN)
        if s.id not in refs and not near:
            continue
        facts = [("接続参照=コネクタid=" + ",".join(str(i) for i in refs[s.id]))
                 if s.id in refs else "接続参照なし"]
        if near:
            facts.append("近い線候補 " + " / ".join(_line_text(line, d) for d, _, line in near)
                         + (f"（計{total}本）" if total > len(near) else ""))
        rows.append(f"  - {g.shape_label(s)}: " + "。".join(facts))
    if not rows:
        return []
    return _capped(f"- 流れに効きそうな文字なし図形候補{len(rows)}件（機械生成。合流点・分岐点とは"
                   "断定しない。距離の定義はラベル候補と同じ）:", rows, CAPS["textless"])


def _mismatch_lines(sl):
    byid = {s.id: s for s in sl.shapes}
    rows = []
    for c in sl.shapes:
        if c.kind != "cxn" or c.hidden:
            continue
        for label, sid, pt in (("始点", c.begin_id, c.begin_pt), ("終点", c.end_id, c.end_pt)):
            if sid is None:
                continue
            s = byid.get(sid)
            if s is None:
                rows.append(f"  - コネクタid={c.id} {label}: 接続先id={sid} がスライド上に無い")
            elif not s.box or not pt:
                rows.append(f"  - コネクタid={c.id} {label}: 接続先 {g.shape_label(s)}"
                            "または端点の位置が無く、幾何と照合できない")
            else:
                d, _ = g._dist(pt, s.vis_box())
                if d > MISMATCH_MIN_IN * _E:
                    rows.append(
                        f"  - コネクタid={c.id} {label}: 接続先 {g.shape_label(s)} の外接矩形まで"
                        f" {d / _E:.2f} インチ（接続事実と端点位置が離れている"
                        + ("。非表示の接続先" if s.hidden else "")
                        + ("。回転/反転したグループ内のため座標は近似"
                           if c.rotated_in_group or s.rotated_in_group else "")
                        + "）")
    if not rows:
        return []
    return _capped(f"- 接続事実と幾何が食い違う線{len(rows)}件（機械生成。接続端点が接続先の"
                   f"外接矩形から{MISMATCH_MIN_IN}インチ超離れている等。どちらが正しいかは"
                   "判定しない）:", rows, CAPS["mismatches"])


def candidate_lines(sl, lanes=()) -> list:
    """ガイド雛形の機械的部分へ入れる候補の行。候補が無ければ空。

    図形の文字に HTML コメントの区切りが含まれても、機械的／エージェント欄の境界を
    壊さないよう、候補行では区切り記号だけを割る（原文は正本が正）。
    引用の形 `[スライドN 図形id=X]` は使わない（機械的部分を引用として数えさせない）。
    """
    refs = _refs(sl)
    lines, undetermined = _flow_lines(sl)
    out = (_label_lines(sl, refs, lines, undetermined)
           + _region_lines(sl, refs, list(lanes), bool(lines))
           + _textless_lines(sl, refs, lines)
           + _mismatch_lines(sl))
    return [x.replace("<!--", "< !--").replace("-->", "-- >") for x in out]
