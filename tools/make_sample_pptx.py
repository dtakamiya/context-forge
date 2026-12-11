#!/usr/bin/env python3
"""意地悪な架空PPTサンプルを再現可能に生成する -> sample/flow-deck.pptx

題材: 株式会社サンプルワークス(架空) 社内備品貸出管理システム の業務フロー説明資料。
実在の会社・資料とは無関係。忠実MD化ツール(tools/forge_md.py)の試験台として、
わざと「読みづらい」PPTを作る。

仕込んだ意地悪（slide 番号は1始まり）:
  s2 スイムレーン(4レーン)業務フロー
     - 接続されたコネクタ矢印（begin/end が図形に接続）
     - 未接続で近くに置いただけの矢印（コネクタだが端が空 / 右矢印オートシェイプ）
     - 吹き出しが本文（条件注記）に重なって隠す
     - 画面外・非表示(hidden)・背面に隠れたテキスト
     - 2段入れ子グループ
     - 「確認中」マーカー、赤字注記
     - 読み順を乱すため、図形を意図的に逆順/バラバラの順で追加
  s3 例外フロー（返却時の破損）: 別スイムレーン、双方向矢印、矢印の向きが逆(headEndのみ)
  s4 表（貸出期間・上限）と注記。表内に結合セル
  s5 スピーカーノートのみ重要な情報を持つスライド（本文は箇条書き1つ）
  s6 画像（画面イメージ）: 同じ画像を2回配置（メディア1つを2箇所が参照）、代替テキストつき画像、
     別画像。未接続コネクタの先端が画像の内部に入る。回転した下矢印オートシェイプ。
できない意地悪（README参照）: 図形内の取り消し線/色だけの意味、SmartArt、埋め込みOLE、
  画像内テキスト、アニメーション順、PowerPoint固有のコネクタ自動ルーティング結果の再現。
"""
from __future__ import annotations

import io
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "sample" / "flow-deck.pptx"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _text(shape, text, size=11, color=None, bold=False, align=None):
    tf = shape.text_frame
    tf.word_wrap = True
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        for k, seg in enumerate(line.split("\v")):   # \v = Shift+Enter の改行(a:br)
            if k:
                p.add_line_break()
            r = p.add_run()
            r.text = seg
            r.font.size = Pt(size)
            r.font.bold = bold
            if color:
                r.font.color.rgb = RGBColor.from_string(color)
        if align:
            p.alignment = align


def _box(shapes, x, y, w, h, text, fill="FFFFFF", shape=MSO_SHAPE.RECTANGLE, size=11,
         color="000000", name=None, line="444444"):
    s = shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor.from_string(fill)
    s.line.color.rgb = RGBColor.from_string(line)
    _text(s, text, size=size, color=color, align=PP_ALIGN.CENTER)
    if name:
        s.name = name
    return s


def _label(shapes, x, y, w, h, text, size=11, color="000000", bold=False, name=None):
    tb = shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    _text(tb, text, size=size, color=color, bold=bold)
    if name:
        tb.name = name
    return tb


def _arrow_ends(connector, head=False, tail=True):
    """a:ln に矢尻を付ける。tailEnd=終点側、headEnd=始点側。"""
    ln = connector.line._get_or_add_ln()
    for tag, on in (("headEnd", head), ("tailEnd", tail)):
        if on:
            e = etree.SubElement(ln, f"{{{A}}}{tag}")
            e.set("type", "triangle")


def _connect(shapes, a, ai, b, bi, head=False, tail=True):
    c = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
    c.begin_connect(a, ai)
    c.end_connect(b, bi)
    c.line.color.rgb = RGBColor(0x33, 0x33, 0x33)
    _arrow_ends(c, head, tail)
    return c


def _free_arrow(shapes, x1, y1, x2, y2, name):
    """未接続コネクタ: 端がどの図形にも接続されていない矢印。"""
    c = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = RGBColor(0x99, 0x33, 0x33)
    _arrow_ends(c)
    c.name = name
    return c


def _lanes(shapes, names, top=1.2, height=1.35, left=0.3, width=12.7):
    for i, n in enumerate(names):
        y = top + i * height
        r = shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(y), Inches(width), Inches(height))
        r.fill.background()
        r.line.color.rgb = RGBColor(0x88, 0x88, 0x88)
        r.name = f"レーン枠:{n}"
        h = shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(y), Inches(0.9), Inches(height))
        h.fill.solid()
        h.fill.fore_color.rgb = RGBColor(0xD9, 0xE2, 0xF0)
        h.line.color.rgb = RGBColor(0x88, 0x88, 0x88)
        _text(h, n, size=11, bold=True, align=PP_ALIGN.CENTER)
        h.name = f"レーン見出し:{n}"


def _set_hidden(shape):
    shape._element.xpath(".//p:cNvPr")[0].set("hidden", "1")


def _anonymize(shapes):
    """図形名から仕込みの意図が漏れないよう、PowerPoint 既定風の名前に置き換える。"""
    for sh in shapes:
        if sh.shape_type is not None and sh.shape_type == 6:   # GROUP
            sh.name = f"Group {sh.shape_id}"
            _anonymize(sh.shapes)
        else:
            sh.name = f"Shape {sh.shape_id}"


def _png(label: str, color) -> io.BytesIO:
    """画像内文字の試験用PNG（ASCII文字のみ。フォント依存を避けるため Pillow 既定フォント）。"""
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (320, 200), color)
    d = ImageDraw.Draw(img)
    d.rectangle((8, 8, 311, 191), outline=(60, 60, 60), width=3)
    d.text((24, 90), label, fill=(0, 0, 0))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    title_only = prs.slide_layouts[5]

    # ---- s1 表紙
    s = prs.slides.add_slide(title_only)
    s.shapes.title.text = "社内備品貸出 業務フロー説明資料"
    _label(s.shapes, 1, 3, 10, 1, "株式会社サンプルワークス 総務部 業務改善推進課 第0.9版（ドラフト）", 16)
    s.notes_slide.notes_text_frame.text = "表紙。第0.9版は未承認。1.2版（フロー図PNG）とは別系統の資料。"

    # ---- s2 スイムレーン業務フロー（バラバラの順で追加）
    s = prs.slides.add_slide(blank)
    sh = s.shapes
    # 先に重なり用の本文テキスト(後で吹き出しに隠される)
    cond = _label(sh, 7.6, 3.2, 3.6, 0.6,
                  "条件: 取得価格が50,000円以上は部門長承認が必要。ただし消耗品は対象外。",
                  10, name="条件注記(吹き出しの下)")
    _lanes(sh, ["利用者", "システム", "部門長", "総務窓口"])
    _label(sh, 0.3, 0.3, 9, 0.6, "貸出申請〜返却 業務フロー（スイムレーン）", 20, bold=True, name="スライドタイトル")

    # 2段入れ子グループ: 「申請」と「空き確認」をグループ化、さらに外側グループに承認判定を入れる
    outer = sh.add_group_shape()
    outer.name = "外側グループ:申請〜判定"
    inner = outer.shapes.add_group_shape()
    inner.name = "内側グループ:申請と空き確認"
    st_apply = _box(inner.shapes, 1.5, 1.45, 2.0, 0.8, "備品を検索して貸出申請", fill="FFFFFF", name="申請")
    st_check = _box(inner.shapes, 1.5, 2.8, 2.0, 0.8, "空き状況・期間チェック\n予約は60日前から",
                    fill="E8F4E8", name="空き確認")
    st_judge = _box(outer.shapes, 4.3, 2.75, 2.2, 0.9, "取得価格が\n50,000円以上？",
                    shape=MSO_SHAPE.DIAMOND, fill="FFF2CC", name="承認要否判定")

    st_mgr = _box(sh, 7.6, 3.95, 2.0, 0.8, "部門長が承認\n否認時は理由を通知", name="部門長承認")
    st_auto = _box(sh, 7.6, 1.45 + 1.35, 2.0, 0.55, "自動承認", fill="E8F4E8", name="自動承認")
    st_fix = _box(sh, 10.2, 2.8, 2.2, 0.8, "貸出確定・受取案内を通知", name="貸出確定")
    st_hand = _box(sh, 10.2, 5.4, 2.2, 0.8, "窓口で受け渡し\nQRコードと社員証を読取", name="受け渡し")
    st_start = _box(sh, 0.5 + 0.5, 1.45, 0.4, 0.4, "", shape=MSO_SHAPE.OVAL, fill="333333", name="開始")

    # 接続された矢印
    _connect(sh, st_apply, 2, st_check, 0).name = "接続矢印:申請→空き確認"
    _connect(sh, st_check, 3, st_judge, 1).name = "接続矢印:空き確認→判定"
    _connect(sh, st_judge, 3, st_mgr, 1).name = "接続矢印:判定→部門長承認(はい)"
    _connect(sh, st_judge, 3, st_auto, 1).name = "接続矢印:判定→自動承認(いいえ)"
    _connect(sh, st_mgr, 3, st_fix, 2).name = "接続矢印:部門長承認→貸出確定"
    _connect(sh, st_auto, 3, st_fix, 2).name = "接続矢印:自動承認→貸出確定"
    _connect(sh, st_fix, 2, st_hand, 0).name = "接続矢印:貸出確定→受け渡し"

    # 分岐ラベル（矢印の近くに置いただけのテキスト。どの矢印のラベルかは位置から推測）
    _label(sh, 6.3, 3.9, 0.8, 0.3, "はい", 10, name="分岐ラベル:はい")
    _label(sh, 6.3, 2.9, 0.8, 0.3, "いいえ", 10, name="分岐ラベル:いいえ")

    # 未接続の矢印: 「受け渡し」の近くから窓口の外へ向けて置いただけ。どの図形にも接続していない
    _free_arrow(sh, 10.0, 6.4, 8.6, 6.4, "未接続矢印:受け渡し付近→(行き先なし)")
    # 未接続の右矢印オートシェイプ（コネクタではない）
    ar = sh.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.0), Inches(5.5), Inches(1.2), Inches(0.4))
    ar.name = "右矢印オートシェイプ(未接続)"
    ar.fill.solid()
    ar.fill.fore_color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
    _text(ar, "返却へ？", size=9)

    # 確認中マーカー・赤字注記
    mk = _box(sh, 7.6, 1.2 + 1.35 * 0 + 0.05, 1.6, 0.35, "【確認中】", fill="FFFF00", size=10, name="確認中マーカー")
    _label(sh, 3.4, 4.2, 3.0, 0.5, "※ 延長は1回のみ？（要確認・担当:山田(架空)）", 10, color="CC0000",
           name="赤字注記")

    # 吹き出し: 条件注記(7.6,3.2)の上に被せて本文を隠す
    co = sh.add_shape(MSO_SHAPE.RECTANGULAR_CALLOUT, Inches(7.5), Inches(3.15), Inches(3.8), Inches(0.7))
    co.name = "吹き出し(条件注記に被さる)"
    co.fill.solid()
    co.fill.fore_color.rgb = RGBColor(0xFF, 0xE6, 0x99)
    _text(co, "閾値は部長会で再検討中", size=10, color="000000")

    # 隠れたテキスト: hidden / 画面外 / 背面(白文字・白地)
    hid = _label(sh, 0.4, 6.6, 5, 0.4, "【非表示図形】旧版メモ: 閾値は100,000円だった", 10, name="非表示図形")
    _set_hidden(hid)
    off = _label(sh, 14.5, 1.0, 4, 0.4, "【画面外】総務窓口の営業時間は9:00-17:00", 10, name="画面外テキスト")
    wt = _label(sh, 0.4, 6.95, 6, 0.3, "【白文字】ここに隠しメモ: 返却期限の例外あり", 10, color="FFFFFF",
                name="白文字テキスト")

    s.notes_slide.notes_text_frame.text = (
        "スピーカーノート: 承認閾値は50,000円で確定ではない。部長会（来月）で100,000円案が出ている。"
        "『消耗品は対象外』の範囲は未定義。")

    # ---- s3 例外フロー
    s = prs.slides.add_slide(blank)
    sh = s.shapes
    _label(sh, 0.3, 0.3, 9, 0.6, "返却時の破損・紛失（例外フロー）", 20, bold=True, name="スライドタイトル")
    _lanes(sh, ["利用者", "総務窓口", "システム"], height=1.6)
    a = _box(sh, 1.6, 1.5, 2.2, 0.8, "返却する", name="返却")
    b = _box(sh, 4.6, 3.2, 2.4, 0.8, "状態確認\n破損・紛失あり？", shape=MSO_SHAPE.DIAMOND, fill="FFF2CC", name="状態確認")
    c = _box(sh, 8.0, 3.2, 2.6, 0.8, "破損・紛失を登録し\n総務部へ通知", name="破損登録")
    d = _box(sh, 8.0, 6.1, 2.6, 0.7, "返却完了を記録", name="返却完了")
    _connect(sh, a, 2, b, 1).name = "接続矢印:返却→状態確認"
    _connect(sh, b, 3, c, 1).name = "接続矢印:状態確認→破損登録(あり)"
    # 向きが逆: begin=返却完了, end=状態確認 だが headEnd のみ(矢尻は始点側=返却完了側)
    # → 見た目は「状態確認 → 返却完了」。 tail 側に矢尻がない
    r = _connect(sh, d, 0, b, 2, head=True, tail=False)
    r.name = "接続矢印(headEndのみ):見た目は状態確認→返却完了(なし)"
    _label(sh, 7.0, 3.3, 0.8, 0.3, "あり", 10, name="分岐ラベル:あり")
    _label(sh, 5.5, 5.0, 0.8, 0.3, "なし", 10, name="分岐ラベル:なし")
    # 双方向矢印: 破損登録 <-> 返却完了
    _connect(sh, c, 2, d, 3, head=True, tail=True).name = "接続矢印(双方向):破損登録⇔返却完了"
    s.notes_slide.notes_text_frame.text = "破損時の弁償ルールは別資料。本スライドでは範囲外。"

    # ---- s4 表
    s = prs.slides.add_slide(blank)
    sh = s.shapes
    _label(sh, 0.5, 0.3, 9, 0.6, "貸出区分ごとの期間・上限", 20, bold=True, name="スライドタイトル")
    gt = sh.add_table(5, 4, Inches(0.5), Inches(1.3), Inches(10), Inches(3))
    gt.name = "貸出区分表"
    t = gt.table
    rows = [["区分", "貸出期間", "同時貸出上限", "備考"],
            ["一般備品", "14日", "5点", ""],
            ["高額備品", "7日", "3点", "部門長承認要"],
            ["長期貸出", "30日", "5点\n(部署単位)", "申請理由必須"],
            ["※ 期間は営業日換算（要確認）", "", "", ""]]
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            t.cell(i, j).text = v
    t.cell(4, 0).merge(t.cell(4, 3))
    _label(sh, 0.5, 5.0, 10, 0.5, "注: 一般備品の貸出期間は docx では30日、xlsx では14日。本資料は14日。", 11,
           color="CC0000", name="矛盾注記")
    s.notes_slide.notes_text_frame.text = "長期貸出の上限は『部署単位』か『個人単位』か未確定。"

    # ---- s5 ノートだけが重要
    s = prs.slides.add_slide(blank)
    sh = s.shapes
    _label(sh, 0.5, 0.3, 9, 0.6, "運用開始について", 20, bold=True, name="スライドタイトル")
    _label(sh, 0.5, 1.3, 10, 0.6, "・2027年4月 運用開始予定\v（総務部長の承認待ち）", 16, name="箇条書き")
    s.notes_slide.notes_text_frame.text = (
        "ノート: 運用開始は総務部長の判断で遅れる可能性あり。移行データは旧Excel台帳（約300件）。")

    # ---- s6 画像（画面イメージ）。画像内の文字は XML に無い
    s = prs.slides.add_slide(blank)
    sh = s.shapes
    _label(sh, 0.5, 0.3, 9, 0.6, "画面イメージ", 20, bold=True, name="スライドタイトル")
    screen = _png("LOAN REQUEST v2 / APPROVE", (235, 242, 250)).getvalue()
    p1 = sh.add_picture(io.BytesIO(screen), Inches(0.5), Inches(1.5), Inches(4.0), Inches(2.5))
    p1._element.xpath(".//p:cNvPr")[0].set("descr", "貸出申請画面のイメージ")
    sh.add_picture(io.BytesIO(screen), Inches(8.5), Inches(1.5), Inches(4.0), Inches(2.5))   # 同じ画像を再配置
    sh.add_picture(_png("ERROR E-102", (250, 235, 235)), Inches(4.75), Inches(4.6), Inches(3.5), Inches(2.2))
    _free_arrow(sh, 4.6, 2.75, 8.7, 2.75, "画像間の矢印")          # 先端が右の画像の内部に入る
    dn = sh.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.2), Inches(4.0), Inches(0.5), Inches(0.5))
    dn.rotation = 180                                               # 上向きに見える下矢印
    dn.name = "回転した下矢印"

    for sl in prs.slides:
        _anonymize(sl.shapes)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"{OUT}  {OUT.stat().st_size:,} bytes")


if __name__ == "__main__":
    build()
