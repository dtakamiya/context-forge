"""忠実MD化ツールのテスト。 実行: .venv/bin/python tests/test_forge.py （pytest でも可）"""
from __future__ import annotations

import re
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
from forge import docx_md, pptx_md, xlsx_md  # noqa: E402
from forge import pptx_model  # noqa: E402
import verify_fidelity as vf  # noqa: E402

SAMPLE = ROOT / "sample"


def _pptx():
    return pptx_md.convert(SAMPLE / "flow-deck.pptx")


def test_pptx_hidden_offslide_whitetext_present():
    md = _pptx()
    assert "【非表示図形】旧版メモ: 閾値は100,000円だった" in md
    assert "【画面外】総務窓口の営業時間は9:00-17:00" in md
    assert "【白文字】ここに隠しメモ" in md
    assert "非表示(hidden)設定" in md and "スライド領域の外に完全にはみ出している" in md
    assert "文字色=FFFFFF" in md


def test_pptx_arrows_connected_vs_unconnected():
    md = _pptx()
    assert re.search(r"接続矢印 id=\d+: 「備品を検索して貸出申請」\(id=\d+\) → 「空き状況", md)
    assert "未接続の矢印" in md and "どの図形にも接続されていない" in md
    assert "コネクタではなく、接続情報は無い" in md          # 右矢印オートシェイプ
    assert "⇔" in md                                         # 双方向
    assert "XMLの接続順 stCxn→endCxn とは逆" in md           # 向きが逆のコネクタ（矢尻は図形で名指し）
    assert "矢尻は始点側のみ" not in md
    assert "距離 0.28 インチ。接続ではない" in md and "0.35インチ以内に候補なし" in md


def test_pptx_overlap_group_notes_table():
    md = _pptx()
    assert "吹き出し図形(wedgeRectCallout)" in md and "重なっている" in md
    assert "グループ入れ子=id12>id13" in md
    assert "スピーカーノート: 承認閾値は50,000円で確定ではない" in md
    assert "| 長期貸出 | 30日 | 5点<br>(部署単位) | 申請理由必須 |" in md
    assert "横4セル結合" in md


def test_pptx_lanes_detected_and_membership():
    sl = pptx_model.load(SAMPLE / "flow-deck.pptx")[1]
    lanes, _ = pptx_md.order(sl.shapes, sl.size[0])
    assert [n for n, *_ in lanes] == ["利用者", "システム", "部門長", "総務窓口"]


def test_pptx_placeholder_title_inherits_master_position():
    md = _pptx()
    assert "位置不明" not in md
    s1 = md[md.index("〔スライド 1〕"):md.index("〔スライド 2〕")]
    assert s1.index("社内備品貸出 業務フロー説明資料") < s1.index("株式会社サンプルワークス")


def test_softbreak_survives_and_verifies():
    assert "運用開始予定\n（総務部長の承認待ち）" in _pptx()


def test_verify_ignores_furigana_in_shared_strings():
    import xml.etree.ElementTree as ET, zipfile, io
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    xml = (f'<sst xmlns="{ns}"><si><r><t>漢字</t></r><rPh sb="0" eb="2"><t>カンジ</t></rPh></si></sst>').encode()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("xl/sharedStrings.xml", xml)
    assert vf._shared(zipfile.ZipFile(buf)) == ["漢字"]


def test_pptx_images_skipped_without_tools(monkeypatch=None):
    import shutil
    orig = shutil.which
    shutil.which = lambda n: None
    try:
        with tempfile.TemporaryDirectory() as d:
            md = pptx_md.convert(SAMPLE / "flow-deck.pptx", Path(d) / "img")
    finally:
        shutil.which = orig
    assert "スライド画像: 未生成（soffice、pdftoppm が見つからないためスキップ" in md


def test_pptx_image_refs_are_relative(monkeypatch=None):
    """生成時のMDに絶対パスを書かず、slide-images/ からの相対名だけを書くこと。"""
    fake = [Path("/abs/elsewhere/flow-deck-%d.png" % i) for i in range(1, 7)]
    orig = pptx_md.render_images
    pptx_md.render_images = lambda pptx, outdir: (fake, "")
    try:
        md = pptx_md.convert(SAMPLE / "flow-deck.pptx", Path("/abs/elsewhere"))
    finally:
        pptx_md.render_images = orig
    assert "/abs/elsewhere" not in md and "/tmp" not in md
    assert "6枚を slide-images/ に生成" in md
    assert "スライド画像: slide-images/flow-deck-1.png" in md
    assert "スライド画像: slide-images/flow-deck-6.png" in md


def test_xlsx_quirks():
    md = xlsx_md.convert(SAMPLE / "loan-ledger.xlsx")
    assert "[非表示行]" in md and "状態=hidden" in md          # 非表示行・シート
    assert "セルコメント D4 作者=架空太郎" in md
    assert "> 14日は暫定値。docx側と要突合<br>根拠は {仮} ; 2026-12-11 時点" in md  # 改行で割れない
    assert "背景FFFF00" in md and "約10" in md and "7日" in md  # 色・型混在
    assert "数式 =SUM(D4:D4)" in md and "元値=46328" in md
    assert "承認 \\| 部門長" in md and "<br>返却日は未定" in md
    xl = xlsx_md.convert(SAMPLE / "requirements.xlsx")
    assert "非表示列" in xl and "B11(B11:B17結合)" in xl


def test_xlsx_empty_fills_theme_validation_conditional():
    md = xlsx_md.convert(SAMPLE / "loan-ledger.xlsx")
    assert "色の元値: 背景DBEEF4 = theme8 tint=0.7999816888943144" in md   # 近似＋元値は凡例に1回
    assert md.count("tint=0.7999816888943144") == 1 and "{背景DBEEF4}" in md
    assert "値なしsolid塗り 背景DBEEF4 4セル: G4:H5" in md                 # 塊は矩形集約
    assert "結合起点。結合範囲つき） 背景DBEEF4 1セル: G3(G3:H3結合)" in md
    assert "値なしsolid塗り 背景FFFFFF 1セル: H7" in md                    # 白も落とさない
    assert "印刷タイトル: '貸出台帳'!$1:$3" in md and "定義名 備品区分 = メモ!$A$3:$A$4" in md
    assert '対象=F4:F7; 種類=list' in md and '> "貸出中, 返却済, 確認中"' in md
    assert "> 状態を選ぶ<br>未定なら確認中 {仮}" in md and "日数は1から30まで" in md
    assert "> 備品区分" in md                                               # 定義名参照は展開しない
    assert "type=cellIs; priority=1; operator=greaterThan" in md and "塗り=FFC7CE" in md
    assert "文字色=9C0006; 太字" in md and "colorScale[cfvo(type=min)" in md
    assert "評価していない" in md
    xl = xlsx_md.convert(SAMPLE / "requirements.xlsx")
    assert "結合内・起点でない" in xl and "背景1F3A5F 8セル: C5, D6:J6" in xl


def test_xlsx_ranges_tint_and_empty_cells():
    from lxml import etree
    from forge import xlsx_xml
    assert xlsx_md._ranges([(1, 1), (1, 2), (2, 1), (2, 2), (4, 1), (4, 3)]) == ["A1:B2", "A4", "C4"]
    assert xlsx_md._ranges([(r, 1) for r in range(1, 10)] + [(5, 2)]) == ["A1:A4", "A5:B5", "A6:A9"]  # 最小分割ではない（決定的な行区間方式）
    assert xlsx_xml.apply_tint("4472C4", 0.79998168889431442) == "DAE3F3"  # 連続値HLSの近似（Excelの丸めと1程度ずれうる）
    assert xlsx_xml.apply_tint("FFFFFF", -0.25) == "BFBFBF"
    assert xlsx_xml.decode_ooxml("a_x000a_b_x005F_x000a_") == "a\nb_x000a_"
    book = xlsx_xml.BookXml.__new__(xlsx_xml.BookXml)
    book.sst, book.theme, book.indexed = ["", "x"], {"accent5": "4472C4"}, ["000000"] * 10 + ["FF0000"]
    ns = xlsx_xml.S
    cell = lambda attrs, body: etree.fromstring(f'<c xmlns="{ns}" {attrs}>{body}</c>')
    assert book.is_empty(cell('t="s"', "<v>0</v>")) and not book.is_empty(cell('t="s"', "<v>1</v>"))
    assert not book.is_empty(cell("", "<f>A1</f>")) and not book.is_empty(cell("", "<v>0</v>"))
    assert book.is_empty(cell('t="inlineStr"', "<is><t></t></is>"))
    col = lambda x: etree.fromstring(f'<fgColor xmlns="{ns}" {x}/>')
    assert book.color_token(col('theme="8" tint="0.8"')) == "DAE3F3(theme8 tint=0.8)"
    assert book.color_token(col('indexed="10"')) == "FF0000(indexed10)"
    assert "解決不能" in book.color_token(col('theme="12"'))


def test_verify_detects_xlsx_validation_deletion():
    """データ検証のメッセージが検証器の死角になっていないこと。"""
    src = SAMPLE / "loan-ledger.xlsx"
    with tempfile.TemporaryDirectory() as d:
        md = Path(d) / "loan-ledger.xlsx.md"
        md.write_text(xlsx_md.convert(src).replace("未定なら確認中", ""), encoding="utf-8")
        assert vf.check_one(src, md)["missing"] == 1


def test_docx_order_and_tables():
    md = docx_md.convert(SAMPLE / "requirements.docx")
    assert md.index("# 1. 概要") < md.index("# 2. 用語定義")
    assert "| 用語 | 定義 |" in md


def test_verify_all_samples_full_coverage():
    with tempfile.TemporaryDirectory() as d:
        for p in SAMPLE.iterdir():
            conv = {".docx": docx_md.convert, ".xlsx": xlsx_md.convert, ".pptx": pptx_md.convert}.get(p.suffix)
            if conv:
                (Path(d) / (p.name + ".md")).write_text(conv(p), encoding="utf-8")
                r = vf.check_one(p, Path(d) / (p.name + ".md"))
                assert r["missing"] == 0 and r["residue_chars"] == 0, (p.name, r)


def test_verify_detects_deletion_and_unmarked_addition():
    """検証器自身が欠落と無印の追加を検出できること（自己採点でないことの確認）。"""
    src = SAMPLE / "flow-deck.pptx"
    base = pptx_md.convert(src)
    with tempfile.TemporaryDirectory() as d:
        md = Path(d) / "flow-deck.pptx.md"
        md.write_text(base.replace("【非表示図形】旧版メモ: 閾値は100,000円だった", ""), encoding="utf-8")
        assert vf.check_one(src, md)["missing"] == 1
        md.write_text(base + "\nこれは変換器が勝手に足した要約です\n", encoding="utf-8")
        assert vf.check_one(src, md)["residue_chars"] > 0
        md.write_text(base + "\n> 【変換器】これは印つきの追加\n", encoding="utf-8")
        assert vf.check_one(src, md)["residue_chars"] == 0


def test_verify_no_cross_cell_false_match():
    assert vf.match(["AB"], "A\nB", False)[0] == ["AB"]


# ---------------------------------------------------------------- 改行・Fallback 回帰（合成サンプル）
_PNG_1PX = bytes.fromhex(
    "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
    "1f15c4890000000d49444154789c6360000002000001e221bc330000000049454e44ae426082")


def _make_newline_pptx(path: Path):
    """改行(a:br)入り図形テキスト・改行入り代替テキスト・改行入りレーン見出しを持つ合成pptx。"""
    import io
    from pptx import Presentation
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.util import Inches
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    frame = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(0.5), Inches(9.6), Inches(2))
    head = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.2), Inches(0.5), Inches(1), Inches(2))
    head.text_frame.text = "架空レーン\v二行目"
    a = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2), Inches(1), Inches(2), Inches(1))
    a.text_frame.text = "架空図形の上段\v架空図形の下段"
    b = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6), Inches(1), Inches(2), Inches(1))
    b.text_frame.text = "架空の行き先"
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(4), Inches(1.5), Inches(6), Inches(1.5))
    c.begin_connect(a, 3)
    c.end_connect(b, 1)
    pic = sl.shapes.add_picture(io.BytesIO(_PNG_1PX), Inches(1), Inches(4), Inches(1), Inches(1))
    pic._element.nvPicPr.cNvPr.set("descr", "架空の代替一行目\n架空の代替二行目\r\n架空の代替三行目")
    assert frame.text_frame.text == ""
    prs.save(path)


def test_pptx_newlines_in_notes_do_not_leak():
    with tempfile.TemporaryDirectory() as d:
        src = Path(d) / "nl.pptx"
        _make_newline_pptx(src)
        md = pptx_md.convert(src)
        out = Path(d) / "nl.pptx.md"
        out.write_text(md, encoding="utf-8")
        r = vf.check_one(src, out)
    assert r["missing"] == 0 and r["residue_chars"] == 0, r
    # 変換器の文言・代替テキストの断片は必ず変換器行の中にだけある
    for line in md.splitlines():
        if "【変換器】" in line or "架空の代替" in line:
            assert line.startswith("> 【変換器】"), line
        if "〔" in line and not line.startswith(("<!--", "> 【変換器】")):
            assert re.match(r"^#{1,6} 〔.*〕$", line), line
    assert "代替テキスト=架空の代替一行目<br>架空の代替二行目<br>架空の代替三行目" in md
    assert "「架空図形の上段<br>架空図形の下段」" in md
    assert "## 〔レーン: 架空レーン<br>二行目〕" in md.replace("###", "##")
    # 原文本文側の改行は保持
    assert "\n架空図形の上段\n架空図形の下段\n" in md


def test_markup_note_and_heading_are_single_line():
    from forge.markup import note, struct_heading
    for nl in ("\n", "\r\n", "\r", "\v", " ", " "):
        assert note(f"a{nl}b") == "> 【変換器】a<br>b"
        assert struct_heading(f"a{nl}b") == "## 〔a<br>b〕"


_DOCX_TXBX_IN_CELL = (
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    ' xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
    ' xmlns:v="urn:schemas-microsoft-com:vml"><w:body>'
    '<w:p><w:r><w:t>架空の本文</w:t></w:r></w:p>'
    '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>架空見出し</w:t></w:r></w:p></w:tc>'
    '<w:tc><w:p><w:r><mc:AlternateContent>'
    '<mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx><w:txbxContent>'
    '<w:p><w:r><w:t>架空工程A</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></w:drawing></mc:Choice>'
    '<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>'
    '<w:p><w:r><w:t>架空工程A</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>'
    '</mc:AlternateContent></w:r></w:p></w:tc></w:tr></w:tbl>'
    '</w:body></w:document>')


def _make_docx(path: Path, document_xml: str, extra: dict = None):
    import zipfile
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("word/document.xml", document_xml)
        for k, v in (extra or {}).items():
            z.writestr(k, v)


def test_docx_textbox_in_table_cell_not_duplicated():
    with tempfile.TemporaryDirectory() as d:
        src = Path(d) / "tb.docx"
        _make_docx(src, _DOCX_TXBX_IN_CELL)
        md = docx_md.convert(src)
        out = Path(d) / "tb.docx.md"
        out.write_text(md, encoding="utf-8")
        r = vf.check_one(src, out)
    assert md.count("架空工程A") == 1, md
    assert r["missing"] == 0 and r["residue_chars"] == 0, r


def test_docx_textbox_in_header_not_duplicated():
    hdr = (_DOCX_TXBX_IN_CELL.replace("w:document", "w:hdr").replace("<w:body>", "").replace("</w:body>", ""))
    with tempfile.TemporaryDirectory() as d:
        src = Path(d) / "hd.docx"
        _make_docx(src, _DOCX_TXBX_IN_CELL, {"word/header1.xml": hdr})
        md = docx_md.convert(src)
        out = Path(d) / "hd.docx.md"
        out.write_text(md, encoding="utf-8")
        r = vf.check_one(src, out)
    assert md.count("架空工程A") == 2, md   # 本文の表に1回 + ヘッダに1回
    assert r["missing"] == 0 and r["residue_chars"] == 0, r


# ---------------------------------------------------------------- docx 自動採番（sample/numbering.docx は手組みXML）
NUM_DOCX = SAMPLE / "numbering.docx"


def _num_md():
    return docx_md.convert(NUM_DOCX)


def test_docx_numbering_multilevel_headings_keep_marks_and_label():
    md = _num_md()
    assert '<!-- src: numbering.docx | 段落2 | num="1." numId=1 ilvl=0 @L1 -->\n# 1. 概要' in md  # pStyle 紐付け
    assert "\n## 1.1 目的\n" in md and "\n## 1.2 範囲\n" in md
    assert "\n# 2. 業務ルール\n" in md
    assert "\n## 2.1 貸出ルール\n" in md          # 上位が進んだら下位はリセット


def test_docx_numbering_style_inherited_and_lvlrestart():
    md = _num_md()
    assert "\n(1) 申請者が架空備品を申請する\n" in md     # basedOn で継承した numPr
    assert "\nア 部門長が承認する\n" in md and "\nイ 総務が確認する\n" in md   # ilvl だけ直接指定
    assert "\n(2) 申請者が返却する\n" in md
    assert "\nウ 総務が返却を記録する\n" in md          # lvlRestart=0: 上位が進んでもリセットしない
    assert "\nこの段落は番号なし（numId=0 でスタイルの採番を解除）\n" in md


def test_docx_numbering_restart_override_and_shared_counter():
    md = _num_md()
    assert "\n(1) 貸出は1回5点まで\n" in md              # startOverride で振り直し
    assert "\n① 例外は部門長の承認で10点まで\n" in md
    assert "\n(2) 延長は1回まで\n" in md                 # 同じ abstractNum の別 num はカウンタを引き継ぐ
    assert "| 手順 | (3) 申請<br>(4) 承認 |" in md        # 表セル内も本文と同じカウンタ列
    assert "@L3C2P1 ; " in md and "@L3C2P2" in md


def test_docx_numbering_bullets_keep_dash_and_glyph_in_src():
    md = _num_md()
    assert 'bullet="\\uf06c" numId=4 ilvl=0 @L1 -->\n- 備品は丁寧に扱う' in md
    assert 'bullet="\\u30fb" numId=4 ilvl=1 @L1 -->\n  - 破損時は総務へ連絡する' in md


def test_docx_numbering_unsupported_format_is_noted_and_counted():
    from forge import loss
    md, stats = docx_md.convert_with_stats(NUM_DOCX)
    n_notes = md.count("採番ラベル未再現: 書式 ganada は未対応")
    assert n_notes == 1 and "num?=ganada" in md
    rep = loss.report(NUM_DOCX, stats)
    assert rep["unsupported_numbering"]["count"] == n_notes
    assert rep["unsupported_numbering"]["by_format"] == {"ganada": 1}


def test_numbering_formats():
    from forge.docx_numbering import FORMATTERS as F
    assert [F["upperLetter"](n) for n in (1, 26, 27)] == ["A", "Z", "AA"]
    assert F["lowerRoman"](14) == "xiv" and F["decimalFullWidth"](12) == "１２"
    assert F["decimalEnclosedCircle"](20) == "⑳" and F["decimalEnclosedCircle"](21) is None
    assert F["aiueo"](1) == "ｱ" and F["aiueoFullWidth"](46) == "ン" and F["aiueoFullWidth"](47) is None
    assert F["japaneseCounting"](21) == "二十一" and F["decimalZero"](3) == "03"


def _num_defs(lvls_xml, num_xml='<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'):
    from forge import docx_numbering as dn
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    x = f'<w:numbering {ns}><w:abstractNum w:abstractNumId="0">{lvls_xml}</w:abstractNum>{num_xml}</w:numbering>'
    return dn, dn.Definitions(x.encode(), None)


def _num_para(ilvl, num=1):
    from lxml import etree
    return etree.fromstring(
        '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:numPr>'
        f'<w:ilvl w:val="{ilvl}"/><w:numId w:val="{num}"/></w:numPr></w:pPr></w:p>')


def test_numbering_islgl_and_out_of_range_is_unsupported():
    lv = ('<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="第%1章"/></w:lvl>'
          '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:isLgl/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>'
          '<w:lvl w:ilvl="2"><w:start w:val="20"/><w:numFmt w:val="decimalEnclosedCircle"/><w:lvlText w:val="%3"/></w:lvl>')
    dn, defs = _num_defs(lv)
    n = dn.Numberer(defs)
    assert n.next(_num_para(0)).label == "第I章"
    assert n.next(_num_para(1)).label == "1.1"            # isLgl: 上位の I を 1 として出す
    assert n.next(_num_para(2)).label == "⑳"
    r = n.next(_num_para(2))                               # 21 は丸数字の範囲外
    assert r.kind == "unsupported" and "decimalEnclosedCircle" in r.fmt


_LV_DEC = ('<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
           '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>')


def test_numbering_deeper_start_override_survives_restart():
    num = ('<w:num w:numId="1"><w:abstractNumId w:val="0"/>'
           '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/></w:lvlOverride></w:num>')
    dn, defs = _num_defs(_LV_DEC, num)
    n = dn.Numberer(defs)
    assert [n.next(_num_para(i)).label for i in (0, 1, 1, 0, 1)] == ["1.", "1.5", "1.6", "2.", "2.5"]


def test_numbering_lvl_override_restarts_shared_counter():
    num = ('<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
           '<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0">'
           '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/></w:lvl>'
           '</w:lvlOverride></w:num>')
    dn, defs = _num_defs(_LV_DEC, num)
    n = dn.Numberer(defs)
    assert [n.next(_num_para(0, 1)).label for _ in range(3)] == ["1.", "2.", "3."]
    assert n.next(_num_para(0, 2)).label == "1)"


_W_NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
         'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def test_docx_decl_line_counts_softbreaks_and_empty_unsupported_counted():
    from forge import loss
    numxml = (f'<w:numbering {_W_NS}><w:abstractNum w:abstractNumId="0">{_LV_DEC}</w:abstractNum>'
              '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="ordinal"/>'
              '<w:lvlText w:val="%1"/></w:lvl></w:abstractNum>'
              '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
              '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>')
    num_p = '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="{n}"/></w:numPr></w:pPr>{r}</w:p>'
    cm = (f'<w:comments {_W_NS}><w:comment w:id="0" w:author="架空">'
          '<w:p><w:r><w:t>架空一行目</w:t><w:br/><w:t>架空二行目</w:t></w:r></w:p>'
          + num_p.format(n=1, r="<w:r><w:t>架空の番号つき</w:t></w:r>") + "</w:comment></w:comments>")
    doc = (f'<w:document {_W_NS}><w:body><w:p><w:r><w:t>架空本文</w:t></w:r>'
           '<w:r><w:commentReference w:id="0"/></w:r></w:p>'
           + num_p.format(n=2, r="") + "</w:body></w:document>")
    with tempfile.TemporaryDirectory() as d:
        src = Path(d) / "br.docx"
        _make_docx(src, doc, {"word/numbering.xml": numxml, "word/comments.xml": cm})
        md, stats = docx_md.convert_with_stats(src)
        out = Path(d) / "br.docx.md"
        out.write_text(md, encoding="utf-8")
        r = vf.check_one(src, out)
        rep = loss.report(src, stats)
    assert "> 1. 架空の番号つき" in md and 'num="1." numId=1 ilvl=0 @L4' in md
    assert (r["missing"], r["residue_chars"], r["label_misplaced"]) == (0, 0, 0), r
    assert rep["unsupported_numbering"]["by_format"] == {"ordinal": 1}   # 空段落でも数える


def test_verify_cell_label_with_trailing_space_and_pipe():
    md = ('<!-- src: x.docx | 表1 | num="第1章 " numId=1 ilvl=0 @L3C2P1 ; num="a|b" numId=1 ilvl=0 @L3C3P1 -->\n'
          "| h1 | h2 | h3 |\n|---|---|---|\n| x | 第1章  | a\\|b本文 |\n")
    out, numbered, misplaced = vf.strip_declared_labels(md)
    assert misplaced == 0 and numbered == [("第1章 ", " "), ("a|b", "本文 ")]
    table = out.split("\n", 1)[1]
    assert "第1章" not in table and "a\\|b" not in table


# ---------------------------------------------------------------- コメントのアンカー
def test_docx_comment_placed_after_anchor_paragraph():
    md = _num_md()
    i_para = md.index("\n閾値は5万円とする\n")
    i_cm = md.index("コメント id=1 作者=架空太郎")
    i_next = md.index("<!-- src: numbering.docx | 表1")
    assert i_para < i_cm < i_next                         # 段落の直後、次のブロックより前
    assert "対象=段落19 対象範囲=「閾値は5万円とする」" in md
    assert "> 5万円は暫定。経理と要確認" in md


def test_docx_comment_in_table_and_empty_paragraph_and_unanchored():
    md, stats = docx_md.convert_with_stats(NUM_DOCX)
    assert md.index("| 手順 |") < md.index("コメント id=2") < md.index("参照先: 第2章")
    assert "対象=表1 行2列2の段落" in md
    assert "対象=空段落（表1の直後）" in md
    tail = md[md.index("## 〔アンカー不明のコメント〕"):]
    assert "コメント id=4" in tail and "コメント id=1" not in tail
    for body in ("5万円は暫定。経理と要確認", "承認者は部門長で確定か", "空段落に付いたコメント", "どこにも参照されないコメント"):
        assert md.count(body) == 1
    assert (stats.comments_total, stats.comments_anchored, stats.comments_unanchored) == (4, 3, ["4"])


# ---------------------------------------------------------------- 検証器: 採番ラベルの申告
def _verify_docx_text(md_text):
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "numbering.docx.md"
        out.write_text(md_text, encoding="utf-8")
        return vf.check_one(NUM_DOCX, out)


def test_verify_declared_label_excluded_only_at_declared_position():
    base = _num_md()
    r = _verify_docx_text(base)
    assert (r["missing"], r["residue_chars"], r["label_misplaced"]) == (0, 0, 0)
    assert r["numbered_paragraphs"] == 15
    # 申告を消すとラベルは無印の追加として残余に出る
    undeclared = base.replace(' | num="(1)" numId=3 ilvl=0 @L1', "")
    assert _verify_docx_text(undeclared)["residue_chars"] > 0
    # 申告はあるがラベルが冒頭に無い（本文の後ろに移動）→ 位置ずれとして数え、残余にも出る
    moved = base.replace("\n(1) 貸出は1回5点まで\n", "\n貸出は1回5点まで(1)\n")
    r = _verify_docx_text(moved)
    assert r["label_misplaced"] == 1 and r["residue_chars"] > 0
    # 表セル内の申告も位置で照合する
    cell = base.replace("| (3) 申請<br>(4) 承認 |", "| 申請(3)<br>(4) 承認 |")
    assert _verify_docx_text(cell)["label_misplaced"] == 1


# ---------------------------------------------------------------- PDF照合
def test_pdf_check_skips_with_reason_when_tools_missing():
    import shutil
    orig = shutil.which
    shutil.which = lambda n: None
    try:
        res = vf.pdf_check(NUM_DOCX, Path("/nonexistent.md"), [])
    finally:
        shutil.which = orig
    assert res["status"] == "skipped"
    assert "soffice" in res["reason"] and "pdftotext" in res["reason"]


def test_pdf_compare_numbering_and_pdf_only_text():
    pdf = ("            架空備品貸出 規程\n"
           "1.\t概要\n"
           "  (1)   申請者が架空備品を\n"           # 行の途中で折り返し
           "        申請する\n"
           "ア　部門長が承認する\n"                  # 全角空白区切り
           "(9) 総務が確認する\n"                     # MD では イ → 不一致
           "- 3 -\n")                                 # ページ番号（MDに無い）
    numbered = [("1.", "概要"), ("(1)", " 申請者が架空備品を申請する"), ("ア", " 部門長が承認する"),
                ("イ", " 総務が確認する")]
    md = "# 1. 概要\n(1) 申請者が架空備品を申請する\nア 部門長が承認する\nイ 総務が確認する\n架空備品貸出 規程\n"
    r = vf.pdf_compare(pdf, numbered, md)
    nb = r["numbering"]
    assert (nb["checked"], nb["matched"]) == (4, 3)
    assert nb["mismatch_examples"] == [{"label": "イ", "start": " 総務が確認する"}]
    assert r["pdf_only"]["examples"] == ["(9)総務が確認する", "-3-"]


def test_verify_main_records_pdf_status_in_json():
    import shutil
    with tempfile.TemporaryDirectory() as d:
        srcd, mdd = Path(d) / "src", Path(d) / "md"
        srcd.mkdir()
        mdd.mkdir()
        (srcd / NUM_DOCX.name).write_bytes(NUM_DOCX.read_bytes())
        (mdd / (NUM_DOCX.name + ".md")).write_text(_num_md(), encoding="utf-8")
        argv, orig = sys.argv, shutil.which
        sys.argv = ["verify_fidelity.py", "--src", str(srcd), "--md", str(mdd), "--pdf"]
        shutil.which = lambda n: None
        try:
            rc = vf.main()
        finally:
            sys.argv, shutil.which = argv, orig
        import json
        res = json.loads((mdd / "_fidelity.json").read_text(encoding="utf-8"))
    assert rc == 0 and res[0]["pdf"]["status"] == "skipped" and res[0]["pdf"]["reason"]
    assert "_numbered" not in res[0]


# ---------------------------------------------------------------- 隠しファイル(AppleDouble)
def test_source_scan_skips_hidden_appledouble_files():
    import forge_md
    import shutil
    with tempfile.TemporaryDirectory() as d:
        srcd, mdd, outd = Path(d) / "src", Path(d) / "md", Path(d) / "out"
        srcd.mkdir()
        mdd.mkdir()
        shutil.copy(NUM_DOCX, srcd / NUM_DOCX.name)
        (srcd / ("._" + NUM_DOCX.name)).write_bytes(b"\xb0\x00\xff not a zip")   # macOS tar の AppleDouble
        (mdd / (NUM_DOCX.name + ".md")).write_text(_num_md(), encoding="utf-8")
        argv = sys.argv
        sys.argv = ["verify_fidelity.py", "--src", str(srcd), "--md", str(mdd), "--json", str(Path(d) / "f.json")]
        try:
            rc = vf.main()
        finally:
            sys.argv = argv
        import json
        res = json.loads((Path(d) / "f.json").read_text(encoding="utf-8"))
        sys.argv = ["forge_md.py", "--src", str(srcd), "--out", str(outd)]
        try:
            assert forge_md.main() == 0
        finally:
            sys.argv = argv
        names = sorted(p.name for p in outd.iterdir() if p.suffix == ".md")
    assert rc == 0 and [r["file"] for r in res] == [NUM_DOCX.name]
    assert names == ["_image-priority.md", "_index.md", NUM_DOCX.name + ".md"]


# ---------------------------------------------------------------- 喪失レポート
def test_loss_report_docx_counts():
    from forge import loss
    _, stats = docx_md.convert_with_stats(NUM_DOCX)
    rep = loss.report(NUM_DOCX, stats)
    assert rep["fields_without_result"]["count"] == 1 and rep["fields_without_result"]["by_type"] == {"SEQ": 1}
    assert rep["unanchored_comments"]["count"] == 1 and rep["unanchored_comments"]["ids"] == ["4"]
    assert rep["images"]["count"] == 0
    assert all("method" in v for v in rep.values())


def test_loss_report_pptx_and_xlsx_counts():
    from forge import loss
    p = loss.report(SAMPLE / "flow-deck.pptx")
    assert p["connectors_unconnected"]["count"] == 2 and p["connectors_half_connected"]["count"] == 0
    assert p["connectors_connected"]["count"] == 11
    x = loss.report(SAMPLE / "requirements.xlsx")
    assert x["empty_filled_cells"] == {"count": 0, "method": x["empty_filled_cells"]["method"], "cells": 8}
    assert x["print_titles"]["count"] == 0 and x["print_titles"]["output"] == 1
    loan = loss.report(SAMPLE / "loan-ledger.xlsx")
    assert loan["data_validations"]["output"] == 3 and loan["data_validations"]["list_type"] == 2
    assert loan["conditional_formats"]["output_rules"] == 3 and loan["non_solid_filled_cells"]["count"] == 1
    assert "non_solid_filled_cells=1" in loss.summary_line("loan-ledger.xlsx", loan)


# ---------------------------------------------------------------- 第2段: 矢印候補・画像・ガイド
def _shape(sid, kind="sp", box=None, text="", prst="rect", **kw):
    from forge.pptx_model import EMU_IN, Shape
    s = Shape(sid, f"S{sid}", kind, sid, [], tuple(int(v * EMU_IN) for v in box) if box else None,
              prst=prst, paragraphs=[text] if text else [])
    for k, v in kw.items():
        setattr(s, k, v)
    return s


def _slide(shapes):
    from forge.pptx_model import EMU_IN, Slide
    return Slide(1, "ppt/slides/slide1.xml", False, shapes, [], (int(13.33 * EMU_IN), int(7.5 * EMU_IN)))


def _cxn(sid=1, begin=(1, 1), end=(3, 1), **kw):
    from forge.pptx_model import EMU_IN
    c = _shape(sid, "cxn", (begin[0], begin[1], end[0] - begin[0], 0.01), prst="line", **kw)
    c.begin_pt = tuple(int(v * EMU_IN) for v in begin)
    c.end_pt = tuple(int(v * EMU_IN) for v in end)
    c.tail_arrow = True
    return c


def test_arrow_candidates_threshold_tie_and_background():
    from forge import pptx_geom as g
    c = _cxn()
    near = _shape(2, box=(3.1, 0.8, 1, 0.4), text="近い")
    rival = _shape(3, box=(3.13, 0.8, 1, 0.4), text="拮抗")
    far = _shape(4, box=(0.2, 3, 1, 0.4), text="遠い")
    bg = _shape(5, box=(0, 0.5, 12, 1))                    # 文字なし幅70%超 = 背景
    box_all = _shape(6, box=(0.5, 0.5, 4, 1), text="全体を囲む枠")
    hid = _shape(7, box=(3.0, 0.9, 0.5, 0.2), text="非表示", hidden=True)
    sl = _slide([c, near, rival, far, bg, box_all, hid])
    ends = {e.label: e for e in g.open_endpoints(c, sl)}
    tip = ends["終点"]
    assert tip.tie and [s.id for _, _, s in g.tied(tip)] == [2, 3]
    assert "拮抗" in g.endpoint_text(tip) and "接続ではない" in g.endpoint_text(tip)
    assert not ends["始点"].cands                            # 背景・全体枠・非表示は候補にしない
    assert g.open_endpoints(_cxn(9, hidden=True), sl) == []


def test_arrow_shape_rotation_flip_and_undetermined():
    from forge import pptx_geom as g
    down = _shape(2, box=(5, 2, 0.5, 1), prst="downArrow", rot=180.0)
    eps = g.arrow_shape_endpoints(down)
    assert eps[0].label == "先端" and eps[0].pt[1] < eps[1].pt[1] and "向き=上" in eps[0].basis
    flipped = _shape(3, box=(5, 2, 1, 0.5), prst="rightArrow", flip_h=True)
    assert "向き=左" in g.arrow_shape_endpoints(flipped)[0].basis
    assert g.open_endpoints(_shape(4, box=(5, 2, 1, 1), prst="circularArrow"), _slide([])) is None


def test_connector_rotation_applied_to_endpoints():
    # 回転90度: 箱の右下角だった終点は中心まわり時計回りで左下側へ移る
    from forge.pptx_model import _rotate
    assert tuple(round(v) for v in _rotate(10, 0, 5, 5, 90)) == (10, 10)
    assert tuple(round(v) for v in _rotate(10, 5, 5, 5, 180)) == (0, 5)


def test_media_extraction_dedupe_and_transcript():
    from forge import loss
    with tempfile.TemporaryDirectory() as d:
        md_dir = Path(d)
        text, stats = pptx_md.convert_with_stats(SAMPLE / "flow-deck.pptx", None, md_dir / "media" / "flow-deck.pptx")
        files = sorted((md_dir / "media" / "flow-deck.pptx").glob("*.png"))
        assert len(files) == 2 and "参照=2箇所" in text          # 同じ画像2配置は1ファイル
        rep = loss.report(SAMPLE / "flow-deck.pptx", stats)
        assert rep["image_transcripts"]["untranscribed"] == 2 and rep["image_transcripts"]["pictures"] == 3
        assert rep["slides_without_detected_lanes"]["lane_slides"] == 2
        assert rep["connector_open_endpoints"]["with_candidate"] == 3
        tr = files[0].with_suffix(".transcript.md")
        tr.write_text("", encoding="utf-8")                       # 空は転記済みにしない
        _, st2 = pptx_md.convert_with_stats(SAMPLE / "flow-deck.pptx", None, md_dir / "media" / "flow-deck.pptx")
        assert loss.report(SAMPLE / "flow-deck.pptx", st2)["image_transcripts"]["transcribed"] == 0
        tr.write_text("転記: LOAN REQUEST\n", encoding="utf-8")
        text3, st3 = pptx_md.convert_with_stats(SAMPLE / "flow-deck.pptx", None, md_dir / "media" / "flow-deck.pptx")
        assert loss.report(SAMPLE / "flow-deck.pptx", st3)["image_transcripts"]["transcribed"] == 1
        assert "転記あり=" in text3 and "LOAN REQUEST" not in text3   # 正本に取り込まない


def test_guide_template_verify_and_no_overwrite():
    import forge_guide
    from forge import pptx_guide
    with tempfile.TemporaryDirectory() as d:
        md_dir = Path(d)
        can = pptx_md.convert(SAMPLE / "flow-deck.pptx")
        (md_dir / "flow-deck.pptx.md").write_text(can, encoding="utf-8")
        argv = sys.argv
        sys.argv = ["forge_guide.py", "template", "--src", str(SAMPLE / "flow-deck.pptx"), "--md", str(md_dir)]
        try:
            assert forge_guide.main() == 0
            dest = md_dir / "flow-deck.pptx.guide.md"
            guide = dest.read_text(encoding="utf-8")
            assert "正本が勝つ" in guide and "forge:mechanical slide=2" in guide and "利用者 / システム" in guide
            dest.write_text(guide + "\nエージェントの記入\n", encoding="utf-8")
            assert forge_guide.main() == 0                        # 既存はスキップ
            assert "エージェントの記入" in dest.read_text(encoding="utf-8")
        finally:
            sys.argv = argv
        sid = sorted(i for n, i in pptx_guide.canonical_ids(can) if n == 2)[0]
        # スライド2のエージェント欄にだけ差し込む
        head, sep, rest = guide.partition("<!-- forge:agent slide=2 -->")
        good = head + sep + f"\n- 流れの読み [スライド2 図形id={sid}]" + rest
        res = pptx_guide.verify(good, can)
        assert res["ok"] and res["citations"] == 1 and res["slides_written"] == [2]
        bad = good.replace(f"図形id={sid}]", "図形id=99999]")
        assert not pptx_guide.verify(bad, can)["ok"]
        uncited = head + sep + "\n- 引用の無い断定" + rest
        assert pptx_guide.verify(uncited, can)["uncited_bullets"]


# ---------------------------------------------------------------- svgBlip 等（手組み pptx）
def _hand_pptx(path):
    """a:blip に @r:embed が無く asvg:svgBlip だけの配置等、実物で踏んだ形を手組みXMLで再現する。"""
    import zipfile
    ns = ('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
          'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
          'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"')
    svg = lambda rid: (f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
                       f'<asvg:svgBlip r:embed="{rid}"/></a:ext></a:extLst>')
    layer = lambda rid: (f'<a:extLst><a:ext uri="{{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}}">'
                         f'<a14:imgProps><a14:imgLayer r:embed="{rid}"/></a14:imgProps></a:ext></a:extLst>')

    def pic(sid, x, attrs="", inner=""):
        return (f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="P{sid}"/></p:nvPicPr>'
                f'<p:blipFill><a:blip{attrs}>{inner}</a:blip></p:blipFill>'
                f'<p:spPr><a:xfrm><a:off x="{x}" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr></p:pic>')

    def slide(body):
        return f'<p:sld {ns}><p:cSld><p:spTree>{body}</p:spTree></p:cSld></p:sld>'

    def rels(items):
        img = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
        return ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(f'<Relationship Id="{i}" Type="{img}" Target="{tgt}"'
                          + (' TargetMode="External"' if tgt.startswith("http") else "") + '/>'
                          for i, tgt in items) + '</Relationships>')

    text_sp = ('<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/></p:nvSpPr>'
               '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>'
               '<p:txBody><a:p><a:r><a:t>手組み本文</a:t></a:r></a:p></p:txBody></p:sp>')
    s1 = text_sp + "".join([
        pic(17, 0, inner=svg("rId1")),                                  # SVGだけ（a:blip に embed 無し）
        pic(18, 1000000, ' r:embed="rId2"', svg("rId3")),               # 両方
        pic(19, 2000000),                                               # 参照なし
        pic(20, 3000000, ' r:embed="rId4"'),                            # パーツ欠落
        pic(21, 4000000, ' r:link="rId5"'),                             # 外部リンク
        pic(22, 5000000, ' r:embed="rId999"'),                          # rels に無い rId
        pic(23, 6000000, ' r:embed="rId6"', layer("rId7")),             # 表示用＋画像レイヤー
        pic(24, 7000000, inner=svg("rId1")),                            # 同じSVGの再配置
    ])
    s2 = "".join([
        pic(17, 0, inner=svg("rId1")),                                  # 同じidで別のSVG
        pic(19, 1000000),                                               # 同じidで参照なし（集約しない）
        pic(25, 2000000, inner=layer("rId2")),                          # レイヤーだけ
    ])
    pres = (f'<p:presentation {ns}><p:sldSz cx="12192000" cy="6858000"/>'
            '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst></p:presentation>')
    sld = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
    pres_rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 f'<Relationship Id="rId1" Type="{sld}" Target="slides/slide1.xml"/>'
                 f'<Relationship Id="rId2" Type="{sld}" Target="slides/slide2.xml"/></Relationships>')
    svg_ns = 'xmlns="http://www.w3.org/2000/svg"'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("ppt/presentation.xml", pres)
        z.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        z.writestr("ppt/slides/slide1.xml", slide(s1))
        z.writestr("ppt/slides/slide2.xml", slide(s2))
        z.writestr("ppt/slides/_rels/slide1.xml.rels", rels([
            ("rId1", "../media/image1.svg"), ("rId2", "../media/image1.png"),
            ("rId3", "../media/image2.svg"), ("rId4", "../media/gone.png"),
            ("rId5", "https://example.invalid/x.png"), ("rId6", "../media/image2.png"),
            ("rId7", "../media/hdphoto1.wdp")]))
        z.writestr("ppt/slides/_rels/slide2.xml.rels", rels([
            ("rId1", "../media/image3.svg"), ("rId2", "../media/hdphoto2.wdp")]))
        z.writestr("ppt/media/image1.svg",
                   f'<svg {svg_ns}><text>SVGだけのラベル</text><text><tspan>二つ目</tspan></text><text> </text></svg>')
        z.writestr("ppt/media/image2.svg", f'<svg {svg_ns}><path d="M0 0h1v1z"/></svg>')
        z.writestr("ppt/media/image3.svg", f'<svg {svg_ns}><text>別スライドのSVG</text></svg>')
        z.writestr("ppt/media/image1.png", b"\x89PNG-fake-1")
        z.writestr("ppt/media/image2.png", b"\x89PNG-fake-2")
        z.writestr("ppt/media/hdphoto1.wdp", b"WDP-1")
        z.writestr("ppt/media/hdphoto2.wdp", b"WDP-2")
    return path


def test_svgblip_extraction_both_and_no_false_aggregation():
    from forge import loss, pptx_guide
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        src = _hand_pptx(d / "hand.pptx")
        text, stats = pptx_md.convert_with_stats(src, None, d / "media" / "hand.pptx")
        files = sorted(q.name for q in (d / "media" / "hand.pptx").iterdir())
        assert len([f for f in files if f.endswith(".svg")]) == 3, files     # SVGだけ・両方・別スライド
        assert len([f for f in files if f.endswith(".png")]) == 2
        assert not [f for f in files if f.endswith(".wdp")]                   # imgLayer は記録のみ
        rep = loss.report(src, stats)
        ms = rep["image_transcripts"]
        assert (ms["pictures"], ms["display_references"], ms["svg_references"]) == (11, 9, 4), ms
        assert (ms["unique_media"], ms["unique_svg_media"], ms["extracted"], ms["untranscribed"]) == (5, 3, 5, 5)
        assert (ms["external_links"], ms["img_layer_references"], ms["img_layer_unique_media"]) == (1, 2, 2)
        assert (ms["missing_part_references"], ms["unresolved_rel_references"],
                ms["unreferenced_pictures"]) == (1, 1, 3)
        assert rep["image_references_unresolved"]["count"] == 5
        assert rep["image_layer_references"]["count"] == 2
        sv = rep["svg_text_elements"]
        assert (sv["count"], sv["text_elements_total"], sv["svg_media"], sv["svg_media_with_text"]) == (3, 4, 3, 2), sv
        # SVGだけの配置を「参照先が無い」と書かない。両方ある配置は両方出す
        line17 = [x for x in text.splitlines() if x.startswith("> 【変換器】id=17:")][0]
        assert "asvg:svgBlip" in line17 and "ppt/media/image1.svg" in line17 and "見つからない" not in line17
        assert "SVG内<text>要素=3（うち空でない2" in line17 and ".transcript.md" in line17
        line18 = [x for x in text.splitlines() if x.startswith("> 【変換器】id=18:")][0]
        assert "画像参照[a:blip]" in line18 and "画像参照[asvg:svgBlip]" in line18
        assert "ppt/media/image1.png" in line18 and "ppt/media/image2.svg" in line18
        # 同じSVGは1項目に参照2箇所、参照なしは配置ごとに別項目（idが同じでも集約しない）
        assert "参照=2箇所（スライド1 id=17[asvg:svgBlip], スライド1 id=24[asvg:svgBlip]）" in text
        for loc in ("スライド1 id=19", "スライド2 id=19", "スライド2 id=25"):
            assert f"(表示用参照なし {loc})" in text, loc
        assert "参照先パーツ ppt/media/gone.png が無い" in text
        assert "rId999 がこのスライドの rels に無い" in text
        assert "外部リンク画像=https://example.invalid/x.png" in text
        assert "ppt/media/hdphoto1.wdp" in text and "抽出・転記の対象外（記録のみ）" in text
        # SVG の本文は正本に入れない（件数だけ）ので、忠実度検証は欠落0・余分0のまま
        assert "SVGだけのラベル" not in text and "別スライドのSVG" not in text
        (d / "hand.pptx.md").write_text(text, encoding="utf-8")
        chk = vf.check_one(src, d / "hand.pptx.md")
        assert chk["missing"] == 0 and chk["residue_chars"] == 0, chk
        assert "asvg:svgBlip" in pptx_guide.template(src, d)
        # SVG にも転記置き場がある
        svg_file = next((d / "media" / "hand.pptx").glob("*.svg"))
        (d / "media" / "hand.pptx" / (svg_file.stem + ".transcript.md")).write_text("転記\n", encoding="utf-8")
        _, st2 = pptx_md.convert_with_stats(src, None, d / "media" / "hand.pptx")
        assert loss.report(src, st2)["image_transcripts"]["transcribed"] == 1


def test_guide_verify_catches_uncited_prose_and_group_id_is_not_citable():
    from forge import pptx_guide
    can = _pptx()
    sid = sorted(i for n, i in pptx_guide.canonical_ids(can) if n == 2)[0]
    body = (f"<!-- forge:agent slide=2 -->\n- 読み [スライド2 図形id={sid}]\n"
            "引用の無い地の文の断定\n### 見出しだけ\n<!-- /forge:agent -->")
    res = pptx_guide.verify(body, can)
    assert not res["ok"] and len(res["uncited_lines"]) == 2, res
    ok = pptx_guide.verify(f"<!-- forge:agent slide=2 -->\n{pptx_guide.PLACEHOLDER}\n"
                           f"- 読み [スライド2 図形id={sid}]\n<!-- /forge:agent -->", can)
    assert not ok["html_comments"] and not ok["uncited_lines"], ok   # 雛形プレースホルダだけはコメントでも通す（部分ガイドなので構造は別）
    groups = [(sl.index, s.id) for sl in pptx_model.load(SAMPLE / "flow-deck.pptx")
              for s in sl.shapes if s.kind == "group"]
    assert groups and not (set(groups) & pptx_guide.canonical_ids(can))   # id はスライド内でしか一意でない


def test_endpoint_on_boundary_is_distance_zero():
    from forge import pptx_geom as g
    from forge.pptx_model import EMU_IN
    c = _cxn(begin=(1, 1), end=(3, 1))
    edge = _shape(2, box=(3, 0.8, 1, 0.4), text="境界")       # 終点が左辺のちょうど上
    sl = _slide([c, edge])
    tip = {e.label: e for e in g.open_endpoints(c, sl)}["終点"]
    assert [(d, ins, s.id) for d, ins, s in tip.cands] == [(0.0, True, 2)]
    assert "内部（境界上を含む）" in g.endpoint_text(tip)
    assert g._dist((3 * EMU_IN, 1 * EMU_IN), edge.box) == (0.0, True)


# ---------------------------------------------------------------- グラフ・SmartArt・OLE（手組みXML）
def _rezip(src, dest, extra=None, replace=None):
    import zipfile
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(dest, "w") as o:
        for n in z.namelist():
            o.writestr(n, (replace or {}).get(n, z.read(n)))
        for n, d in (extra or {}).items():
            o.writestr(n, d)
    return dest


_CHART = """<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>
 <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>架空の貸出件数</a:t></a:r></a:p></c:rich></c:tx></c:title>
 <c:plotArea><c:barChart><c:ser><c:tx><c:v>架空系列</c:v></c:tx>
 <c:cat><c:strRef><c:f>台帳!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/>
 <c:pt idx="0"><c:v>4月</c:v></c:pt><c:pt idx="2"><c:v>6月</c:v></c:pt></c:strCache></c:strRef></c:cat>
 <c:val><c:numRef><c:f>台帳!$B$2:$B$3</c:f><c:numCache><c:formatCode>0.0</c:formatCode>
 <c:pt idx="0"><c:v>8.200000000000001</c:v></c:pt></c:numCache></c:numRef></c:val>
 </c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"""
_CHARTEX = """<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
 <cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f>台帳!$B$2:$B$3</cx:f>
 <cx:lvl ptCount="2" formatCode="General"><cx:pt idx="0">-7</cx:pt><cx:pt idx="1">47</cx:pt></cx:lvl>
 </cx:numDim></cx:data></cx:chartData><cx:chart><cx:title><cx:tx><cx:rich><a:bodyPr/><a:lstStyle/>
 <a:p><a:r><a:t>架空の箱ひげ</a:t></a:r></a:p></cx:rich></cx:tx></cx:title>
 <cx:plotArea><cx:plotAreaRegion><cx:series layoutId="boxWhisker"/></cx:plotAreaRegion></cx:plotArea>
 </cx:chart></cx:chartSpace>"""
_DIAGRAM = """<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst>
 <dgm:pt modelId="m1"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>申請</a:t></a:r></a:p></dgm:t></dgm:pt>
 <dgm:pt modelId="m2" type="asst"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>承認</a:t></a:r></a:p></dgm:t></dgm:pt>
 <dgm:pt modelId="m3"/></dgm:ptLst>
 <dgm:cxnLst><dgm:cxn modelId="c1" srcId="m1" destId="m2"/></dgm:cxnLst></dgm:dataModel>"""


def test_embedded_chart_chartex_smartart_and_verify():
    """参照から辿れないパーツも落とさず、キャッシュは文字列のまま。検証器も同じ範囲を見る。"""
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        src = _rezip(SAMPLE / "numbering.docx", d / "emb.docx",
                     {"word/charts/chart1.xml": _CHART, "word/charts/chart2.xml": _CHARTEX,
                      "word/diagrams/data1.xml": _DIAGRAM})
        md = docx_md.convert(src)
        assert "架空の貸出件数" in md and "> 台帳!$A$2:$A$3" in md and "> 4月 | 6月" in md
        assert "idx=0,2" in md and "8.200000000000001" in md and "formatCode=0.0" in md
        assert "ChartEx" in md and "架空の箱ひげ" in md and "> -7 | 47" in md
        assert "SmartArt図形 modelId=m2 type=asst" in md and "m1->m2" in md
        assert "参照から辿れなかったグラフ・SmartArt" in md
        (d / "emb.docx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "emb.docx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0, r
        (d / "emb.docx.md").write_text(md.replace("架空の箱ひげ", ""), encoding="utf-8")
        assert vf.check_one(src, d / "emb.docx.md")["missing"] == 1   # ChartEx が死角でない
        from forge import loss
        rep = loss.report(src, docx_md.convert_with_stats(src)[1])
        assert rep["charts"]["output"] == 2 and rep["charts"]["chartex"] == 1
        assert rep["smartart"]["output"] == 1 and rep["charts"]["count"] == 0


def test_pptx_ole_in_graphic_frame_alternate_content():
    """実物の think-cell 型: graphicFrame > mc:AlternateContent > p:oleObj（Fallback は数えない）。"""
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            slide = z.read("ppt/slides/slide1.xml").decode()
            rels = z.read("ppt/slides/_rels/slide1.xml.rels").decode()
        frame = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="900" name="ole" hidden="1"/>'
                 '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                 '<p:xfrm><a:off x="0" y="0"/><a:ext cx="9144" cy="9144"/></p:xfrm>'
                 '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
                 '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                 '<mc:Choice Requires="v"><p:oleObj name="架空OLE" r:id="rId900" progId="Fake.App.1">'
                 '<p:embed/></p:oleObj></mc:Choice><mc:Fallback>'
                 '<p:oleObj name="架空OLE" r:id="rId900" progId="Fake.App.1"><p:embed/></p:oleObj>'
                 '</mc:Fallback></mc:AlternateContent></a:graphicData></a:graphic></p:graphicFrame>')
        slide = slide.replace("</p:spTree>", frame + "</p:spTree>")
        rels = rels.replace("</Relationships>",
                            '<Relationship Id="rId900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>')
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "ole.pptx",
                     {"ppt/embeddings/oleObject1.bin": b"fake-ole"},
                     {"ppt/slides/slide1.xml": slide, "ppt/slides/_rels/slide1.xml.rels": rels})
        md, stats = pptx_md.convert_with_stats(src)
        assert md.count("progId=Fake.App.1") == 1 and "8バイト" in md and "中身は未転記" in md
        from forge import loss
        assert loss.report(src, stats)["ole_objects"]["count"] == 1


def test_verify_boundary_consumption_and_formula_coord_trap():
    # 『台帳\nシステム』が『基本台帳\nシステム』の末尾を食わない（実物で誤判定）
    missing, _, residue = vf.match(["基本台帳", "台帳\nシステム"], "住民\n基本台帳\nシステム\n被災者\n台帳\nシステム", False)
    assert missing == [] and residue == "住民システム被災者"
    raw = '- 行19: H19= {数式 =IF(AM20=13,1,2)}\n- 行20: AM20=0 {書式=;;;}'
    assert vf._num_present(raw, "AM20", "0") and not vf._num_present(raw, "AM20", "13")


def test_xlsx_raw_number_string_and_date_like_string():
    """数値は XML の v 文字列のまま（float で桁を変えない）。日付らしい文字列セルを消さない。"""
    import zipfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook()
        wb.active["A1"], wb.active["B1"] = "ex) 1999-01-08", 1
        wb.save(d / "x.xlsx")
        with zipfile.ZipFile(d / "x.xlsx") as z:
            name = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet")][0]
            xml = z.read(name).decode().replace("<v>1</v>", "<v>9.2233720368547697E+18</v>")
        src = _rezip(d / "x.xlsx", d / "y.xlsx", replace={name: xml})
        md = xlsx_md.convert(src)
        assert "B1=9.2233720368547697E+18" in md
        (d / "y.xlsx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "y.xlsx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0, r


def test_xlsx_drawing_text_x14_validation_and_ole():
    import zipfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook()
        wb.active["A1"] = "架空"
        wb.save(d / "x.xlsx")
        with zipfile.ZipFile(d / "x.xlsx") as z:
            names = z.namelist()
            sheet = [n for n in names if n.startswith("xl/worksheets/sheet")][0]
            xml = z.read(sheet).decode()
        xml = xml.replace("<worksheet", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"', 1)
        xml = xml.replace("</worksheet>",
                          '<drawing r:id="rId1"/><oleObjects><oleObject progId="Fake.Sheet" shapeId="1025" r:id="rId2"/></oleObjects>'
                          '<extLst><ext uri="{x}"><x14:dataValidations count="1"><x14:dataValidation type="list">'
                          '<x14:formula1><xm:f>コード!$A$2:$A$9</xm:f></x14:formula1><xm:sqref>B2</xm:sqref>'
                          '</x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>')
        drawing = ('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
                   ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>'
                   '<xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
                   '<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
                   '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="7" name="注記"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/>'
                   '<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>こちらに入力</a:t></a:r></a:p></xdr:txBody>'
                   '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>')
        rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>')
        src = _rezip(d / "x.xlsx", d / "y.xlsx",
                     {"xl/drawings/drawing1.xml": drawing, "xl/embeddings/oleObject1.bin": b"ole",
                      sheet.replace("worksheets/", "worksheets/_rels/") + ".rels": rels},
                     {sheet: xml})
        md = xlsx_md.convert(src)
        assert "> こちらに入力" in md and "アンカー=C2:F4" in md
        assert "> コード!$A$2:$A$9" in md and "progId=Fake.Sheet" in md
        (d / "y.xlsx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "y.xlsx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0, r
        from forge import loss
        rep = loss.report(src)
        assert rep["ole_objects"]["count"] == 1 and rep["data_validations"]["x14_output"] == 1
        assert rep["drawing_text_shapes"]["output"] == 1



# ---------------------------------------------------------------- CLI・再帰変換
def _tree(d):
    """ネスト・同名・対象外・失敗を含む合成ツリー。"""
    import shutil
    src = Path(d) / "src"
    (src / "業務" / "詳細").mkdir(parents=True)
    (src / "別部署").mkdir()
    (src / ".git").mkdir()
    (src / "空").mkdir()
    shutil.copy(SAMPLE / "numbering.docx", src / "業務" / "要件.docx")
    shutil.copy(SAMPLE / "requirements.docx", src / "別部署" / "要件.docx")   # 同名・別内容
    shutil.copy(SAMPLE / "flow-deck.pptx", src / "業務" / "詳細" / "フロー.pptx")
    shutil.copy(SAMPLE / "requirements.xlsx", src / "台帳.xlsx")
    shutil.copy(SAMPLE / "flow.png", src / "業務" / "図.png")
    (src / "壊れた.docx").write_bytes(b"not a zip")
    (src / "旧版.doc").write_bytes(b"x")
    (src / "資料.jpg").write_bytes(b"x")
    (src / "~$要件.docx").write_bytes(b"x")
    (src / "._台帳.xlsx").write_bytes(b"x")
    (src / ".git" / "中身.docx").write_bytes(b"x")
    try:
        (src / "リンク.docx").symlink_to(src / "台帳.xlsx")
    except OSError:
        pass
    return src


def test_cli_recursive_tree_same_name_skips_and_failure():
    import context_forge
    import json
    with tempfile.TemporaryDirectory() as d:
        src, out = _tree(d), Path(d) / "out"
        rc = context_forge.main(["convert", "--src", str(src), "--out", str(out), "--no-images"])
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        loss = json.loads((out / "_loss.json").read_text(encoding="utf-8"))
        a = (out / "業務" / "要件.docx.md").read_text(encoding="utf-8")
        b = (out / "別部署" / "要件.docx.md").read_text(encoding="utf-8")
        assert rc == 1 and [f["file"] for f in rep["failed"]] == ["壊れた.docx"]   # 1件失敗でも残りは変換
        assert a != b and "要件.docx" in a                        # 同名は構造保持で衝突しない
        assert (out / "業務" / "詳細" / "フロー.pptx.md").exists()
        assert list((out / "業務" / "詳細" / "media" / "フロー.pptx").glob("*.png"))  # メディアも資料のフォルダへ
        assert "転記ファイルが無いため未変換" in (out / "業務" / "図.png.md").read_text(encoding="utf-8")
        reasons = {x["file"]: x["reason"] for x in rep["skipped"]}
        assert "未対応" in reasons["旧版.doc"] and "未対応" in reasons["資料.jpg"]
        assert "一時ファイル" in reasons["~$要件.docx"] and "隠し" in reasons["._台帳.xlsx"]
        assert "隠しフォルダ" in reasons[".git"] and ".git/中身.docx" not in reasons   # 中に入らない
        assert "空フォルダ" in reasons["空"]
        if (src / "リンク.docx").is_symlink():
            assert "シンボリックリンク" in reasons["リンク.docx"]
        assert "業務/要件.docx" in loss and "別部署/要件.docx" in loss      # 鍵は相対パス
        # 検証器も同じ範囲: 壊れた1件は MDなしとして報告され、他は欠落0・余分0
        rc = context_forge.main(["verify", "--src", str(src), "--md", str(out)])
        res = json.loads((out / "_fidelity.json").read_text(encoding="utf-8"))
        assert rc == 1
        assert [r["file"] for r in res if r.get("status") and r["status"] != "png_copy"] == ["壊れた.docx"]
        assert [r for r in res if r.get("status") == "png_copy"][0]["image_missing"] == 0
        ok = [r for r in res if not r.get("status")]
        assert {r["file"] for r in ok} == {"業務/要件.docx", "別部署/要件.docx",
                                           "業務/詳細/フロー.pptx", "台帳.xlsx"}
        assert all(r["missing"] == 0 and r["residue_chars"] == 0 for r in ok)
        # ガイド雛形も正本と同じフォルダへ
        assert context_forge.main(["guide", "template", "--src", str(src), "--md", str(out)]) == 0
        guide = out / "業務" / "詳細" / "フロー.pptx.guide.md"
        assert guide.exists() and context_forge.main(["guide", "verify", str(guide)]) == 0


def test_cli_out_inside_src_and_bad_roots_and_no_recursive():
    import forge_md
    import json
    import shutil
    with tempfile.TemporaryDirectory() as d:
        src = Path(d) / "src"
        (src / "子").mkdir(parents=True)
        shutil.copy(SAMPLE / "numbering.docx", src / "子" / "a.docx")
        out = src / "変換結果"
        for _ in range(2):   # 2回目も自分の出力を食わない
            assert forge_md.main(["--src", str(src), "--out", str(out)]) == 0
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep["converted"] == ["子/a.docx"]
        assert rep["skipped"] == [{"file": "変換結果", "reason": "出力フォルダ自体（再帰から除外）"}]
        assert forge_md.main(["--src", str(src), "--out", str(src)]) == 2
        assert forge_md.main(["--src", str(src / "子"), "--out", str(src)]) == 2   # 入力が出力の中
        assert forge_md.main(["--src", str(Path(d) / "無い"), "--out", str(Path(d) / "o")]) == 2
        flat = Path(d) / "flat"
        assert forge_md.main(["--src", str(src), "--out", str(flat), "--no-recursive"]) == 0
        rep = json.loads((flat / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep["converted"] == [] and any("--no-recursive" in x["reason"] for x in rep["skipped"])


def test_cli_case_collision_slide_stem_and_fail_fast():
    import forge_md
    import json
    import shutil
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir()
        shutil.copy(SAMPLE / "numbering.docx", src / "A.docx")
        shutil.copy(SAMPLE / "requirements.docx", src / "a.docx")
        if len(list(src.iterdir())) == 2:   # 大文字小文字を区別しないFSでは同居できない
            assert forge_md.main(["--src", str(src), "--out", str(out)]) == 1
            rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
            assert {f["file"] for f in rep["failed"]} == {"A.docx", "a.docx"}
            assert sorted(q.name for q in out.glob("*.md")) == ["_image-priority.md", "_index.md"]   # 資料のMDは無い
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir()
        shutil.copy(SAMPLE / "flow-deck.pptx", src / "flow.pptx")
        shutil.copy(SAMPLE / "flow-deck.pptx", src / "flow.PPTX")
        if len(list(src.iterdir())) == 2:
            # 出力MD名自体が大文字小文字だけ違うので衝突として両方止まる（画像の上書きも起きない）
            assert forge_md.main(["--src", str(src), "--out", str(out)]) == 1
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir()
        (src / "0壊れた.docx").write_bytes(b"x")
        shutil.copy(SAMPLE / "numbering.docx", src / "z.docx")
        assert forge_md.main(["--src", str(src), "--out", str(out), "--fail-fast"]) == 1
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep["not_attempted"] == ["z.docx"] and rep["converted"] == []


def test_cli_single_file_transcript_and_usage():
    import context_forge
    import forge_md
    import shutil
    assert context_forge.main(["--help"]) == 0 and context_forge.main(["bogus"]) == 2
    assert context_forge.main([]) == 2
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "out"
        assert forge_md.main(["--src", str(SAMPLE / "numbering.docx"), "--out", str(out)]) == 0
        assert (out / "numbering.docx.md").exists()
        src = Path(d) / "src"
        src.mkdir()
        shutil.copy(SAMPLE / "flow.png", src / "図1.png")
        shutil.copy(SAMPLE / "flow.png", src / "図2.png")
        tr = Path(d) / "t.md"
        tr.write_text("転記本文", encoding="utf-8")
        # 共有の転記を複数の画像に黙って当てない
        assert forge_md.main(["--src", str(src), "--out", str(out), "--transcript", str(tr)]) == 2
        (src / "図1.png.transcript.md").write_text("図1の転記", encoding="utf-8")
        assert forge_md.main(["--src", str(src), "--out", str(out)]) == 0
        assert "図1の転記" in (out / "図1.png.md").read_text(encoding="utf-8")
        assert "未変換" in (out / "図2.png.md").read_text(encoding="utf-8")
        (out / "図2.png.transcript.md").write_text("図2の転記（出力側）", encoding="utf-8")
        assert forge_md.main(["--src", str(src), "--out", str(out)]) == 0
        assert "図2の転記" in (out / "図2.png.md").read_text(encoding="utf-8")


# ---------------------------------------------------------------- docx 変更履歴ガード（合成XMLのみ）
_REV_NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
           ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
           ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"')


def _rev_docx(path, body="<w:p><w:r><w:t>架空の本文</w:t></w:r></w:p>", extra=None):
    _make_docx(path, f"<w:document {_REV_NS}><w:body>{body}</w:body></w:document>", extra)
    return path


def _rev_part(root, inner):
    return f"<w:{root} {_REV_NS}>{inner}</w:{root}>"


def _tracked_error(fn):
    import docx_revisions
    try:
        fn()
    except docx_revisions.TrackedChangesError as ex:
        return ex
    raise AssertionError("TrackedChangesError が上がらなかった")


def test_docx_tracked_ins_del_stops_without_leaking_text_or_author():
    with tempfile.TemporaryDirectory() as d:
        src = _rev_docx(Path(d) / "a.docx",
                        '<w:p><w:ins w:id="1" w:author="架空作者タロウ"><w:r><w:t>架空の挿入文</w:t></w:r></w:ins>'
                        '<w:del w:id="2" w:author="架空作者タロウ"><w:r><w:delText>架空の削除文</w:delText></w:r></w:del></w:p>')
        ex = _tracked_error(lambda: docx_md.convert(src))
        # w:del の中の delText は二重に数えない。本文・作者名は警告にもレポートにも出さない
        assert ex.scan.as_dict()["counts"] == {"w:del": 1, "w:ins": 1}, ex.scan.as_dict()
        assert ex.scan.as_dict()["by_part"] == {"word/document.xml": {"w:del": 1, "w:ins": 1}}
        assert "架空作者タロウ" not in str(ex) and "架空の削除文" not in str(ex) and "架空の挿入文" not in str(ex)
        assert "承諾/却下を人間が決めて" in str(ex)
        orphan = _rev_docx(Path(d) / "b.docx",
                           "<w:p><w:r><w:delText>孤立</w:delText><w:delInstrText> SEQ </w:delInstrText></w:r></w:p>")
        ex = _tracked_error(lambda: docx_md.convert(orphan))   # 規格上不正でも黙って落とさない
        assert ex.scan.as_dict()["counts"] == {"w:delInstrText": 1, "w:delText": 1}


def test_docx_tracked_every_element_kind_is_detected():
    import docx_revisions
    w = ["ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveFromRangeEnd",
         "moveToRangeStart", "moveToRangeEnd", "delText", "delInstrText",
         "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart",
         "customXmlDelRangeEnd", "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
         "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
         "cellIns", "cellDel", "cellMerge", "rPrChange", "pPrChange", "tblPrChange",
         "tblPrExChange", "tblGridChange", "trPrChange", "tcPrChange", "sectPrChange",
         "numberingChange"]
    w14 = ["conflictIns", "conflictDel", "customXmlConflictInsRangeStart",
           "customXmlConflictInsRangeEnd", "customXmlConflictDelRangeStart",
           "customXmlConflictDelRangeEnd"]
    assert docx_revisions.REVISION_ELEMENTS == frozenset(w + w14)   # 一覧の欠けをテスト側でも固定する
    with tempfile.TemporaryDirectory() as d:
        for prefix, names in (("w", w), ("w14", w14)):
            for name in names:
                src = _rev_docx(Path(d) / "x.docx", f"<w:p><{prefix}:{name}/></w:p>")
                scan = docx_revisions.scan_docx(src)
                assert scan.as_dict()["counts"] == {f"{prefix}:{name}": 1}, (name, scan.as_dict())


def test_docx_tracked_places_parts_and_unreadable_part():
    import docx_revisions
    with tempfile.TemporaryDirectory() as d:
        # 段落マーク・行・セル・プロパティ変更（中の変更前プロパティの写しは数えない）
        body = ('<w:p><w:pPr><w:rPr><w:ins w:id="1"/></w:rPr>'
                '<w:pPrChange w:id="2"><w:pPr><w:rPr><w:del w:id="9"/></w:rPr></w:pPr></w:pPrChange></w:pPr>'
                '<w:r><w:t>架空</w:t></w:r></w:p>'
                '<w:tbl><w:tr><w:trPr><w:del w:id="3"/></w:trPr>'
                '<w:tc><w:tcPr><w:cellMerge w:id="4"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>')
        scan = docx_revisions.scan_docx(_rev_docx(Path(d) / "a.docx", body))
        assert scan.as_dict()["counts"] == {"w:cellMerge": 1, "w:del": 1, "w:ins": 1, "w:pPrChange": 1}, scan.as_dict()
        # 本文が綺麗でも、他のパーツの履歴で止まる（定型でない直下パーツ名・glossary 含む）
        extra = {"word/header1.xml": _rev_part("hdr", '<w:p><w:ins w:id="1"/></w:p>'),
                 "word/comments.xml": _rev_part("comments", '<w:comment w:id="0"><w:p><w:del w:id="2"/></w:p></w:comment>'),
                 "word/footnotes.xml": _rev_part("footnotes", "<w:p><w:pPr><w:pPrChange/></w:pPr></w:p>"),
                 "word/styles.xml": _rev_part("styles", "<w:style><w:rPr><w:rPrChange/></w:rPr></w:style>"),
                 "word/numbering.xml": _rev_part("numbering", "<w:numPr><w:numberingChange/></w:numPr>"),
                 "word/extra-story.xml": _rev_part("document", '<w:p><w:moveTo w:id="3"/></w:p>'),
                 "word/glossary/document.xml": _rev_part("document", "<w:p><w:cellIns/></w:p>"),
                 # 走査範囲の外（DrawingML・customXml データ）は数えない
                 "word/charts/chart1.xml": _rev_part("document", '<w:p><w:ins w:id="8"/></w:p>'),
                 "customXml/item1.xml": _rev_part("document", '<w:p><w:ins w:id="8"/></w:p>')}
        src = _rev_docx(Path(d) / "b.docx", extra=extra)
        scan = docx_revisions.scan_docx(src)
        assert set(scan.by_part) == set(extra) - {"word/charts/chart1.xml", "customXml/item1.xml"}, scan.as_dict()
        assert scan.total == 7
        _tracked_error(lambda: docx_md.convert(src))
        broken = _rev_docx(Path(d) / "c.docx", extra={"word/header1.xml": "<w:hdr"})
        try:
            docx_md.convert(broken)
            raise AssertionError("読めないパーツを通してしまった")
        except ValueError as ex:
            assert "変更履歴の有無を確認できません" in str(ex)


def test_docx_track_revisions_setting_only_warns_and_clean_doc_passes():
    import context_forge
    import json
    from forge import loss
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir()
        # 設定 ON（属性なし）＋ rsid ＋ mc:Fallback 内の写しだけなら、未確定の変更ではない
        on = _rev_docx(src / "on.docx",
                       '<w:p w:rsidR="00AB"><w:r w:rsidRPr="00CD"><w:t>架空の本文</w:t></w:r>'
                       '<mc:Fallback><w:ins w:id="1"/></mc:Fallback></w:p>',
                       {"word/settings.xml": _rev_part("settings", "<w:trackRevisions/>")})
        _, stats = docx_md.convert_with_stats(on)
        assert stats.track_revisions is True
        assert loss.report(on, stats)["tracked_changes"]["track_revisions_setting"] is True
        assert context_forge.main(["convert", "--src", str(src), "--out", str(out)]) == 0   # 警告だけでは失敗にしない
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep["converted"] == ["on.docx"] and [x["file"] for x in rep["warnings"]] == ["on.docx"]
        assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 0
        res = json.loads((out / "_fidelity.json").read_text(encoding="utf-8"))
        assert res[0]["missing"] == 0 and res[0]["track_revisions_setting"] is True
        off = _rev_docx(Path(d) / "off.docx",
                        extra={"word/settings.xml": _rev_part("settings", '<w:trackRevisions w:val="0"/>')})
        md, stats = docx_md.convert_with_stats(off)
        assert stats.track_revisions is False and "架空の本文" in md
        assert loss.report(off, stats)["tracked_changes"]["count"] == 0


def test_cli_tracked_docx_continues_reports_and_marks_stale_output():
    import context_forge
    import forge_md
    import json
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir()
        out.mkdir()
        _rev_docx(src / "a綺麗.docx")
        _rev_docx(src / "b履歴.docx", '<w:p><w:ins w:id="1" w:author="架空作者タロウ">'
                                      '<w:r><w:t>架空の挿入文</w:t></w:r></w:ins></w:p>')
        _rev_docx(src / "c綺麗.docx")
        (out / "b履歴.docx.md").write_text("古い出力\n", encoding="utf-8")
        assert context_forge.main(["convert", "--src", str(src), "--out", str(out)]) == 1
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep["converted"] == ["a綺麗.docx", "c綺麗.docx"]   # 1件止まっても残りは続行
        f = rep["failed"][0]
        assert f["file"] == "b履歴.docx" and f["status"] == "tracked_changes"
        assert f["tracked_changes"]["counts"] == {"w:ins": 1} and f["stale_output_present"] is True
        assert "今回の変換結果ではありません" in f["error"]
        assert "架空作者タロウ" not in json.dumps(rep, ensure_ascii=False)
        assert "架空の挿入文" not in json.dumps(rep, ensure_ascii=False)
        assert (out / "b履歴.docx.md").read_text(encoding="utf-8") == "古い出力\n"   # 消さないが使わせない
        assert "b履歴.docx" not in json.loads((out / "_loss.json").read_text(encoding="utf-8"))
        # --fail-fast では履歴でも止まり、未処理分が残る
        out2 = Path(d) / "out2"
        assert forge_md.main(["--src", str(src), "--out", str(out2), "--fail-fast"]) == 1
        rep2 = json.loads((out2 / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep2["converted"] == ["a綺麗.docx"] and rep2["not_attempted"] == ["c綺麗.docx"]
        assert rep2["failed"][0]["stale_output_present"] is False
        assert not (out2 / "b履歴.docx.md").exists()   # MDは作らない


def test_verify_tracked_docx_never_passes_with_stale_or_missing_md():
    import context_forge
    import json
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir()
        out.mkdir()
        _rev_docx(src / "a綺麗.docx")
        tracked = _rev_docx(src / "b履歴.docx")                    # まず綺麗な版で正本MDを作る
        (out / "b履歴.docx.md").write_text(docx_md.convert(tracked), encoding="utf-8")
        _rev_docx(tracked, '<w:p><w:ins w:id="1"><w:r><w:t>架空の本文</w:t></w:r></w:ins></w:p>')
        # 断片だけなら古いMDと一致して欠落0になる形でも、ガードが先に止める
        _tracked_error(lambda: vf.check_one(tracked, out / "b履歴.docx.md"))
        _rev_docx(src / "c履歴MDなし.docx", '<w:p><w:del w:id="1"><w:r><w:delText>架空</w:delText></w:r></w:del></w:p>')
        (out / "a綺麗.docx.md").write_text(docx_md.convert(src / "a綺麗.docx"), encoding="utf-8")
        assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 1
        res = {r["file"]: r for r in json.loads((out / "_fidelity.json").read_text(encoding="utf-8"))}
        assert res["a綺麗.docx"]["missing"] == 0 and res["a綺麗.docx"]["residue_chars"] == 0
        assert res["b履歴.docx"]["status"] == "tracked_changes"
        assert res["b履歴.docx"]["stale_output_present"] is True and "missing" not in res["b履歴.docx"]
        assert res["c履歴MDなし.docx"]["status"] == "tracked_changes"   # MDなしではなく理由を言う
        assert res["c履歴MDなし.docx"]["tracked_changes"]["counts"] == {"w:del": 1}


# ---------------------------------------------------------------- pdf
def test_pdf_sample_drawing_lines_and_structure():
    from forge import loss, pdf_md
    with tempfile.TemporaryDirectory() as d:
        media = Path(d) / "media" / "loan-guide.pdf"
        md, stats = pdf_md.convert_with_stats(SAMPLE / "loan-guide.pdf", media)
        assert stats.pages == 3 and not stats.no_text_layer
        # ヘッダー・ページ番号も描画行として落とさない。表はセル構造を捏造せず座標つき断片
        assert "社内備品貸出ガイド（架空）" in md and "| [x=290.0-299.0 9pt] 1" in md
        assert "[x=70.0-94.0 12pt] 区分 | [x=190.0-214.0 12pt] 期間" in md
        assert "| 区分 |" not in md                      # GFM 表にしていない
        # 多段組みは行ごとに混ざる（限界の実証。座標は残る）
        assert "左段の一行目。 | [x=320.0-404.0 12pt] 右段の一行目。" in md
        assert "12pt 白文字] 【白文字】" in md and "12pt 不可視] 【不可視】" in md
        assert "- 縦書き x=" in md and "縦書きの注記" in md
        assert "- 回転90度 " in md and "回転した注記" in md
        # 補助テキスト: 文書情報・しおり・注釈・リンク・フォーム
        for x in ("> 社内備品貸出ガイド（架空）", "しおり 深さ1 行き先=ページ2",
                  "> 閾値は未確定。部門長に確認すること。", "> https://example.invalid/loan",
                  "> 申請者名", "> 架空 花子"):
            assert x in md, x
        imgs = list(media.glob("*.png"))
        assert len(imgs) == 1 and "転記 未了" in md
        rep = loss.report(SAMPLE / "loan-guide.pdf", stats)
        assert rep["image_transcripts"]["count"] == 1 and rep["vector_graphics"]["count"] == 8
        assert rep["pages_without_text"]["count"] == 0 and rep["unmapped_chars"]["count"] == 0
        # 転記を書いて再変換すると喪失へ反映され、正本には転記本文が入らない
        (media / (imgs[0].stem + ".transcript.md")).write_text("転記本文マーカー\n", encoding="utf-8")
        md2, stats2 = pdf_md.convert_with_stats(SAMPLE / "loan-guide.pdf", media)
        assert "転記 済み" in md2 and "転記本文マーカー" not in md2
        assert loss.report(SAMPLE / "loan-guide.pdf", stats2)["image_transcripts"]["count"] == 0


def test_pdf_verify_multiset_detects_missing_extra_and_aux():
    from forge import pdf_md
    with tempfile.TemporaryDirectory() as d:
        md = Path(d) / "a.pdf.md"
        text = pdf_md.convert(SAMPLE / "loan-guide.pdf")
        md.write_text(text, encoding="utf-8")
        r = vf.check_one(SAMPLE / "loan-guide.pdf", md)
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["pdf_format"]["aux_missing"] == 0, r
        assert r["fragments"] > 300 and r["pdf_format"]["pages"] == 3
        # 描画行の文字を1つ消す・足すと、ページ単位で検出する
        md.write_text(text.replace("申請者は備品を検索し", "申請者は備品を検索", 1), encoding="utf-8")
        r = vf.check_one(SAMPLE / "loan-guide.pdf", md)
        assert r["missing"] == 1 and r["pdf_format"]["per_page_diff"][0]["page"] == 1
        md.write_text(text.replace("申請者は備品を", "申請者は備品をX", 1), encoding="utf-8")
        assert vf.check_one(SAMPLE / "loan-guide.pdf", md)["residue_chars"] == 1
        # 別ページへ移しても検出する（同じページ内の入れ替えは見えないのが定義）
        moved = text.replace("通常貸出", "", 1).replace("3. 申請欄", "3. 申請欄通常貸出", 1)
        md.write_text(moved, encoding="utf-8")
        r = vf.check_one(SAMPLE / "loan-guide.pdf", md)
        assert r["missing"] == 4 and r["residue_chars"] == 4
        # 注釈本文の書き落としは補助テキストで検出する
        md.write_text(text.replace("> 閾値は未確定。部門長に確認すること。\n", ""), encoding="utf-8")
        assert vf.check_one(SAMPLE / "loan-guide.pdf", md)["pdf_format"]["aux_missing"] == 1


def test_pdf_scan_password_broken_and_cli():
    import context_forge
    import json
    import make_sample_pdf
    from pypdf import PdfWriter
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        (src / "子").mkdir(parents=True)
        make_sample_pdf.make_simple(src / "本文.pdf")
        make_sample_pdf.make_simple(src / "子" / "本文.pdf", "別フォルダの同名。")
        make_sample_pdf.make_scan(src / "スキャン.pdf")
        (src / "壊れた.pdf").write_bytes(b"%PDF-1.7 not really a pdf")
        w = PdfWriter(clone_from=str(SAMPLE / "loan-guide.pdf"))
        w.encrypt(user_password="secret")
        w.write(str(src / "鍵付き.pdf"))
        w = PdfWriter(clone_from=str(SAMPLE / "loan-guide.pdf"))
        w.encrypt(user_password="", owner_password="owner")
        w.write(str(src / "空パスワード.pdf"))
        (out).mkdir()
        (out / "鍵付き.pdf.md").write_text("古い出力\n", encoding="utf-8")
        assert context_forge.main(["convert", "--src", str(src), "--out", str(out)]) == 1
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        failed = {f["file"]: f for f in rep["failed"]}
        assert set(rep["converted"]) == {"本文.pdf", "子/本文.pdf", "空パスワード.pdf"}
        assert failed["スキャン.pdf"]["status"] == "no_text_layer"
        assert failed["鍵付き.pdf"]["status"] == "password_protected"
        assert failed["鍵付き.pdf"]["stale_output_present"] is True
        assert "status" not in failed["壊れた.pdf"]       # 壊れた1件で残りは続行済み
        # スキャンは MD・画像・喪失レポートが転記の足場として残るが、成功には数えない
        scan_md = (out / "スキャン.pdf.md").read_text(encoding="utf-8")
        assert "テキスト層の文字は無い" in scan_md and list((out / "media" / "スキャン.pdf").glob("*.png"))
        losses = json.loads((out / "_loss.json").read_text(encoding="utf-8"))
        assert losses["スキャン.pdf"]["pages_without_text"]["count"] == 1
        assert "空パスワードで開けた" in (out / "空パスワード.pdf.md").read_text(encoding="utf-8")
        # 検証: 古いMDがあってもパスワードで止まり、スキャンは欠落0にならない
        assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 1
        res = {r["file"]: r for r in json.loads((out / "_fidelity.json").read_text(encoding="utf-8"))}
        assert res["鍵付き.pdf"]["status"] == "password_protected" and "missing" not in res["鍵付き.pdf"]
        assert res["スキャン.pdf"]["status"] == "no_text_layer"
        assert res["本文.pdf"]["missing"] == 0 and res["子/本文.pdf"]["missing"] == 0
        assert res["空パスワード.pdf"]["missing"] == 0 and res["空パスワード.pdf"]["residue_chars"] == 0


def test_pdf_unmapped_chars_and_limits():
    import make_sample_pdf
    from forge import loss, pdf_md
    with tempfile.TemporaryDirectory() as d:
        p = make_sample_pdf.make_simple(Path(d) / "no-tu.pdf", "架空の本文です。", to_unicode=False)
        text, stats = pdf_md.convert_with_stats(p)
        assert "�" * 8 in text and sum(stats.undefined.values()) == 8
        assert loss.report(p, stats)["unmapped_chars"]["count"] == 8
        md = Path(d) / "no-tu.pdf.md"
        md.write_text(text, encoding="utf-8")
        r = vf.check_one(p, md)      # pypdf が読める分は欠落として表に出る（黙って合格にしない）
        assert r["pdf_format"]["unmapped_in_md"] == 8 and r["missing"] == 8
        orig = pdf_md.MAX_PAGES
        pdf_md.MAX_PAGES = 2
        try:
            try:
                pdf_md.convert(SAMPLE / "loan-guide.pdf")
                raise AssertionError("上限超過が通った")
            except pdf_md.PdfLimitError:
                pass
        finally:
            pdf_md.MAX_PAGES = orig


def test_pdf_poppler_oracle_is_reference_only():
    # --pdf は pdf 形式では LibreOffice を通さず pdftotext との差（無ければ理由つきスキップ）
    with tempfile.TemporaryDirectory() as d:
        from forge import pdf_md
        md = Path(d) / "a.pdf.md"
        md.write_text(pdf_md.convert(SAMPLE / "loan-guide.pdf"), encoding="utf-8")
        r = vf.pdf_check(SAMPLE / "loan-guide.pdf", md, [])
        assert r["status"] in ("ok", "skipped")
        if r["status"] == "ok":
            assert "poppler" in r and "numbering" not in r
        else:
            assert "pdftotext" in r["reason"]


def test_pdf_attachment_and_javascript_not_executed_or_extracted():
    from forge import pdf_md
    from pypdf import PdfWriter
    with tempfile.TemporaryDirectory() as d:
        w = PdfWriter(clone_from=str(SAMPLE / "loan-guide.pdf"))
        w.add_attachment("架空メモ.txt", b"attachment body marker")
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            w.add_js("app.alert('x')")
        p = Path(d) / "att.pdf"
        w.write(str(p))
        text, stats = pdf_md.convert_with_stats(p, Path(d) / "media")
        assert [a["name"] for a in stats.attachments] == ["架空メモ.txt"]
        assert stats.javascript + stats.actions >= 1
        assert "attachment body marker" not in text and "展開していない" in text
        md = Path(d) / "att.pdf.md"
        md.write_text(text, encoding="utf-8")
        assert vf.check_one(p, md)["pdf_format"]["aux_missing"] == 0


def test_pdf_syntax_chars_and_rotated_page():
    import make_sample_pdf
    from forge import pdf_md
    from pypdf import PdfWriter
    with tempfile.TemporaryDirectory() as d:
        p = make_sample_pdf.make_simple(Path(d) / "syn.pdf", "a|b\\c<br>d [x=1] <!-- e")
        md = Path(d) / "syn.pdf.md"
        md.write_text(pdf_md.convert(p), encoding="utf-8")
        r = vf.check_one(p, md)
        assert r["missing"] == 0 and r["residue_chars"] == 0, r
        w = PdfWriter(clone_from=str(SAMPLE / "loan-guide.pdf"))
        for page in w.pages:
            page.rotate(90)
        rot = Path(d) / "rot.pdf"
        w.write(str(rot))
        text, stats = pdf_md.convert_with_stats(rot)
        assert "回転 90度" in text and stats.rotated_chars > 300
        assert "区分" in text and "期間" in text       # 回転行でも断片に分ける
        md.write_text(text, encoding="utf-8")
        r = vf.check_one(rot, md)
        assert r["missing"] == 0 and r["residue_chars"] == 0, r


def test_pdf_verify_detects_unmarked_additions_outside_drawing_lines():
    # 独立検証の再現: 描画行外の無印追加・捏造注釈・注釈行の重複が欠落0・余分0で通っていた
    import context_forge
    from forge import pdf_md
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir(); out.mkdir()
        (src / "a.pdf").write_bytes((SAMPLE / "loan-guide.pdf").read_bytes())
        md = out / "a.pdf.md"
        text = pdf_md.convert(src / "a.pdf")
        for added in ("捏造された承認条件は不要である。\n",          # 無印の追加
                      "> 捏造された注釈\n",                            # 原文引用の形の捏造
                      "> 閾値は未確定。部門長に確認すること。\n",      # 注釈行の重複
                      "- y=1.0-2.0: [x=1.0-2.0 12pt] 捏造の描画行\n"):  # 描画行節の外の描画行風
            md.write_text(text + added, encoding="utf-8")
            r = vf.check_one(src / "a.pdf", md)
            assert r["missing"] == 0 and r["residue_chars"] > 0, (added, r)
            assert r["pdf_format"]["aux_residue_chars"] == r["residue_chars"]
            assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 1
        md.write_text(text, encoding="utf-8")   # 正本そのものは誤余分なし
        assert vf.check_one(src / "a.pdf", md)["residue_chars"] == 0
        assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 0


def test_pdf_aux_literal_br_pipe_and_comment_survive():
    # 独立検証の再現: Title の literal <br> が改行印と混ざり、原文があるのに補助欠落1だった
    from forge import pdf_md
    from pypdf import PdfWriter
    with tempfile.TemporaryDirectory() as d:
        w = PdfWriter(clone_from=str(SAMPLE / "loan-guide.pdf"))
        w.add_metadata({"/Title": "Title<br>literal and | pipe \\ back <!-- x --> > end\nsecond"})
        p = Path(d) / "t.pdf"
        w.write(str(p))
        text = pdf_md.convert(p)
        assert "> Title\\<br>literal and | pipe \\\\ back \\<!-- x --> > end<br>second" in text
        md = Path(d) / "t.pdf.md"
        md.write_text(text, encoding="utf-8")
        r = vf.check_one(p, md)
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["pdf_format"]["aux_missing"] == 0, r


def _pdf_with_image(path, attrs, compress=False):
    import make_sample_pdf
    b = make_sample_pdf.PdfBuilder()
    img = b.stream(b.reserve(), attrs, b"\x00" * 16, compress=compress)
    ops = b.text(60, 750, 12, "架空の本文。") + b"q 100 0 0 100 60 600 cm /Im1 Do Q\n"
    return make_sample_pdf._finish(b, path, [ops], image=img)[0]


def test_pdf_unextracted_images_are_counted_loss_not_breakdown_only():
    # 独立検証の再現: 未抽出だけの資料が image_transcripts.count=0 で「喪失なし」と出ていた
    from forge import loss, pdf_md
    with tempfile.TemporaryDirectory() as d:
        p = _pdf_with_image(Path(d) / "ccitt.pdf",
                            b"/Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray "
                            b"/BitsPerComponent 1 /Filter /CCITTFaxDecode")
        _, stats = pdf_md.convert_with_stats(p, Path(d) / "media")
        rep = loss.report(p, stats)
        assert rep["image_transcripts"]["count"] == 0 and rep["unextracted_images"]["count"] == 1
        assert "unextracted_images=1" in loss.summary_line("ccitt.pdf", rep)
        assert "喪失なし" not in loss.summary_line("ccitt.pdf", rep)
        # 画像1件の画素上限超過は資料全体の失敗ではなく、その画像だけ未抽出
        big = _pdf_with_image(Path(d) / "big.pdf",
                              b"/Type /XObject /Subtype /Image /Width 9000 /Height 8000 "
                              b"/ColorSpace /DeviceRGB /BitsPerComponent 8", compress=True)
        text, stats = pdf_md.convert_with_stats(big, Path(d) / "media2")
        assert "架空の本文。" in text
        assert loss.report(big, stats)["unextracted_images"]["count"] == 1
        assert "画素数の上限超過" in stats.images[0]["reason"]


def test_pdf_verify_limits_zero_pages_and_stale_outputs():
    import context_forge
    import json
    from forge import pdf_md
    from pypdf import PdfWriter
    assert (vf.PDF_MAX_BYTES, vf.PDF_MAX_PAGES) == (pdf_md.MAX_BYTES, pdf_md.MAX_PAGES)  # 上限のずれ検出
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        src.mkdir(); out.mkdir()
        PdfWriter().write(str(src / "0頁.pdf"))
        (src / "壊れた.pdf").write_bytes(b"%PDF-1.7 not really a pdf")
        w = PdfWriter(); w.add_blank_page(595, 842); w.write(str(src / "白紙.pdf"))
        for name in ("0頁.pdf", "壊れた.pdf"):
            (out / (name + ".md")).write_text("古い出力\n", encoding="utf-8")
        assert context_forge.main(["convert", "--src", str(src), "--out", str(out)]) == 1
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        failed = {f["file"]: f for f in rep["failed"]}
        assert failed["0頁.pdf"]["stale_output_present"] is True
        assert failed["壊れた.pdf"]["stale_output_present"] is True
        assert "抽出画像は無し" in failed["白紙.pdf"]["error"]   # 白紙に「抽出画像は書きました」と言わない
        assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 1
        res = {r["file"]: r for r in json.loads((out / "_fidelity.json").read_text(encoding="utf-8"))}
        assert res["0頁.pdf"]["status"] == "no_pages" and "coverage_pct" not in res["0頁.pdf"]
        assert res["0頁.pdf"]["stale_output_present"] is True
        assert res["壊れた.pdf"]["stale_output_present"] is True
        # 検証側のサイズ・ページ数上限（変換器と同じ値。ここでは一時的に小さくして確認）
        for attr, val in (("PDF_MAX_PAGES", 2), ("PDF_MAX_BYTES", 10)):
            orig = getattr(vf, attr); setattr(vf, attr, val)
            try:
                try:
                    vf._pdf_reader(SAMPLE / "loan-guide.pdf")
                    raise AssertionError(f"{attr} の上限超過が通った")
                except vf.PdfLimitError:
                    pass
            finally:
                setattr(vf, attr, orig)


def test_pdf_broken_existing_media_is_rewritten():
    from forge import pdf_md
    with tempfile.TemporaryDirectory() as d:
        media = Path(d) / "media" / "loan-guide.pdf"
        pdf_md.convert_with_stats(SAMPLE / "loan-guide.pdf", media)
        img = list(media.glob("*.png"))[0]
        good = img.read_bytes()
        img.write_bytes(b"broken")
        pdf_md.convert_with_stats(SAMPLE / "loan-guide.pdf", media)
        assert img.read_bytes() == good   # ハッシュ名で存在しても中身が違えば書き直す

# ---------------------------------------------------------------- B: 状態の印と埋め込み展開（2026-12-12）
def test_docx_hidden_white_field_nested_are_marked_and_verified():
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "numbering.docx") as z:
            xml = z.read("word/document.xml").decode()
        add = ('<w:p><w:r><w:t>通常文</w:t></w:r>'
               '<w:r><w:rPr><w:vanish/></w:rPr><w:t>旧案は廃止</w:t></w:r>'
               '<w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>白い注記</w:t></w:r></w:p>'
               '<w:p><w:r><w:t>図</w:t></w:r>'
               '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
               '<w:r><w:instrText xml:space="preserve"> SEQ 図 \\* ARABIC </w:instrText></w:r>'
               '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r>'
               '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
               '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>外側</w:t></w:r></w:p>'
               '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>内側甲</w:t></w:r></w:p></w:tc>'
               '<w:tc><w:p><w:r><w:t>内側乙</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
               '</w:tc></w:tr></w:tbl>')
        src = _rezip(SAMPLE / "numbering.docx", d / "s.docx",
                     replace={"word/document.xml": xml.replace("</w:body>", add + "</w:body>")})
        md, stats = docx_md.convert_with_stats(src)
        assert "隠し文字: 次の段落中の「旧案は廃止」" in md and "生きている要件として読まない" in md
        assert "白文字: 次の段落中の「白い注記」" in md
        assert "命令=「SEQ 図 \\* ARABIC」 結果=「7」" in md and "再計算・更新はしていない" in md
        assert "入れ子表:" in md and "行・列の対応はこのMDでは失われている" in md and "内側甲" in md
        assert (stats.hidden_runs, stats.white_runs, stats.nested_tables) == (1, 1, 1)
        from forge import loss
        rep = loss.report(src, stats)
        assert rep["nested_tables"]["count"] == 1 and rep["denominators"]["paragraphs"] > 0
        (d / "s.docx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "s.docx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["state_missing"] == 0, r
        stripped = "\n".join(l for l in md.split("\n") if "隠し文字:" not in l)
        (d / "s.docx.md").write_text(stripped, encoding="utf-8")
        assert vf.check_one(src, d / "s.docx.md")["state_missing"] > 0   # 無印化は検証で落ちる


def test_xlsx_font_colors_rich_white_and_formula_cache():
    import zipfile
    from openpyxl import Workbook
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Font
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook(); ws = wb.active
        ws["A1"], ws["B1"], ws["C1"] = "赤字は要確認", "白い値", "=1+2"
        ws["A1"].font = Font(color="FFFF0000")
        ws["B1"].font = Font(color="FFFFFFFF")
        ws["A2"] = CellRichText("前", TextBlock(InlineFont(color="FF0000FF"), "青い部分"), "後")
        wb.save(d / "x.xlsx")
        with zipfile.ZipFile(d / "x.xlsx") as z:
            name = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet")][0]
            xml = z.read(name).decode()
        xml = re.sub(r"(<f>1\+2</f>)", r"\1<v>3</v>", xml)
        src = _rezip(d / "x.xlsx", d / "y.xlsx", replace={name: xml})
        md = xlsx_md.convert(src)
        assert "文字色FF0000" in md and "文字色FFFFFF（白文字" in md
        assert "部分文字色 A2: 「青い部分」=文字色0000FF" in md
        assert "保存された計算結果のキャッシュ（再計算していない）" in md
        (d / "y.xlsx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "y.xlsx.md")
        assert r["missing"] == 0 and r["state_missing"] == 0, r
        (d / "y.xlsx.md").write_text(md.replace("文字色FF0000", "文字色"), encoding="utf-8")
        assert vf.check_one(src, d / "y.xlsx.md")["state_missing"] == 1


def _book_bytes(d, name, value, inner=None):
    from openpyxl import Workbook
    wb = Workbook(); wb.active["A1"] = value; wb.save(d / name)
    if inner is not None:
        return _rezip(d / name, d / ("n" + name),
                      {"xl/embeddings/inner.xlsx": inner}).read_bytes()
    return (d / name).read_bytes()


def test_embedded_xlsx_expanded_verified_and_limits():
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        book = _book_bytes(d, "b.xlsx", "閾値表の値")
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "e.pptx",
                     {"ppt/embeddings/Microsoft_Excel_Sheet1.xlsx": book,
                      "ppt/embeddings/oleObject1.bin": b"fake-cfb"})
        md = pptx_md.convert(src)
        assert "閾値表の値" in md and "<!-- embedded-xlsx " in md and "元資料の本文ではない" in md
        (d / "e.pptx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "e.pptx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["embedded_workbooks"] == 1, r
        (d / "e.pptx.md").write_text(md.replace("閾値表の値", "別の値"), encoding="utf-8")
        assert vf.check_one(src, d / "e.pptx.md")["missing"] > 0      # 内側も照合する
        # 深さ上限: 4段目のブックは展開せず理由を書く
        data = _book_bytes(d, "l4.xlsx", "四段目")
        for i in (3, 2, 1):
            data = _book_bytes(d, f"l{i}.xlsx", f"{i}段目", inner=data)
        src2 = _rezip(SAMPLE / "flow-deck.pptx", d / "deep.pptx", {"ppt/embeddings/a.xlsx": data})
        md2 = pptx_md.convert(src2)
        assert "3段目" in md2 and "四段目" not in md2 and "深さ上限 3 段" in md2
        (d / "deep.pptx.md").write_text(md2, encoding="utf-8")
        assert vf.check_one(src2, d / "deep.pptx.md")["missing"] == 0
        from forge import embedded
        assert (embedded.MAX_EMBED_DEPTH, embedded.MAX_EMBED_PART_BYTES,
                embedded.MAX_EMBED_UNCOMPRESSED, embedded.MAX_EMBED_ENTRIES) == \
               (vf.MAX_EMBED_DEPTH, vf.MAX_EMBED_PART_BYTES,
                vf.MAX_EMBED_UNCOMPRESSED, vf.MAX_EMBED_ENTRIES)


def test_pptx_master_text_comments_field_and_unlinked_images():
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            master = z.read("ppt/slideMasters/slideMaster1.xml").decode()
            slide = z.read("ppt/slides/slide1.xml").decode()
        sp = ('<p:sp><p:nvSpPr><p:cNvPr id="900" name="固定"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>社外秘の固定文言</a:t>'
              '</a:r></a:p></p:txBody></p:sp>')
        master = master.replace("</p:spTree>", sp + "</p:spTree>")
        slide = slide.replace("</a:p>", '<a:fld id="{x}" type="slidenum"><a:t>1</a:t></a:fld></a:p>', 1)
        cm = ('<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
              '<p:cm authorId="0" idx="1"/></p:cmLst>')
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "m.pptx", {"ppt/comments/comment1.xml": cm},
                     {"ppt/slideMasters/slideMaster1.xml": master, "ppt/slides/slide1.xml": slide})
        md, stats = pptx_md.convert_with_stats(src)
        assert "社外秘の固定文言" in md and "スライドマスタ・レイアウトの文字" in md
        assert "pptx コメント 1件" in md and "a:fld type=slidenum" in md
        from forge import loss
        rep = loss.report(src, stats)
        assert rep["comments"]["count"] == 1 and rep["master_layout_text_shapes"]["output"] >= 1
        (d / "m.pptx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "m.pptx.md")
        assert r["missing"] == 0 and r["state_missing"] == 0, r
        # 枚数不一致: 生成ファイルがあるのに「未生成」と書かない
        fake = [d / f"m-{i}.png" for i in range(1, 4)]
        for q in fake:
            q.write_bytes(b"png")
        (d / "m.pdf").write_bytes(b"pdf")
        orig = pptx_md.render_images
        pptx_md.render_images = lambda pptx, outdir: (fake, "")
        try:
            md2 = pptx_md.convert(src, d)
        finally:
            pptx_md.render_images = orig
        assert "対応付けていない" in md2 and "m-1.png" in md2 and "スライド画像: 未生成" not in md2


def test_front_matter_full_hash_rel_docprops_and_hash_check():
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        core = ('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
                ' xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>架空要件</dc:title>'
                '<cp:revision>9</cp:revision></cp:coreProperties>')
        src = _rezip(SAMPLE / "numbering.docx", d / "numbering.docx", {"docProps/core.xml": core})
        md = docx_md.convert(src, "業務/numbering.docx")
        assert "文書プロパティ（docProps" in md and "title=架空要件" in md and "revision=9" in md
        assert "source: 業務/numbering.docx" in md
        assert re.search(r"sha256: [0-9a-f]{64} -->", md)
        (d / "n.docx.md").write_text(md, encoding="utf-8")
        assert vf.check_one(src, d / "n.docx.md")["source_hash_ok"]
        (d / "n.docx.md").write_text(re.sub(r"sha256: [0-9a-f]{64}", "sha256: " + "0" * 64, md),
                                     encoding="utf-8")
        assert not vf.check_one(src, d / "n.docx.md")["source_hash_ok"]


def test_xlsx_long_red_cell_and_rich_color_state_verified():
    """2026-12-12 独立検証: 600字超の赤字セルが変換直後でも欠け、部分文字色の削除は通った。"""
    from openpyxl import Workbook
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Font
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook(); ws = wb.active
        ws["A1"] = "長" * 700; ws["A1"].font = Font(color="FFFF0000"); ws["B1"] = "隣のセル"
        ws["A2"] = CellRichText("前", TextBlock(InlineFont(color="FF0000FF"), "青部"), "後")
        ws["B3"].font = Font(color="FFFF0000")   # 値なしの色つきセル
        wb.save(d / "x.xlsx")
        md = xlsx_md.convert(d / "x.xlsx")
        (d / "x.xlsx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(d / "x.xlsx", d / "x.xlsx.md")
        assert r["missing"] == 0 and r["state_missing"] == 0 and r["state_checks"] == 2, r
        stripped = "\n".join(l for l in md.split("\n") if "部分文字色 A2" not in l)
        (d / "x.xlsx.md").write_text(stripped, encoding="utf-8")
        assert vf.check_one(d / "x.xlsx", d / "x.xlsx.md")["state_missing"] == 1
        from forge import loss
        fc = loss.xlsx(d / "x.xlsx")["font_colors"]
        assert fc["output"] == 1 and fc["empty_colored_cells"] == 1 and fc["rich_runs"] == 1


def test_docx_nested_tables_in_header_and_comment():
    """付随パーツ・コメントは段落だけ出すため、入れ子表が注記も計数も無く黙っていた。"""
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        def nested(outer, inner):
            return ('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>' + outer + '</w:t></w:r></w:p>'
                    '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>' + inner + '</w:t></w:r></w:p>'
                    '</w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl>')
        hdr = ('<?xml version="1.0"?><w:hdr '
               'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
               + nested("外側ヘッダ", "内側ヘッダ甲") + '</w:hdr>')
        with zipfile.ZipFile(SAMPLE / "numbering.docx") as z:
            cm = z.read("word/comments.xml").decode()
        cm = cm.replace("</w:comments>",
                        '<w:comment w:id="99" w:author="架空">' + nested("外側コメント", "内側コメント甲")
                        + '</w:comment></w:comments>')
        src = _rezip(SAMPLE / "numbering.docx", d / "h.docx", {"word/header9.xml": hdr},
                     {"word/comments.xml": cm})
        md, stats = docx_md.convert_with_stats(src)
        assert md.count("> 【変換器】入れ子表:") == 2 and stats.nested_tables == 2
        assert "内側ヘッダ甲" in md and "内側コメント甲" in md
        from forge import loss
        assert loss.report(src, stats)["nested_tables"]["count"] == 2
        (d / "h.docx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "h.docx.md")
        assert r["missing"] == 0 and r["state_missing"] == 0, r


def test_broken_embedded_book_note_required_and_loss_parts():
    """zip＋xl/workbook.xml はあるが変換できないブック: 欠落でなく未展開注記を要求し、
    喪失でも展開済みに数えない。孤児ブックもパーツ単位で現れる。"""
    import io
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "b.pptx",
                     {"ppt/embeddings/bad.xlsx": buf.getvalue(),
                      "ppt/embeddings/orphan.xlsx": _book_bytes(d, "o.xlsx", "孤児ブックの値")})
        md, stats = pptx_md.convert_with_stats(src)
        assert "未展開: ppt/embeddings/bad.xlsx" in md and "孤児ブックの値" in md
        (d / "b.pptx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "b.pptx.md")
        assert r["missing"] == 0 and r["embedded_workbooks"] == 1, r
        stripped = "\n".join(l for l in md.split("\n") if "未展開: ppt/embeddings/bad.xlsx" not in l)
        (d / "b.pptx.md").write_text(stripped, encoding="utf-8")
        assert vf.check_one(src, d / "b.pptx.md")["container_missing"] == 1   # 黙って落とすのは通さない（容器検査）
        from forge import loss
        parts = loss.report(src, stats)["embedded_workbook_parts"]
        assert (parts["count"], parts["output"], parts["total"]) == (1, 1, 2), parts


def test_ole_size_limit_checked_before_reading():
    """上限超過の OLE は目次で止める（ハッシュのために全体を読んでから判定しない）。"""
    from types import SimpleNamespace
    from forge import embedded

    class FakeZip:
        filename = "fake.pptx"
        def namelist(self):
            return ["ppt/embeddings/big.bin"]
        def getinfo(self, part):
            return SimpleNamespace(file_size=embedded.MAX_EMBED_PART_BYTES + 1)
        def read(self, part):
            raise AssertionError("上限超過パーツを読んだ")

    lines = embedded.ole_lines(FakeZip(), "Excel.Sheet", "ppt/embeddings/big.bin")
    assert any("読み込まず、sha256 未計算" in l for l in lines)
    assert any("未展開: ppt/embeddings/big.bin" in l for l in lines)


def test_pptx_master_table_connector_and_slide_connector_text():
    """マスタの表・コネクタ文字が黙って落ち、スライドのコネクタ上のラベルも落ちていた。"""
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        def cxn(sid, text):
            return ('<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="' + str(sid) + '" name="線"/>'
                    '<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
                    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="0"/></a:xfrm></p:spPr>'
                    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>' + text
                    + '</a:t></a:r></a:p></p:txBody></p:cxnSp>')
        gf = ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="901" name="表"/>'
              '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm/>'
              '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
              '<a:tbl><a:tr><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>'
              '<a:p><a:r><a:t>マスタ表の文言</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>'
              '</a:graphicData></a:graphic></p:graphicFrame>')
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            master = z.read("ppt/slideMasters/slideMaster1.xml").decode()
            slide = z.read("ppt/slides/slide1.xml").decode()
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "mt.pptx", replace={
            "ppt/slideMasters/slideMaster1.xml":
                master.replace("</p:spTree>", gf + cxn(902, "マスタ線の文言") + "</p:spTree>"),
            "ppt/slides/slide1.xml":
                slide.replace("</p:spTree>", cxn(903, "線上のラベル") + "</p:spTree>")})
        md, stats = pptx_md.convert_with_stats(src)
        assert "マスタ表の文言" in md and "マスタ線の文言" in md and "線上のラベル" in md
        (d / "mt.pptx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(src, d / "mt.pptx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0, r
        from forge import loss
        assert loss.report(src, stats)["master_layout_text_shapes"]["output"] == 2

# ---------------------------------------------------------------- 読みガイド実走テスト第1回の修正
def test_guide_template_image_mismatch_lists_existing_and_hidden():
    """枚数不一致を「未生成または枚数不一致」と潰さない（実在しても無いものとして書かれた）。"""
    import zipfile
    from forge import pptx_guide
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            slide6 = z.read("ppt/slides/slide6.xml").decode()
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "m.pptx",
                     replace={"ppt/slides/slide6.xml": slide6.replace("<p:sld ", '<p:sld show="0" ', 1)})
        img = d / "md" / "slide-images"
        img.mkdir(parents=True)
        for i in range(1, 6):
            (img / f"m-{i}.png").write_bytes(b"png")
        guide = pptx_guide.template(src, d / "md")
        assert "対応付け中止（画像5枚・スライド6枚で枚数または番号が合わない" in guide
        assert "非表示スライド=6" in guide and "変換器は自動対応付けしない" in guide
        assert all(f"`slide-images/m-{i}.png`" in guide for i in range(1, 6))
        assert "未生成" not in guide and guide.count("対応付け中止") == 6   # どのスライド欄からも見える
        (img / "m-7.png").write_bytes(b"png")          # 枚数は合うが番号が合わない
        assert "対応付け中止（画像6枚・スライド6枚" in pptx_guide.template(src, d / "md")
        (img / "m-7.png").rename(img / "m-6.png")      # 合えば従来どおり対応付ける
        matched = pptx_guide.template(src, d / "md")
        assert "対応付け中止" not in matched and "- スライド画像: `slide-images/m-3.png`" in matched
        bare = pptx_guide.template(src, d / "empty")   # 本当に無いときは現行CLIを案内する
        assert "./context-forge convert --src <資料フォルダ> --out <出力フォルダ>" in bare
        assert "forge_md.py" not in bare


def test_guide_verify_rejects_html_comments_and_wrong_slide():
    """留保のHTMLコメントと別スライドの引用を素通ししない。正しいガイドは壊さない。"""
    from forge import pptx_guide
    can = _pptx()
    sid2 = sorted(i for n, i in pptx_guide.canonical_ids(can) if n == 2)[0]
    sid3 = sorted(i for n, i in pptx_guide.canonical_ids(can) if n == 3)[0]

    def field(body, num=2):
        return f"<!-- forge:agent slide={num} -->\n{body}\n<!-- /forge:agent -->"

    assert pptx_guide.verify(field(pptx_guide.PLACEHOLDER), can)["slides_empty"] == [2]
    good = pptx_guide.verify(field(f"- 留保: 行き先は判断できない [スライド2 図形id={sid2}]"), can)
    assert good["html_comments"] == [] and good["wrong_slide_citations"] == [], good   # 部分ガイド（構造は別テスト）
    hidden = pptx_guide.verify(field(f"- 読み [スライド2 図形id={sid2}]\n"
                                     f"<!-- 留保: 実は判断できない [スライド2 図形id={sid2}] -->"), can)
    assert not hidden["ok"] and len(hidden["html_comments"]) == 1 and hidden["citations"] == 1, hidden
    for body in ("<!-- 案内\n複数行コメント -->", "<!-- 閉じ忘れの留保"):
        res = pptx_guide.verify(field(body), can)
        assert not res["ok"] and res["html_comments"], res
    wrong = pptx_guide.verify(field(f"- 別スライドの実在id [スライド3 図形id={sid3}]"), can)
    assert not wrong["ok"] and wrong["unknown_ids"] == [], wrong   # 実在しても欄の根拠にならない
    assert wrong["wrong_slide_citations"] == [f"スライド2欄: [スライド3 図形id={sid3}]"]
    with tempfile.TemporaryDirectory() as d:            # 雛形そのまま／正しく書いたガイドは合格のまま
        guide = pptx_guide.template(SAMPLE / "flow-deck.pptx", Path(d))
        assert pptx_guide.verify(guide, can)["ok"]
        written = guide.replace("<!-- forge:agent slide=2 -->",
                                f"<!-- forge:agent slide=2 -->\n- 読み [スライド2 図形id={sid2}]", 1)
        res = pptx_guide.verify(written, can)
        assert res["ok"] and res["slides_written"] == [2], res


def test_edge_text_arrowhead_named_by_shape():
    """headEnd のみで表示の → が反転しても、矢尻のある図形を名指しして誤読させない。"""
    a = _shape(2, box=(0, 0, 1, 1), text="甲")
    b = _shape(3, box=(2, 0, 1, 1), text="乙")
    byid = {2: a, 3: b}

    def cxn(**kw):
        c = _shape(9, "cxn", (1, 0, 1, 0.1), prst="line", begin_id=2, end_id=3)
        for k, v in kw.items():
            setattr(c, k, v)
        return pptx_md.edge_text(c, byid)

    assert cxn(tail_arrow=True) == "接続矢印 id=9: 「甲」(id=2) → 「乙」(id=3)（矢尻は 「乙」(id=3) 側のみ）"
    head = cxn(head_arrow=True)
    assert head.startswith("接続矢印 id=9: 「乙」(id=3) → 「甲」(id=2)（矢尻は 「甲」(id=2) 側のみ。"), head
    assert "XMLの接続順 stCxn→endCxn とは逆" in head and "始点側" not in head
    assert "⇔" in cxn(head_arrow=True, tail_arrow=True) and "矢尻は両端" in cxn(head_arrow=True, tail_arrow=True)
    assert "接続線(矢尻なし)" in cxn()
    loose = _shape(9, "cxn", (1, 0, 1, 0.1), prst="line", head_arrow=True)
    assert "矢尻はXMLの始点側のみ" in pptx_md.edge_text(loose, byid)
    half = _shape(9, "cxn", (1, 0, 1, 0.1), prst="line", begin_id=2, tail_arrow=True)
    assert "XMLの始点だけ 「甲」(id=2) に接続" in pptx_md.edge_text(half, byid)
    assert "矢尻はXMLの終点側のみ" in pptx_md.edge_text(half, byid)
    md = _pptx()                                        # サンプルの反転コネクタ（スライド3 id=15）
    line = [x for x in md.splitlines() if "接続矢印 id=15:" in x][0]
    assert "→ 「返却完了を記録」(id=12)（矢尻は 「返却完了を記録」(id=12) 側のみ" in line, line


def test_guide_template_lists_frames():
    """表・グラフ・SmartArt・OLE・特定できないフレームが機械的部分に id と種類で出る。"""
    import zipfile
    from forge import pptx_guide
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            slide = z.read("ppt/slides/slide1.xml").decode()
            rels = z.read("ppt/slides/_rels/slide1.xml.rels").decode()

        def frame(sid, uri, inner, hidden=""):
            return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="f{sid}"{hidden}/>'
                    '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    '<p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm>'
                    f'<a:graphic><a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic>'
                    '</p:graphicFrame>')

        frames = "".join([
            frame(900, "http://schemas.openxmlformats.org/drawingml/2006/chart",
                  '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId900"/>'),
            frame(901, "http://schemas.openxmlformats.org/drawingml/2006/diagram",
                  '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId901"/>'),
            frame(902, "http://schemas.openxmlformats.org/presentationml/2006/ole",
                  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                  '<mc:Choice Requires="v"><p:oleObj name="架空OLE" r:id="rId902" progId="Fake.App.1">'
                  '<p:embed/></p:oleObj></mc:Choice></mc:AlternateContent>', ' hidden="1"'),
            frame(903, "http://example.invalid/unknown", ""),
        ])
        rel = ('<Relationship Id="{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
               'relationships/{}" Target="{}"/>')
        rels = rels.replace("</Relationships>", "".join([
            rel.format("rId900", "chart", "../charts/chart1.xml"),
            rel.format("rId901", "diagramData", "../diagrams/data1.xml"),
            rel.format("rId902", "oleObject", "../embeddings/oleObject1.bin")]) + "</Relationships>")
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "f.pptx", replace={
            "ppt/slides/slide1.xml": slide.replace("</p:spTree>", frames + "</p:spTree>"),
            "ppt/slides/_rels/slide1.xml.rels": rels})
        guide = pptx_guide.template(src, d)
        s1 = guide[guide.index("forge:mechanical slide=1"):guide.index("forge:agent slide=1")]
        assert "フレーム4件" in s1, s1
        assert "id=900: グラフ（ppt/charts/chart1.xml）" in s1
        assert "id=901: SmartArt（ppt/diagrams/data1.xml）" in s1
        assert "id=902: OLE埋め込みオブジェクト（progId=Fake.App.1）。非表示(hidden)" in s1
        assert "id=903: 表以外のフレーム（グラフ/SmartArt 参照を特定できない）" in s1
        s4 = guide[guide.index("forge:mechanical slide=4"):guide.index("forge:agent slide=4")]
        assert "id=3: 表" in s4, s4


def test_rehearsal_display_progress_loss_duplicate_and_broken_reason():
    """実務リハーサル: 進捗・png未転記・レーン未検出・重複注意・壊れた理由の劣化防止。"""
    import context_forge, contextlib, io, json, shutil
    from forge import loss
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d) / "src", Path(d) / "out"
        (src / "旧版").mkdir(parents=True)
        shutil.copy(SAMPLE / "numbering.docx", src / "資料.docx")
        shutil.copy(SAMPLE / "numbering.docx", src / "旧版" / "資料.docx")
        shutil.copy(SAMPLE / "flow.png", src / "図.png")
        (src / "壊れた.xlsx").write_bytes(b"not a zip")
        so, se = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(so), contextlib.redirect_stderr(se):
            assert context_forge.main(["convert", "--src", str(src), "--out", str(out)]) == 1
        assert "[1/4] 変換中:" in se.getvalue() and "同一内容（sha256 一致）" in se.getvalue()
        assert "image_transcripts=1" in so.getvalue()
        losses = json.loads((out / "_loss.json").read_text(encoding="utf-8"))
        assert losses["図.png"]["image_transcripts"]["count"] == 1
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert any("同一内容" in w["warning"] for w in rep["warnings"])
        assert "Office ファイルとして開けません" in rep["failed"][0]["error"]
        assert "再保存" in rep["failed"][0]["error"] and "BadZipFile" in rep["failed"][0]["error"]
        so, se = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(so), contextlib.redirect_stderr(se):
            assert context_forge.main(["verify", "--src", str(src), "--md", str(out)]) == 1
        assert "[1/3] 検証中:" in se.getvalue()
        res = {r["file"]: r for r in json.loads((out / "_fidelity.json").read_text(encoding="utf-8"))}
        assert "変換時の理由: Office ファイルとして開けません" in res["壊れた.xlsx"]["error"]
        assert " | " in so.getvalue() and "None" not in so.getvalue()
    line = loss.summary_line("x.pptx", {"slides_without_detected_lanes": {"count": 17},
                                        "connectors_connected": {"count": 3}})
    assert "slides_without_detected_lanes=17" in line and "connectors_connected" not in line


def test_rehearsal_verify_table_no_concatenation_and_pdf_noise_opt_in():
    import contextlib, io
    r = {"pdf": {"status": "ok", "numbering": {"checked": 0, "mismatch_examples": []},
                 "pdf_only": {"lines_not_in_md": 2269, "pdf_lines": 2584,
                              "chars_not_in_md": 31415, "examples": ["ノイズ例"]}}}
    so = io.StringIO()
    with contextlib.redirect_stdout(so):
        vf._print_pdf(r)
    assert "2269/2584" in so.getvalue() and "ノイズ例" not in so.getvalue()
    so = io.StringIO()
    with contextlib.redirect_stdout(so):
        vf._print_pdf(r, examples=True)
    assert "ノイズ例" in so.getvalue()
    # 表の書式そのもの: 6桁同士でも空白区切り、None は出さない（main の書式と同形を実走は上のテスト）
    src = (ROOT / "tools" / "verify_fidelity.py").read_text(encoding="utf-8")
    assert 'f"{r[\'file\']} | {r[\'fragments\']} |' in src and '"対象外" if r["order_reversals"] is None' in src


# ---------------------------------------------------------------- 読みガイドの根拠つき候補
def test_guide_candidates_branch_label_lines_and_distance():
    """分岐ラベルらしい図形へ近い線を距離つきで添える。区切り線は候補にせず断定もしない。"""
    from forge import pptx_candidates as pc
    near = _cxn(1, begin=(1, 1), end=(4, 1), begin_id=20, end_id=21)
    rival = _cxn(2, begin=(1, 1.4), end=(4, 1.4), begin_id=20, end_id=22)
    sep = _cxn(3, begin=(0, 1.02), end=(13, 1.02)); sep.tail_arrow = False   # 区切り線
    label = _shape(10, box=(2, 1.05, 0.5, 0.2), text="はい")
    tall = _shape(11, box=(2, 2, 0.5, 0.8), text="背の高い短文")
    end = _shape(12, box=(2, 1.05, 0.5, 0.2), text="End", prst="ellipse")
    arrow = _shape(4, box=(5, 0.9, 1, 0.2), prst="rightArrow")
    lab2 = _shape(13, box=(5.2, 1.2, 0.5, 0.2), text="不要")
    sl = _slide([near, rival, sep, arrow, label, tall, end, lab2,
                 _shape(20, box=(0, 0.8, 1, 0.5), text="判定", prst="diamond"),
                 _shape(21, box=(4, 0.8, 1, 0.5), text="処理A"),
                 _shape(22, box=(4, 1.2, 1, 0.5), text="処理B")])
    out = "\n".join(pc.candidate_lines(sl))
    line = [x for x in out.splitlines() if "ラベル候補 「はい」" in x][0]
    assert "コネクタid=1" in line and "stCxn=20、endCxn=21、距離 0.05 インチ" in line, line
    assert "コネクタid=2" in line and "距離 0.15 インチ" in line   # 拮抗する相手も並べる
    assert "コネクタid=3" not in out and "背の高い短文" not in out.split("箱の帯")[0]
    assert "ラベル候補 「End」" not in out
    assert "矢印図形id=4(rightArrow、接続情報なし" in out
    assert "機械生成" in out and "どの線に付くかの断定ではない" in out
    assert "に付く。" not in out and "[スライド" not in out       # 断定も引用の形も使わない
    # 距離の定義: 交差・内包は0、外は外接矩形から線分までの最短
    from forge.pptx_model import EMU_IN as E
    box = (0, 0, int(E), int(E))
    assert pc.rect_segment_distance(box, (-E, E / 2), (2 * E, E / 2)) == 0
    assert abs(pc.rect_segment_distance(box, (0, 1.3 * E), (E, 1.3 * E)) / E - 0.3) < 1e-9


def test_guide_candidates_regions_inner_heading_panel_and_spanning():
    """具体レーン（内側）と大枠・パネル・列見出しを重なりの根拠つきで出す。跨ぐ箱も落とさない。"""
    from forge import pptx_candidates as pc
    shapes = [
        _shape(5, box=(2.8, 0.9, 1.6, 1.0)),                                   # 背面パネル
        _shape(10, box=(0.2, 1, 0.4, 2.0), text="大枠"),
        _shape(11, box=(0.7, 1, 0.4, 0.8), text="担当A"),
        _shape(12, box=(0.7, 1.9, 0.4, 0.8), text="担当B"),
        _shape(13, box=(3, 0.2, 1.2, 0.4), text="列見出し"),
        _shape(20, box=(3, 1.1, 1, 0.5), text="処理"),
        _shape(21, box=(5, 1.4, 1, 1.0), text="跨ぐ箱"),
        _cxn(30, begin=(4, 1.35), end=(5, 1.9), begin_id=20, end_id=21),
    ]
    out = "\n".join(pc.candidate_lines(_slide(shapes)))
    line = [x for x in out.splitlines() if "「処理」(id=20):" in x][0]
    assert "包含候補 文字なし図形(id=5" in line and "中心点が内側" in line, line
    assert line.index("担当A") < line.index("大枠")              # 具体（短い区間）を先に
    assert "行見出し候補 「担当A」(id=11)（縦の重なりは箱の高さの約100%、中心点は区間内）" in line
    assert "列見出し候補 「列見出し」(id=13)" in line
    span = [x for x in out.splitlines() if "「跨ぐ箱」(id=21):" in x][0]
    assert "担当A" in span and "担当B" in span and "中心点は区間外" in span, span
    assert "所属の断定ではない" in out and "候補なし" in out     # 省略した対象の件数も分かる
    # コネクタ/矢印の無いスライドでは箱候補を量産しない
    assert "箱の帯" not in "\n".join(pc.candidate_lines(_slide(shapes[:-1])))


def test_guide_candidates_textless_flow_and_connection_mismatch():
    """合流点らしい文字なし図形と、接続先から端点が離れた線を、断定せずに名指しする。"""
    from forge import pptx_candidates as pc
    shapes = [
        _shape(20, box=(1, 1, 1, 0.5), text="出発"),
        _shape(21, box=(5, 1, 1, 0.5), text="到着"),
        _shape(40, box=(3, 1.3, 0.16, 0.16), prst="ellipse"),                  # 線の近くの小図形
        _shape(41, box=(7, 3, 1.2, 0.8)),                                       # 参照される文字なし
        _shape(42, box=(14, 1, 0.16, 0.16), prst="ellipse"),                   # 画面外
        _cxn(30, begin=(2, 1.25), end=(5, 1.25), begin_id=20, end_id=21),
        _cxn(31, begin=(6, 1.25), end=(7, 3.4), begin_id=21, end_id=41),
        _cxn(32, begin=(9, 1.25), end=(10, 1.25), begin_id=20, end_id=999),    # 遠い始点＋無い接続先
    ]
    out = "\n".join(pc.candidate_lines(_slide(shapes)))
    assert "文字なし図形(id=40, ellipse): 接続参照なし。近い線候補 コネクタid=30" in out, out
    assert "文字なし図形(id=41, rect): 接続参照=コネクタid=31" in out
    assert "id=42" not in out and "合流点・分岐点とは断定しない" in out
    assert "コネクタid=32 始点: 接続先 「出発」(id=20) の外接矩形まで 7.00 インチ" in out, out
    assert "コネクタid=32 終点: 接続先id=999 がスライド上に無い" in out
    assert "コネクタid=30 始点:" not in out                       # 通常の接続は食い違いにしない
    assert "どちらが正しいかは判定しない" in out


def test_guide_candidates_caps_and_verify_integration():
    """上限で省略した件数を明記し、機械的部分の候補行で guide verify が誤発火・素通ししない。"""
    from forge import pptx_candidates as pc, pptx_guide
    labels = [_shape(100 + i, box=(2, 0.2 + i * 0.12, 0.5, 0.2), text=f"L{i}") for i in range(45)]
    out = pc.candidate_lines(_slide([_cxn(1, begin=(1, 1), end=(4, 1), begin_id=20)] + labels
                                    + [_shape(20, box=(0, 0.8, 1, 0.5), text="判定")]))
    assert sum(x.startswith("  - ラベル候補") for x in out) == 40
    assert any("上限40行のため残り5行を省略" in x for x in out), out
    # 図形の文字が欄の区切りでも、候補行は境界を壊さない
    evil = _slide([_shape(10, box=(0.2, 1, 0.4, 1.0), text="担当"),
                   _shape(20, box=(3, 1.1, 1.5, 0.5), text="<!-- forge:agent slide=1 -->"),
                   _cxn(30, begin=(4.5, 1.35), end=(6, 1.35), begin_id=20)])
    assert "<!--" not in "\n".join(pc.candidate_lines(evil))
    with tempfile.TemporaryDirectory() as d:
        guide = pptx_guide.template(SAMPLE / "flow-deck.pptx", Path(d))
        can = _pptx()
        s2 = guide[guide.index("forge:mechanical slide=2"):guide.index("forge:agent slide=2")]
        assert "ラベル候補 「はい」" in s2 and "検出レーン" in s2 and "断定ではない" in s2, s2
        res = pptx_guide.verify(guide, can)                      # 候補行は引用にも未記入にも数えない
        assert res["ok"] and res["citations"] == 0 and res["slides_written"] == [], res
        sid = sorted(i for n, i in pptx_guide.canonical_ids(can) if n == 2)[0]
        written = guide.replace("<!-- forge:agent slide=2 -->",
                                f"<!-- forge:agent slide=2 -->\n- 読み [スライド2 図形id={sid}]", 1)
        assert pptx_guide.verify(written, can)["ok"]
        bad = written.replace(f"図形id={sid}]", "図形id=99999]")   # 候補があっても素通ししない
        assert not pptx_guide.verify(bad, can)["ok"]





# ---------------------------------------------------------------- 画像の段（合成XML）
_IMG_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
    'xmlns:v="urn:schemas-microsoft-com:vml" '
    'xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
    'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"')


def _png_bytes(w=80, h=50, kind="plain", seed=0):
    import io
    from PIL import Image, ImageDraw
    if kind == "photo":
        im = Image.new("RGB", (w, h))
        px = im.load()
        for y in range(h):
            for x in range(w):
                px[x, y] = ((x * 37 + y * 17 + seed) % 256,
                            (x * 13 + y * 41) % 256, (x * 71 + y * 7) % 256)
    else:
        im = Image.new("RGB", (w, h), "white" if kind != "solid" else (30, 90, 160))
        d = ImageDraw.Draw(im)
        if kind == "screen":       # 文字行らしい細い黒棒と枠（OCR ではなく分布の材料）
            d.rectangle((5, 5, w - 6, h - 6), outline="black", width=2)
            for y in range(25, h - 15, 18):
                for x in range(20, w - 45, 55):
                    d.rectangle((x, y, x + 38, y + 5), fill="black")
        elif kind == "plain":
            d.rectangle((4 + seed % 7, 4, w - 5, h - 5), fill=(40 + seed % 100, 100, 170))
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()


def _rels_xml(*rows):
    body = ""
    for row in rows:
        rid, typ, target = row[:3]
        mode = ' TargetMode="External"' if len(row) > 3 and row[3] else ""
        body += (f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/'
                 f'officeDocument/2006/relationships/{typ}" Target="{target}"{mode}/>')
    return ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
            f'relationships">{body}</Relationships>')


def _pic_el(rid="rPic", sid=1, alt="", title="", size=(2, 1), extra="", crop="",
            hidden=False, link=None, prefix="pic"):
    attrs = (f' r:embed="{rid}"' if rid else "") + (f' r:link="{link}"' if link else "")
    cnv = (f'id="{sid}" name="架空画像{sid}"'
           + (f' descr="{alt}"' if alt else "") + (f' title="{title}"' if title else "")
           + (' hidden="1"' if hidden else ""))
    xfrm = (f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{int(size[0] * 914400)}" '
            f'cy="{int(size[1] * 914400)}"/></a:xfrm>' if size else "")
    return (f'<{prefix}:pic><{prefix}:nvPicPr><{prefix}:cNvPr {cnv}/>'
            f'<{prefix}:cNvPicPr/></{prefix}:nvPicPr>'
            f'<{prefix}:blipFill><a:blip{attrs}>{extra}</a:blip>{crop}</{prefix}:blipFill>'
            f'<{prefix}:spPr>{xfrm}</{prefix}:spPr></{prefix}:pic>')


def _docx_drawing(inner, docpr=""):
    return (f'<w:drawing><wp:inline>{docpr}<a:graphic><a:graphicData>{inner}'
            '</a:graphicData></a:graphic></wp:inline></w:drawing>')


def _para(body, text=""):
    return f'<w:p>{f"<w:r><w:t>{text}</w:t></w:r>" if text else ""}<w:r>{body}</w:r></w:p>'


def _synthetic_image_docx(path):
    svg = (b'<svg xmlns="http://www.w3.org/2000/svg"><text>hidden-word</text>'
           b'<text> </text></svg>')
    extra_svg = ('<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
                 '<asvg:svgBlip r:embed="rSvg"/></a:ext>'
                 '<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}">'
                 '<a14:imgProps><a14:imgLayer r:embed="rLayer"/></a14:imgProps>'
                 '</a:ext></a:extLst>')
    shape = ('<wps:wsp><wps:cNvSpPr/><wps:spPr>'
             '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="914400"/></a:xfrm>'
             '<a:blipFill><a:blip r:embed="rFill"/></a:blipFill>'
             '<a:ln><a:blipFill><a:blip r:embed="rLine"/></a:blipFill></a:ln>'
             '</wps:spPr></wps:wsp>')
    group = ('<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>'
             '<a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/>'
             '<a:chOff x="0" y="0"/><a:chExt cx="3657600" cy="1828800"/></a:xfrm>'
             '</wpg:grpSpPr>' + _pic_el("rGroup", 8, size=(4, 2)) + '</wpg:wgp>')
    textbox = ('<wps:wsp><wps:txbx><w:txbxContent>'
               + _para(_docx_drawing(_pic_el("rBox", 9)), "架空テキストボックス")
               + '</w:txbxContent></wps:txbx></wps:wsp>')
    fallback = ('<mc:AlternateContent><mc:Choice Requires="wps">'
                + _docx_drawing(_pic_el("rChoice", 10))
                + '</mc:Choice><mc:Fallback><w:pict><v:shape id="fb1">'
                  '<v:imagedata r:id="rFallback"/></v:shape></w:pict>'
                  '</mc:Fallback></mc:AlternateContent>')
    ole = ('<w:object><v:shape id="_x0000_i1025" style="width:72pt;height:36pt">'
           '<v:imagedata r:id="rOlePreview"/></v:shape>'
           '<o:OLEObject Type="Embed" ProgID="Fictional.Object" r:id="rOle"/></w:object>')
    body = "".join([
        _para(_docx_drawing(_pic_el(
            "rScreen", 1, alt="申請画面の代替", title="架空画面", size=(6, 4),
            crop='<a:srcRect l="10000" t="5000"/>')), "架空の本文"),
        _para(_docx_drawing(_pic_el("rScreenCopy", 2, size=(1, 1)))),
        '<w:tbl><w:tr><w:tc>'
        + _para(_docx_drawing(_pic_el("rTable", 3)), "架空セル")
        + '</w:tc></w:tr></w:tbl>',
        _para(_docx_drawing(textbox)),
        _para(_docx_drawing(shape)),
        _para(_docx_drawing(group)),
        _para(_docx_drawing(_pic_el("rRaster", 11, size=(3, 2), extra=extra_svg))),
        _para(_docx_drawing(_pic_el("rBroken", 12, size=(5, 3)))),
        _para(_docx_drawing(_pic_el("rHidden", 13, hidden=True))),
        _para(_docx_drawing(_pic_el(None, 14, link="rExternal"))),
        _para(_docx_drawing(_pic_el("rMissing", 15))),
        _para(_docx_drawing(_pic_el("rNoRel", 16))),
        _para(_docx_drawing(_pic_el(None, 17))),
        _para('<w:pict><v:shape id="vml1" alt="VML代替" style="width:2in;height:1in">'
              '<v:imagedata r:id="rVml"/></v:shape></w:pict>'),
        _para('<w:pict><v:rect id="vml2" style="width:1in;height:1in">'
              '<v:fill r:id="rVmlFill"/></v:rect></w:pict>'),
        _para(fallback), _para(ole),
        '<w:p><w:r><w:t>コメント参照</w:t></w:r>'
        '<w:r><w:commentReference w:id="7"/></w:r></w:p>',
        '<w:sectPr><w:pgSz w="12240" h="15840"/></w:sectPr>'])
    document = (f'<w:document {_IMG_NS}><w:background><v:background>'
                '<v:fill r:id="rBackground"/></v:background></w:background>'
                f'<w:body>{body}</w:body></w:document>')
    rels = _rels_xml(
        ("rBackground", "image", "media/background.png"),
        ("rScreen", "image", "media/screen.png"),
        ("rScreenCopy", "image", "media/screen-copy.png"),
        ("rTable", "image", "media/table.png"), ("rBox", "image", "media/box.png"),
        ("rFill", "image", "media/fill.png"), ("rLine", "image", "media/line.png"),
        ("rGroup", "image", "media/group.png"),
        ("rRaster", "image", "media/raster.png"), ("rSvg", "image", "media/diagram.svg"),
        ("rLayer", "image", "media/layer.wdp"),
        ("rBroken", "image", "media/broken.emf"),
        ("rHidden", "image", "media/hidden.png"),
        ("rExternal", "image", "https://example.invalid/logo.png", True),
        ("rMissing", "image", "media/missing.png"),
        ("rVml", "image", "media/vml.png"), ("rVmlFill", "image", "media/vml-fill.png"),
        ("rChoice", "image", "media/choice.png"),
        ("rFallback", "image", "media/fallback.png"),
        ("rOlePreview", "image", "media/ole-preview.png"),
        ("rOle", "oleObject", "embeddings/oleObject1.bin"))
    screen = _png_bytes(800, 500, "screen")
    media = {f"word/media/{name}.png": _png_bytes(70 + i, 45 + i, seed=i * 9)
             for i, name in enumerate(("background", "table", "box", "fill", "line",
                                       "group", "raster", "hidden", "vml", "vml-fill",
                                       "choice", "fallback", "ole-preview", "header",
                                       "footer", "footnote", "comment", "chart",
                                       "theme", "glossary"), 1)}
    media.update({"word/media/screen.png": screen, "word/media/screen-copy.png": screen,
                  "word/media/diagram.svg": svg, "word/media/layer.wdp": b"fictional-layer",
                  "word/media/broken.emf": b"fictional-broken-emf"})
    def story(root, inner):
        return f'<{root} {_IMG_NS}>{inner}</{root}>'
    chart = _CHART.replace(
        "</c:chartSpace>",
        '<c:spPr><a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships" r:embed="rChart"/></a:blipFill></c:spPr>'
        "</c:chartSpace>")
    extra = {
        "word/_rels/document.xml.rels": rels, **media,
        "word/embeddings/oleObject1.bin": b"fictional-cfb",
        "word/header1.xml": story("w:hdr", _para(_docx_drawing(
            _pic_el("rHeader", 20, size=(1, .4))), "架空ヘッダー")),
        "word/_rels/header1.xml.rels": _rels_xml(("rHeader", "image", "media/header.png")),
        "word/footer1.xml": story("w:ftr", _para(
            '<w:pict><v:shape id="foot1" style="width:72pt;height:18pt">'
            '<v:imagedata r:id="rFooter"/></v:shape></w:pict>', "架空フッター")),
        "word/_rels/footer1.xml.rels": _rels_xml(("rFooter", "image", "media/footer.png")),
        "word/footnotes.xml": story("w:footnotes",
            '<w:footnote w:id="1">' + _para(_docx_drawing(_pic_el("rFoot", 21)),
                                             "架空脚注") + '</w:footnote>'),
        "word/_rels/footnotes.xml.rels": _rels_xml(
            ("rFoot", "image", "media/footnote.png")),
        "word/comments.xml": story("w:comments",
            '<w:comment w:id="7" w:author="架空担当" w:date="2026-12-12T00:00:00Z">'
            + _para(_docx_drawing(_pic_el("rComment", 22)), "架空コメント")
            + '</w:comment>'),
        "word/_rels/comments.xml.rels": _rels_xml(
            ("rComment", "image", "media/comment.png")),
        "word/charts/chart1.xml": chart,
        "word/charts/_rels/chart1.xml.rels": _rels_xml(
            ("rChart", "image", "../media/chart.png")),
        "word/theme/theme1.xml": f'<a:theme {_IMG_NS}><a:blip r:embed="rTheme"/></a:theme>',
        "word/theme/_rels/theme1.xml.rels": _rels_xml(
            ("rTheme", "image", "../media/theme.png")),
        "word/glossary/document.xml": story(
            "w:document", "<w:body>" + _para(_docx_drawing(_pic_el("rGlossary", 23)))
            + "</w:body>"),
        "word/glossary/_rels/document.xml.rels": _rels_xml(
            ("rGlossary", "image", "../media/glossary.png")),
    }
    _make_docx(path, document, extra)
    return path


def test_docx_images_all_scopes_extraction_loss_and_verify():
    from forge import loss
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src = _synthetic_image_docx(d / "images.docx")
        out = d / "out"; media = out / "media" / src.name
        md, stats = docx_md.convert_with_stats(src, media_dir=media)
        for text in ("文書背景（w:background）", "代替テキスト=申請画面の代替",
                     "題名=架空画面", "切り抜きあり", "表1", "内のテキストボックス",
                     "図形塗りの画像", "線の塗りの画像", "配置サイズ=2.00x1.00インチ",
                     "SVG内<text>要素=2（うち空でない1", "a14:imgLayer",
                     "画像として判定できない", "非表示図形", "外部リンク画像=",
                     "メディアが見つからない", "参照先が解決できない",
                     "表示用メディア参照が無い", "VML画像", "VML図形塗りの画像",
                     "OLE代替表示プレビュー", "word/header1.xml", "word/footer1.xml",
                     "word/footnotes.xml", "コメントid=7 内", "word/charts/chart1.xml 内",
                     "mc:Fallback 内の互換用コピー・プレビュー",
                     "word/theme/theme1.xml 1件", "word/glossary/document.xml 1件"):
            assert text in md, text
        assert "hidden-word" not in md
        screen = [e for e in stats.registry.entries if "word/media/screen.png" in e.parts][0]
        assert screen.parts == ["word/media/screen.png", "word/media/screen-copy.png"]
        assert len(screen.refs) == 2 and (media / f"{screen.sha16}.png").is_file()
        assert not list(media.glob("*.wdp"))
        rep = loss.report(src, stats)
        assert rep["images"]["count"] == 24, rep["images"]
        assert rep["image_references_unresolved"]["count"] == 3
        assert rep["image_references_unresolved"]["external_links"] == 1
        assert rep["images_not_decodable"]["count"] == 1
        assert rep["ole_preview_images"]["count"] == 1
        assert rep["image_references_out_of_scope"]["count"] == 2
        assert rep["svg_text_elements"]["count"] == 1
        out.mkdir(exist_ok=True); mdp = out / "images.docx.md"
        mdp.write_text(md, encoding="utf-8")
        r = vf.check_one(src, mdp)
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["image_missing"] == 0, r
        # 空の転記は済みにせず、本文を書いたら再変換で申告だけが変わる（正本へ取り込まない）
        tr = media / f"{screen.sha16}.transcript.md"; tr.write_text("", encoding="utf-8")
        assert "転記なし" in docx_md.convert(src, media_dir=media)
        tr.write_text("架空の視覚転記だけの文\n", encoding="utf-8")
        md2 = docx_md.convert(src, media_dir=media)
        assert "転記あり=" in md2 and "架空の視覚転記だけの文" not in md2
        mdp.write_text(md, encoding="utf-8")
        assert vf.check_one(src, mdp)["image_missing"] > 0   # 古い申告を独立検査が捕らえる


_XDR_NS = (
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def _synthetic_image_xlsx(path):
    import zipfile
    from openpyxl import Workbook
    base = path.with_name("base-" + path.name)
    wb = Workbook(); ws = wb.active; ws.title = "架空台帳"; ws["A1"] = "架空値"
    wb.save(base)
    with zipfile.ZipFile(base) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        theme = z.read("xl/theme/theme1.xml").decode()
    sheet = sheet.replace(
        "<worksheet ", '<worksheet xmlns:r="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships" ', 1).replace(
        "</worksheet>",
        '<picture r:id="rBackground"/><drawing r:id="rDrawing"/>'
        '<legacyDrawingHF r:id="rVmlHf"/><legacyDrawing r:id="rVml"/>'
        '<oleObjects><oleObject progId="Fictional.Object" shapeId="1025" '
        'r:id="rOle"/></oleObjects></worksheet>')
    def marker(tag, col, row):
        return (f"<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
                f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>")
    shape = ('<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="架空図形"/></xdr:nvSpPr>'
             '<xdr:spPr><a:xfrm><a:off x="0" y="0"/>'
             '<a:ext cx="2743200" cy="914400"/></a:xfrm>'
             '<a:blipFill><a:blip r:embed="rFill"/></a:blipFill>'
             '<a:ln><a:blipFill><a:blip r:embed="rLine"/></a:blipFill></a:ln>'
             '</xdr:spPr></xdr:sp>')
    drawing = (f"<xdr:wsDr {_XDR_NS}>"
               f"<xdr:oneCellAnchor>{marker('from', 1, 1)}"
               '<xdr:ext cx="5486400" cy="3657600"/>'
               + _pic_el("rScreen", 2, alt="台帳画面の代替", size=None, prefix="xdr")
               + "</xdr:oneCellAnchor>"
               f"<xdr:twoCellAnchor>{marker('from', 3, 3)}{marker('to', 7, 11)}"
               + _pic_el("rScreenCopy", 3, size=None, prefix="xdr")
               + "</xdr:twoCellAnchor>"
               f"<xdr:oneCellAnchor>{marker('from', 0, 14)}"
               '<xdr:ext cx="2743200" cy="914400"/>' + shape + "</xdr:oneCellAnchor>"
               "</xdr:wsDr>")
    orphan = (f"<xdr:wsDr {_XDR_NS}><xdr:oneCellAnchor>{marker('from', 0, 0)}"
              '<xdr:ext cx="914400" cy="914400"/>'
              + _pic_el("rOrphan", 5, size=(1, 1), prefix="xdr")
              + "</xdr:oneCellAnchor></xdr:wsDr>")
    vml_ns = ('xmlns:v="urn:schemas-microsoft-com:vml" '
              'xmlns:o="urn:schemas-microsoft-com:office:office" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
              'xmlns:x="urn:schemas-microsoft-com:office:excel"')
    vml_hf = (f"<xml {vml_ns}><v:shape id=\"_x0000_s2049\" "
              'style="width:72pt;height:18pt"><v:imagedata r:id="rHeader"/>'
              "</v:shape></xml>")
    vml = (f"<xml {vml_ns}>"
           '<v:shape id="_x0000_s1026" alt="コメント代替" style="width:1in;height:1in">'
           '<v:imagedata r:id="rComment"/><x:ClientData>'
           '<x:Anchor>1,0,1,0,2,0,3,0</x:Anchor></x:ClientData></v:shape>'
           '<v:shape id="_x0000_s1025" style="width:2in;height:1in">'
           '<v:imagedata r:id="rOlePreview"/><x:ClientData>'
           '<x:Anchor>4,0,4,0,6,0,7,0</x:Anchor></x:ClientData></v:shape></xml>')
    rich = ('<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/'
            '2022/richvaluerel" xmlns:r="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships"><rel r:id="rCell"/></richValueRels>')
    chart = _CHART.replace(
        "</c:chartSpace>",
        '<c:spPr><a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships" r:embed="rChart"/></a:blipFill></c:spPr>'
        "</c:chartSpace>")
    theme = theme.replace(
        "</a:theme>",
        '<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships" r:embed="rTheme"/></a:theme>')
    screen = _png_bytes(800, 500, "screen")
    media = {f"xl/media/{name}.png": _png_bytes(60 + i, 40 + i, seed=i * 11)
             for i, name in enumerate(("background", "fill", "line", "header",
                                       "comment", "ole-preview", "cell", "orphan",
                                       "chart", "theme"), 1)}
    media.update({"xl/media/screen.png": screen, "xl/media/screen-copy.png": screen})
    extra = {
        **media, "xl/embeddings/oleObject1.bin": b"fictional-cfb",
        "xl/worksheets/_rels/sheet1.xml.rels": _rels_xml(
            ("rBackground", "image", "../media/background.png"),
            ("rDrawing", "drawing", "../drawings/drawing1.xml"),
            ("rVmlHf", "vmlDrawing", "../drawings/vmlDrawingHF1.vml"),
            ("rVml", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
            ("rOle", "oleObject", "../embeddings/oleObject1.bin")),
        "xl/drawings/drawing1.xml": drawing,
        "xl/drawings/_rels/drawing1.xml.rels": _rels_xml(
            ("rScreen", "image", "../media/screen.png"),
            ("rScreenCopy", "image", "../media/screen-copy.png"),
            ("rFill", "image", "../media/fill.png"),
            ("rLine", "image", "../media/line.png")),
        "xl/drawings/drawing2.xml": orphan,
        "xl/drawings/_rels/drawing2.xml.rels": _rels_xml(
            ("rOrphan", "image", "../media/orphan.png")),
        "xl/drawings/vmlDrawingHF1.vml": vml_hf,
        "xl/drawings/_rels/vmlDrawingHF1.vml.rels": _rels_xml(
            ("rHeader", "image", "../media/header.png")),
        "xl/drawings/vmlDrawing1.vml": vml,
        "xl/drawings/_rels/vmlDrawing1.vml.rels": _rels_xml(
            ("rComment", "image", "../media/comment.png"),
            ("rOlePreview", "image", "../media/ole-preview.png")),
        "xl/richData/richValueRel.xml": rich,
        "xl/richData/_rels/richValueRel.xml.rels": _rels_xml(
            ("rCell", "image", "../media/cell.png")),
        "xl/charts/chart1.xml": chart,
        "xl/charts/_rels/chart1.xml.rels": _rels_xml(
            ("rChart", "image", "../media/chart.png")),
        "xl/theme/_rels/theme1.xml.rels": _rels_xml(
            ("rTheme", "image", "../media/theme.png")),
    }
    return _rezip(base, path, extra,
                  {"xl/worksheets/sheet1.xml": sheet, "xl/theme/theme1.xml": theme})


def test_xlsx_images_all_scopes_extraction_loss_and_verify():
    from forge import loss
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src = _synthetic_image_xlsx(d / "images.xlsx")
        out = d / "out"; media = out / "media" / src.name
        md, stats = xlsx_md.convert_with_stats(src, media_dir=media)
        for text in ("シート「架空台帳」の背景", "アンカー=B2", "代替テキスト=台帳画面の代替",
                     "配置サイズ=6.00x4.00インチ", "アンカー=D4:H12",
                     "twoCellAnchor で図形の ext が無い", "図形塗りの画像",
                     "線の塗りの画像", "ヘッダー/フッター", "コメント代替",
                     "OLE代替表示プレビュー", "アンカー=E5:G8",
                     "セル内画像（richData。どのセルかは未解析）",
                     "xl/drawings/drawing2.xml 内", "xl/charts/chart1.xml 内",
                     "xl/theme/theme1.xml 1件"):
            assert text in md, text
        screen = [e for e in stats.registry.entries if "xl/media/screen.png" in e.parts][0]
        assert len(screen.refs) == 2 and (media / f"{screen.sha16}.png").is_file()
        rep = loss.report(src, stats)
        assert rep["images"]["count"] == 11, rep["images"]
        assert rep["ole_preview_images"]["count"] == 1
        assert rep["image_references_out_of_scope"]["count"] == 1
        assert rep["image_transcripts"]["placements_by_kind"]["cell_image"] == 1
        out.mkdir(exist_ok=True); mdp = out / "images.xlsx.md"
        mdp.write_text(md, encoding="utf-8")
        r = vf.check_one(src, mdp)
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["image_missing"] == 0, r


def test_embedded_book_images_extracted_priority_loss_and_tamper():
    import hashlib
    from forge import image_priority, loss
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); book = _synthetic_image_xlsx(d / "book.xlsx").read_bytes()
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "host.pptx",
                     {"ppt/embeddings/book.xlsx": book,
                      "ppt/embeddings/copy.xlsx": book})
        out = d / "out"; media = out / "media" / src.name
        md, stats = pptx_md.convert_with_stats(src, media_dir=media)
        digest = hashlib.sha256(book).hexdigest()[:16]
        assert f"embedded-{digest}/" in md
        assert len(stats.embedded_books) == 1     # 同じブックは転記置き場を共有
        assert list((media / f"embedded-{digest}").glob("*.png"))
        rep = loss.report(src, stats)
        assert rep["embedded_book_image_transcripts"]["count"] > 0
        images, _un = image_priority.collect(src.name, ".pptx", stats, out, out, src)
        embedded = [r for r in images if r.get("embedded_part")]
        assert embedded and all(r["path"].startswith(f"media/{src.name}/embedded-")
                                for r in embedded)
        out.mkdir(exist_ok=True); mdp = out / "host.pptx.md"
        mdp.write_text(md, encoding="utf-8")
        r = vf.check_one(src, mdp)
        assert r["missing"] == 0 and r["image_missing"] == 0, r
        victim = next((media / f"embedded-{digest}").glob("*.png"))
        victim.write_bytes(b"tampered")
        assert vf.check_one(src, mdp)["image_missing"] > 0


def _priority_docx(path):
    paras = [_para(_docx_drawing(_pic_el("rScreen", 1, alt="架空画面", size=(6, 4))),
                   "架空本文")]
    paras += [_para(_docx_drawing(_pic_el("rLogo", 10 + i, size=(.8, .4))))
              for i in range(5)]
    paras += [_para(_docx_drawing(_pic_el("rSolid", 20, size=(6, 4)))),
              _para(_docx_drawing(_pic_el("rPhoto", 21, size=(6, 4)))),
              _para(_docx_drawing(_pic_el("rSvg", 22, size=(3, 2)))),
              _para(_docx_drawing(_pic_el("rEmf", 23, size=(5, 3)))),
              _para(_docx_drawing(_pic_el(None, 24, link="rExternal"))),
              _para(_docx_drawing(_pic_el("rMissing", 25)))]
    document = f'<w:document {_IMG_NS}><w:body>{"".join(paras)}</w:body></w:document>'
    return _make_docx(path, document, {
        "word/_rels/document.xml.rels": _rels_xml(
            ("rScreen", "image", "media/screen.png"),
            ("rLogo", "image", "media/logo.png"),
            ("rSolid", "image", "media/solid.png"),
            ("rPhoto", "image", "media/photo.png"),
            ("rSvg", "image", "media/diagram.svg"),
            ("rEmf", "image", "media/diagram.emf"),
            ("rExternal", "image", "https://example.invalid/x.png", True),
            ("rMissing", "image", "media/missing.png")),
        "word/media/screen.png": _png_bytes(1000, 650, "screen"),
        "word/media/logo.png": _png_bytes(160, 80, seed=3),
        "word/media/solid.png": _png_bytes(800, 500, "solid"),
        "word/media/photo.png": _png_bytes(800, 500, "photo"),
        "word/media/diagram.svg": b'<svg xmlns="http://www.w3.org/2000/svg">'
                                  b'<text>fictional</text></svg>',
        "word/media/diagram.emf": b"fictional-emf",
    }) or path


def test_image_priority_materials_score_basis_and_hints():
    import json
    from forge import image_priority
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src = _priority_docx(d / "p.docx"); out = d / "out"
        _md, stats = docx_md.convert_with_stats(src, media_dir=out / "media" / src.name)
        images, unavailable = image_priority.collect(src.name, ".docx", stats, out, out, src)
        image_priority.write(out, images, unavailable, 1)
        data = json.loads((out / "_image-priority.json").read_text(encoding="utf-8"))
        by_part = {r["parts"][0]: r for r in data["images"]}
        screen = by_part["word/media/screen.png"]; logo = by_part["word/media/logo.png"]
        assert screen["rank"] < logo["rank"]
        assert screen["score"]["total"] > logo["score"]["total"]
        assert "小さな配置の繰り返し（ロゴ・装飾の可能性）" in logo["hints"]
        assert len(logo["placements"]) == 5
        assert by_part["word/media/solid.png"]["score"]["components"]["text_likeness"] == 0
        assert any("写真の可能性" in h for h in by_part["word/media/photo.png"]["hints"])
        assert by_part["word/media/diagram.svg"]["score"]["components"]["text_likeness"] == 30
        emf = by_part["word/media/diagram.emf"]
        assert emf["undecodable"] and emf["score"]["components"]["text_likeness"] == 12
        assert {r["status"] for r in data["unavailable"]} == {"external", "missing_part"}
        assert set(screen["score"]["basis"]) == set(screen["score"]["components"])
        assert screen["metrics"]["measured"] and screen["metrics"]["bytes_per_pixel"]
        md = (out / "_image-priority.md").read_text(encoding="utf-8")
        assert "スコアは重要さや文字の有無の判定ではない" in md
        assert "OCR は使わず" in md and "配置" in md and "文字らしさ" in md
        first = (out / "_image-priority.json").read_bytes()
        image_priority.write(out, images, unavailable, 1)
        assert (out / "_image-priority.json").read_bytes() == first


def test_cli_image_priority_scan_png_nested_and_zero():
    import json
    import shutil
    import forge_md
    import make_sample_pdf
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"
        (src / "子").mkdir(parents=True)
        _priority_docx(src / "同名.docx"); _priority_docx(src / "子" / "同名.docx")
        (src / "単独.png").write_bytes(_png_bytes(900, 600, "screen"))
        make_sample_pdf.make_scan(src / "スキャン.pdf")
        _pdf_with_image(src / "未抽出.pdf",
                        b"/Type /XObject /Subtype /Image /Width 8 /Height 8 "
                        b"/ColorSpace /DeviceGray /BitsPerComponent 1 "
                        b"/Filter /CCITTFaxDecode")
        assert forge_md.main(["--src", str(src), "--out", str(out), "--no-images"]) == 1
        data = json.loads((out / "_image-priority.json").read_text(encoding="utf-8"))
        assert data["summary"]["documents"] == 5
        assert any(r["document"] == "スキャン.pdf"
                   and "textless_page" in r["placements"][0]["flags"]
                   for r in data["images"])
        png = [r for r in data["images"] if r["document"] == "単独.png"][0]
        assert png["source"] == "単独.png" and png["score"]["components"]["context"] == 20
        assert any(r["path"] and r["path"].startswith("子/media/同名.docx/")
                   for r in data["images"])
        assert any(r["document"] == "未抽出.pdf" and r["status"] == "unextracted"
                   for r in data["unavailable"])
        src2, out2 = d / "src2", d / "out2"; src2.mkdir()
        shutil.copy(SAMPLE / "numbering.docx", src2 / "numbering.docx")
        assert forge_md.main(["--src", str(src2), "--out", str(out2)]) == 0
        assert (out2 / "_image-priority.md").is_file()
        assert json.loads((out2 / "_image-priority.json").read_text(
            encoding="utf-8"))["summary"]["untranscribed"] == 0


def test_verify_images_detects_tampering_and_old_docx_md():
    from forge import pdf_md
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src = _synthetic_image_docx(d / "images.docx")
        out = d / "out"; media = out / "media" / src.name
        md, _stats = docx_md.convert_with_stats(src, media_dir=media)
        out.mkdir(exist_ok=True); mdp = out / "images.docx.md"
        def check(text):
            mdp.write_text(text, encoding="utf-8")
            return vf.check_one(src, mdp)
        assert check(md)["image_missing"] == 0
        assert check(md.split("## 〔画像一覧〕")[0])["image_missing"] > 0
        assert check(re.sub(r"参照=2箇所", "参照=1箇所", md, count=1))["image_missing"] > 0
        assert check(md.replace("申請画面の代替", "消した代替"))["image_missing"] > 0
        # 旧版 docx MD 相当（配置注記も画像一覧も無い）は合格にせず再変換を要求する形になる
        old = "\n".join(l for l in md.split("## 〔画像一覧〕")[0].splitlines()
                        if "画像内の文字は正本に未抽出" not in l) + "\n"
        assert check(old)["image_missing"] > 0
        mdp.write_text(md, encoding="utf-8")
        victim = next(media.glob("*.png")); original = victim.read_bytes()
        victim.unlink(); assert vf.check_one(src, mdp)["image_missing"] > 0
        victim.write_bytes(b"tampered")
        assert vf.check_one(src, mdp)["image_missing"] > 0
        victim.write_bytes(original); assert vf.check_one(src, mdp)["image_missing"] == 0

        pdf = SAMPLE / "loan-guide.pdf"; pmedia = out / "media" / pdf.name
        pmd, _ = pdf_md.convert_with_stats(pdf, pmedia)
        pp = out / "loan-guide.pdf.md"; pp.write_text(pmd, encoding="utf-8")
        assert vf.check_one(pdf, pp)["image_missing"] == 0
        no_note = "\n".join(l for l in pmd.splitlines()
                            if "【変換器】画像 配置 " not in l) + "\n"
        pp.write_text(no_note, encoding="utf-8")
        assert vf.check_one(pdf, pp)["image_missing"] > 0
        pp.write_text(pmd, encoding="utf-8")
        victim = next(pmedia.glob("*.png")); original = victim.read_bytes()
        victim.write_bytes(b"tampered")
        assert vf.check_one(pdf, pp)["image_missing"] > 0
        victim.write_bytes(original)
        (pmedia / f"{victim.stem}.transcript.md").write_text("転記\n", encoding="utf-8")
        assert vf.check_one(pdf, pp)["image_missing"] > 0


def test_pptx_image_out_of_scope_and_old_wording_still_verifies():
    import zipfile
    from forge import loss
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            slide = z.read("ppt/slides/slide1.xml").decode()
        # p:pic の外の図形塗りは転記対象に広げず、喪失に数える
        slide = slide.replace(
            "</p:spTree>",
            '<p:sp><p:nvSpPr><p:cNvPr id="901" name="塗り"/><p:cNvSpPr/><p:nvPr/>'
            '</p:nvSpPr><p:spPr><a:blipFill><a:blip r:embed="rId999"/>'
            '</a:blipFill></p:spPr></p:sp></p:spTree>', 1)
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "fill.pptx",
                     replace={"ppt/slides/slide1.xml": slide})
        _md, stats = pptx_md.convert_with_stats(src)
        assert loss.report(src, stats)["image_references_out_of_scope"]["count"] == 1
        # 旧版 pptx MD には画素数の追記が無いが、配置・抽出実体が合えば画像検査は通る
        out = d / "out"; media = out / "media" / "flow-deck.pptx"
        md, _ = pptx_md.convert_with_stats(SAMPLE / "flow-deck.pptx", media_dir=media)
        old = re.sub(r" \d+x\d+画素", "", md)
        out.mkdir(exist_ok=True); mdp = out / "flow-deck.pptx.md"
        mdp.write_text(old, encoding="utf-8")
        assert vf.check_one(SAMPLE / "flow-deck.pptx", mdp)["image_missing"] == 0


def test_image_stage_independent_regressions_docx_and_priority():
    # 2026-12-12 独立検証の再現: customXml/smartTag 包み、%20 の rels、特殊な資料名、
    # 空白だけの転記、同文の代替テキストの片方削除、極小画像の手がかり
    from forge import image_priority
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); img = _png_bytes(200, 100, "screen")
        body = ('<w:customXml w:element="x">'
                + _para(_docx_drawing(_pic_el("r1", 1, alt="同じ代替")), "包まれた本文")
                + '</w:customXml><w:smartTag w:element="y">'
                + _para(_docx_drawing(_pic_el("r2", 2, alt="同じ代替")), "smart本文")
                + '</w:smartTag>'
                + _para(_docx_drawing(_pic_el("r3", 3)), "空白名")
                + _para(_docx_drawing(_pic_el("r4", 4)), "極小"))
        src = d / "x; 転記）y|z.docx"
        _make_docx(src, f'<w:document {_IMG_NS}><w:body>{body}</w:body></w:document>', {
            "word/_rels/document.xml.rels": _rels_xml(
                ("r1", "image", "media/a.png"), ("r2", "image", "media/b.png"),
                ("r3", "image", "media/my%20image.png"), ("r4", "image", "media/tiny.png")),
            "word/media/a.png": img, "word/media/b.png": _png_bytes(201, 100, "screen"),
            "word/media/my image.png": _png_bytes(202, 100, "screen"),
            "word/media/tiny.png": _png_bytes(2, 11, "solid")})
        out = d / "out"; media = out / "media" / src.name
        md, stats = docx_md.convert_with_stats(src, media_dir=media)
        assert "包まれた本文" in md and "smart本文" in md
        assert all(e.status == "embedded" for e in stats.registry.entries)
        out.mkdir(exist_ok=True); mdp = out / (src.name + ".md")
        mdp.write_text(md, encoding="utf-8")
        r = vf.check_one(src, mdp)
        assert r["missing"] == 0 and r["image_missing"] == 0, r
        images, _un = image_priority.collect(src.name, ".docx", stats, out, out, src)
        tiny = [x for x in images if x["pixels"] == [2, 11]][0]
        assert any("極小画像" in h for h in tiny["hints"])
        # 同文の代替テキストは件数まで見る（片方削除で落ちる）
        mdp.write_text(md.replace("代替テキスト=同じ代替", "代替テキスト=消した", 1),
                       encoding="utf-8")
        assert vf.check_one(src, mdp)["image_missing"] > 0
        # 空白だけの転記ファイルは転記済みにしない
        victim = next(media.glob("*.png"))
        (media / (victim.stem + ".transcript.md")).write_text("  \n\n", encoding="utf-8")
        md2, stats2 = docx_md.convert_with_stats(src, media_dir=media)
        assert not any(e.transcribed for e in stats2.registry.entries)
        mdp.write_text(md2, encoding="utf-8")
        assert vf.check_one(src, mdp)["image_missing"] == 0


def test_image_stage_independent_regressions_pdf_inline_form_and_pptx_scope():
    # PDF インライン画像の略記（/CS /RGB）と Form 内2配置、pptx 描画/マスタ類の対象外計数
    import make_sample_pdf
    from forge import loss, pdf_md
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); b = make_sample_pdf.PdfBuilder()
        img = b.stream(b.reserve(),
                       b"/Type /XObject /Subtype /Image /Width 4 /Height 4 "
                       b"/ColorSpace /DeviceRGB /BitsPerComponent 8", bytes(range(48)))
        form = b.stream(b.reserve(),
                        b"/Type /XObject /Subtype /Form /BBox [0 0 200 200] /Resources "
                        b"<< /XObject << /Im2 " + str(img).encode() + b" 0 R >> >>",
                        b"q 80 0 0 80 0 0 cm /Im2 Do Q q 40 0 0 40 100 0 cm /Im2 Do Q\n")
        ops = (b.text(60, 750, 12, "架空の本文。") + b"q 1 0 0 1 60 500 cm /Im1 Do Q\n"
               + b"q 50 0 0 50 60 300 cm BI /W 2 /H 2 /CS /RGB /BPC 8 ID "
               + bytes([255, 0, 0, 0, 255, 0, 0, 0, 255, 9, 9, 9]) + b" EI Q\n")
        p = d / "inline.pdf"; make_sample_pdf._finish(b, p, [ops], image=form)
        out = d / "out"; md, stats = pdf_md.convert_with_stats(p, out / "media" / p.name)
        assert len(stats.images) == 3 and all(r["extracted"] for r in stats.images)
        out.mkdir(exist_ok=True); mdp = out / (p.name + ".md")
        mdp.write_text(md, encoding="utf-8")
        r = vf.check_one(p, mdp)
        assert r["image_checks"] == 3 and r["image_missing"] == 0, r
        for f in (out / "media" / p.name).glob("*"):
            f.unlink()
        assert vf.check_one(p, mdp)["image_missing"] > 0
        ns = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
              'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "s.pptx", extra={
            "ppt/drawings/drawing1.xml": f'<p:drawing {ns}><a:blip r:embed="rX"/></p:drawing>',
            "ppt/handoutMasters/handoutMaster1.xml":
                f'<p:handoutMaster {ns}><a:blip r:embed="rY"/></p:handoutMaster>'})
        _md, st = pptx_md.convert_with_stats(src)
        oos = loss.report(src, st)["image_references_out_of_scope"]
        assert oos["count"] == 2 and len(oos["parts"]) == 2, oos


# ---------------------------------------------------------------- 増分変換と索引
def _convert(src, out, *extra):
    import contextlib, io
    import forge_md
    err = io.StringIO()
    with contextlib.redirect_stderr(err), contextlib.redirect_stdout(io.StringIO()):
        rc = forge_md.main(["--src", str(src), "--out", str(out), *extra])
    return rc, err.getvalue()


def _tree_bytes(out):
    return {q.relative_to(out).as_posix(): q.read_bytes()
            for q in sorted(out.rglob("*")) if q.is_file()}


def test_incremental_reuse_transcript_only_and_byte_equality_with_full():
    import json, shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out, fresh = d / "src", d / "out", d / "fresh"
        (src / "業務").mkdir(parents=True)
        shutil.copy(SAMPLE / "requirements.docx", src / "業務" / "要件.docx")
        shutil.copy(SAMPLE / "flow-deck.pptx", src / "フロー.pptx")
        shutil.copy(SAMPLE / "loan-ledger.xlsx", src / "台帳.xlsx")
        rc, _ = _convert(src, out, "--no-images"); assert rc == 0
        before = _tree_bytes(out)
        rc, err = _convert(src, out, "--no-images")
        assert rc == 0 and err.count("再利用:") == 3 and "変換中:" not in err
        assert _tree_bytes(out) == before            # 実行時刻等でファイルが揺れない
        # 転記1件だけ足す: その資料だけ再変換し、全体レポート・索引へ反映される
        prio = json.loads((out / "_image-priority.json").read_text(encoding="utf-8"))
        tr_rel = next(r["transcript_path"] for r in prio["images"] if r["document"] == "フロー.pptx")
        (out / tr_rel).write_text("視覚読み取りの転記。架空の図の文字。\n", encoding="utf-8")
        rc, err = _convert(src, out, "--no-images")
        assert rc == 0 and err.count("変換中:") == 1 and "変換中: フロー.pptx" in err
        assert json.loads((out / "_image-priority.json").read_text(encoding="utf-8"))["summary"]["transcribed"] == 1
        assert "済み1" in (out / "_index.md").read_text(encoding="utf-8")
        # 同じ転記を置いた空の出力先への全件変換と、状態・索引・レポートまでバイト一致
        (fresh / tr_rel).parent.mkdir(parents=True)
        shutil.copy(out / tr_rel, fresh / tr_rel)
        rc, _ = _convert(src, fresh, "--no-images", "--full"); assert rc == 0
        assert _tree_bytes(out) == _tree_bytes(fresh)
        # 出力の改変・欠けは再利用せず、その資料だけ作り直す
        (out / "台帳.xlsx.md").write_text("手で直した\n", encoding="utf-8")
        rc, err = _convert(src, out, "--no-images")
        assert err.count("変換中:") == 1 and _tree_bytes(out) == _tree_bytes(fresh)


def test_incremental_tool_change_corrupt_state_failure_retry_and_no_text_reuse():
    import json, shutil
    from pypdf import PdfWriter
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; src.mkdir()
        shutil.copy(SAMPLE / "requirements.docx", src / "要件.docx")
        (src / "壊れた.xlsx").write_bytes(b"not a zip")
        w = PdfWriter(); w.add_blank_page(595, 842); w.write(str(src / "白紙.pdf"))
        rc, _ = _convert(src, out); assert rc == 1
        rc, err = _convert(src, out)
        # 壊れた資料は毎回試し、テキスト層の無い pdf（実体つきの決定的な失敗）は再利用する
        assert rc == 1 and "変換中: 壊れた.xlsx" in err and "再利用: 白紙.pdf" in err
        assert "再利用: 要件.docx" in err
        state = json.loads((out / "_convert-state.json").read_text(encoding="utf-8"))
        state["documents"]["要件.docx"]["fingerprint"]["tool"]["code_sha256"] = "0" * 64
        (out / "_convert-state.json").write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
        rc, err = _convert(src, out)
        assert "変換中: 要件.docx" in err           # ツール更新で無効化
        (out / "_convert-state.json").write_text("{壊れた", encoding="utf-8")
        rc, err = _convert(src, out)
        assert "増分状態" in err and "再利用:" not in err and (out / "要件.docx.md").is_file()
        shutil.copy(SAMPLE / "loan-ledger.xlsx", src / "壊れた.xlsx")   # 直せば通る
        rc, err = _convert(src, out)
        assert "変換中: 壊れた.xlsx" in err
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert [f["file"] for f in rep["failed"]] == ["白紙.pdf"]


def test_incremental_delete_rename_guide_stale_empty_guard_and_scope():
    import json, shutil
    import forge_guide
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; src.mkdir()
        shutil.copy(SAMPLE / "requirements.docx", src / "要件.docx")
        shutil.copy(SAMPLE / "flow-deck.pptx", src / "フロー.pptx")
        assert _convert(src, out, "--no-images")[0] == 0
        assert forge_guide.main(["template", "--src", str(src), "--md", str(out)]) == 0
        guide = out / "フロー.pptx.guide.md"; guide_text = guide.read_text(encoding="utf-8")
        assert "forge-guide source-sha256:" in guide_text
        # 資料が変わってもガイドは触らず、索引と guide verify で「古い」と言う
        _rezip(src / "フロー.pptx", d / "new.pptx", extra={"docProps/extra.xml": "<x/>"})
        shutil.copy(d / "new.pptx", src / "フロー.pptx")
        rc, err = _convert(src, out, "--no-images")
        assert rc == 0 and "変換中: フロー.pptx" in err and guide.read_text(encoding="utf-8") == guide_text
        assert "ガイドが古い" in (out / "_index.md").read_text(encoding="utf-8")
        assert forge_guide.main(["verify", str(guide)]) == 1
        # 削除: 記録済みの正本だけ消え、ガイドは対応の無いものとして索引に残る
        (src / "要件.docx").unlink(); (src / "フロー.pptx").rename(src / "改名.pptx")
        rc, _ = _convert(src, out, "--no-images"); assert rc == 0
        assert not (out / "要件.docx.md").exists() and not (out / "フロー.pptx.md").exists()
        assert not (out / "media" / "フロー.pptx").exists() and (out / "改名.pptx.md").is_file()
        assert guide.is_file() and "フロー.pptx.guide.md" in (out / "_index.md").read_text(encoding="utf-8")
        # 単一ファイル指定（範囲が違う）では範囲外の出力・記録を消さない
        rc, _ = _convert(src / "改名.pptx", out, "--no-images"); assert rc == 0
        assert guide.is_file() and (out / "改名.pptx.md").is_file()
        # 対象0件は入力の取り違えを疑って止める（--allow-empty でだけ進む）
        empty = d / "empty"; empty.mkdir()
        assert _convert(src, out, "--no-images")[0] == 0      # 範囲を戻す
        (src / "改名.pptx").unlink()
        rc, err = _convert(src, out, "--no-images")
        assert rc == 2 and (out / "改名.pptx.md").is_file()
        assert _convert(src, out, "--no-images", "--allow-empty")[0] == 0
        assert not (out / "改名.pptx.md").exists() and guide.is_file()


def test_slide_render_replaces_namespace_and_keeps_no_pdf():
    import shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; src.mkdir()
        shutil.copy(SAMPLE / "flow-deck.pptx", src / "フロー.pptx")
        count = [6]
        orig = pptx_md.render_images
        def fake(pptx, outdir):
            outdir.mkdir(parents=True, exist_ok=True)
            got = []
            for i in range(1, count[0] + 1):
                q = outdir / f"{pptx.stem}-{i}.png"; q.write_bytes(b"png%d" % i); got.append(q)
            return got, ""
        pptx_md.render_images = fake
        try:
            assert _convert(src, out)[0] == 0
            (out / "slide-images" / "フロー.pdf").write_bytes(b"old pdf")
            (out / "slide-images" / "フロー-99.png").write_bytes(b"old")
            count[0] = 4
            _rezip(src / "フロー.pptx", d / "n.pptx", extra={"docProps/extra.xml": "<x/>"})
            shutil.copy(d / "n.pptx", src / "フロー.pptx")
            assert _convert(src, out)[0] == 0
        finally:
            pptx_md.render_images = orig
        names = sorted(q.name for q in (out / "slide-images").iterdir())
        assert names == [f"フロー-{i}.png" for i in range(1, 5)], names   # 古いPNG・描画PDFは残らない
        assert "対応付けていない" in (out / "フロー.pptx.md").read_text(encoding="utf-8")


def test_index_lists_status_skipped_failed_and_is_not_canonical():
    import json, shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"
        (src / "子 フォルダ").mkdir(parents=True)
        shutil.copy(SAMPLE / "requirements.docx", src / "子 フォルダ" / "要件 資料.docx")
        (src / "壊れた.xlsx").write_bytes(b"not a zip")
        (src / "旧.doc").write_bytes(b"old")
        rc, _ = _convert(src, out); assert rc == 1
        index = (out / "_index.md").read_text(encoding="utf-8")
        assert "機械生成した目次であって、正本ではない" in index
        assert "変換済み" in index and "失敗" in index and "旧.doc" in index and "未対応の形式" in index
        assert "%20" in index                       # 空白のあるパスもリンクが切れない
        assert "人間の判断待ち" in index and "Office ファイルとして開けません" in index
        # --fail-fast の未処理も索引に出て、既存記録は残る
        shutil.copy(SAMPLE / "loan-ledger.xlsx", src / "あ台帳.xlsx")
        (src / "あ壊れた.xlsx").write_bytes(b"not a zip")
        rc, _ = _convert(src, out, "--fail-fast"); assert rc == 1
        rep = json.loads((out / "_convert-report.json").read_text(encoding="utf-8"))
        assert rep["not_attempted"] and "未処理" in (out / "_index.md").read_text(encoding="utf-8")
        state = json.loads((out / "_convert-state.json").read_text(encoding="utf-8"))
        assert "子 フォルダ/要件 資料.docx" in state["documents"]


def test_incremental_scope_switch_and_hand_edited_state_do_not_delete():
    # 2026-12-12 独立検証: 再帰→直下のみを2回続けると前回範囲の書き換えで
    # サブフォルダ出力が消え、手直し状態の ../ で出力外が消え、壊れた記録で落ちた
    import json, os, shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; (src / "子").mkdir(parents=True)
        shutil.copy(SAMPLE / "requirements.docx", src / "a.docx")
        shutil.copy(SAMPLE / "loan-ledger.xlsx", src / "子" / "b.xlsx")
        assert _convert(src, out)[0] == 0
        for _ in range(2):
            assert _convert(src, out, "--no-recursive")[0] == 0
            assert (out / "子" / "b.xlsx.md").is_file()
        victim = d / "victim.txt"; victim.write_text("x", encoding="utf-8")
        guide = out / "a.docx.guide.md"; guide.write_text("人間の仕事\n", encoding="utf-8")
        st = json.loads((out / "_convert-state.json").read_text(encoding="utf-8"))
        st["documents"]["消えた.docx"] = {"fingerprint": {}, "result": {},
            "outputs": {"../victim.txt": "0" * 64, "a.docx.guide.md": "0" * 64}}
        st["documents"]["a.docx"] = "壊れた記録"
        (out / "_convert-state.json").write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")
        rc, err = _convert(src, out, "--no-recursive")
        assert rc == 0 and "無視します" in err and victim.is_file() and guide.is_file()
        # 途中のシンボリックリンクで出力外を指す削除もしない
        outside = d / "outside"; outside.mkdir()
        (outside / "b.xlsx.md").write_text("victim", encoding="utf-8")
        shutil.rmtree(out / "子"); os.symlink(outside, out / "子")
        (src / "子" / "b.xlsx").unlink()
        assert _convert(src, out)[0] == 0 and (outside / "b.xlsx.md").is_file()


def test_incremental_embedded_and_standalone_transcripts_and_special_names():
    import json, shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; src.mkdir()
        book = _synthetic_image_xlsx(d / "book.xlsx").read_bytes()
        _rezip(SAMPLE / "flow-deck.pptx", src / "host.pptx",
               {"ppt/embeddings/book.xlsx": book})
        shutil.copy(SAMPLE / "requirements.docx", src / "要]件`#?.docx")
        shutil.copy(SAMPLE / "flow.png", src / "図.png")
        assert _convert(src, out, "--no-images")[0] == 0
        index = (out / "_index.md").read_text(encoding="utf-8")
        assert "%5D" in index and "%23%3F" in index and "&#96;" in index
        prio = json.loads((out / "_image-priority.json").read_text(encoding="utf-8"))
        tr = next(r["transcript_path"] for r in prio["images"]
                  if "embedded-" in (r.get("transcript_path") or ""))
        (out / tr).write_text("視覚読み取りの転記。架空。\n", encoding="utf-8")
        rc, err = _convert(src, out, "--no-images")
        assert rc == 0 and err.count("変換中:") == 1 and "host.pptx" in err
        # 単独 png の転記置き場所の切り替え（資料の隣→出力→隣へ戻る）
        (src / "図.png.transcript.md").write_text("隣の転記\n", encoding="utf-8")
        assert _convert(src, out, "--no-images")[1].count("変換中:") == 1
        (out / "図.png.transcript.md").write_text("出力の転記\n", encoding="utf-8")
        assert _convert(src, out, "--no-images")[1].count("変換中:") == 1
        assert "出力の転記" in (out / "図.png.md").read_text(encoding="utf-8")
        (out / "図.png.transcript.md").unlink()
        assert _convert(src, out, "--no-images")[1].count("変換中:") == 1
        assert "隣の転記" in (out / "図.png.md").read_text(encoding="utf-8")


# ---------------------------------------------------------------- 容器単位の検査
def _check_md(src, md_text, d):
    out = Path(d) / (Path(src).name + ".md")
    out.write_text(md_text, encoding="utf-8")
    return vf.check_one(Path(src), out)


def test_container_docx_body_header_comment_and_state_notes():
    """本文・ヘッダー・コメントの取り違え、状態注記の移動、同じフィールド命令の片方削除。"""
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        field = ('<w:p><w:fldSimple w:instr=" SEQ 図 "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>')
        doc = (f'<w:document {w}><w:body>'
               '<w:p><w:r><w:t>本文だけの要件アルファ</w:t></w:r></w:p>'
               '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>隠れた旧案</w:t></w:r></w:p>'
               + field + field + '</w:body></w:document>')
        hdr = f'<w:hdr {w}><w:p><w:r><w:t>ヘッダーだけの版ベータ</w:t></w:r></w:p></w:hdr>'
        cm = (f'<w:comments {w}><w:comment w:id="1" w:author="架空" w:date="2026-12-12T00:00:00Z">'
              '<w:p><w:r><w:t>コメントだけの疑問ガンマ</w:t></w:r></w:p></w:comment></w:comments>')
        src = d / "c.docx"
        _make_docx(src, doc, {"word/header1.xml": hdr, "word/comments.xml": cm})
        md = docx_md.convert(src)
        r = _check_md(src, md, d)
        assert r["missing"] == 0 and r["container_missing"] == 0 and r["state_missing"] == 0, r
        swapped = (md.replace("本文だけの要件アルファ", "@@").replace("ヘッダーだけの版ベータ", "本文だけの要件アルファ")
                   .replace("@@", "ヘッダーだけの版ベータ"))
        r = _check_md(src, swapped, d)
        assert r["missing"] == 0 and r["container_missing"] >= 2, r   # 全体では揃っていても容器で落ちる
        note = next(l for l in md.split("\n") if "隠し文字:" in l)
        r = _check_md(src, md.replace(note + "\n", "") + note + "\n", d)
        assert r["state_missing"] > 0, r                              # 注記の末尾への移動
        lines = md.split("\n")
        lines.remove(next(l for l in lines if "フィールド:" in l))
        assert _check_md(src, "\n".join(lines), d)["state_missing"] == 1   # 同じ命令の片方削除


def test_container_xlsx_sheets_formula_count_and_pptx_slides_field():
    import zipfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook(); wb.active.title = "甲シート"
        wb.active["A1"], wb.active["B1"], wb.active["B2"] = "甲だけの値", "=1+2", "=1+2"
        wb.create_sheet("乙シート")["A1"] = "乙だけの値"
        wb.save(d / "x.xlsx")
        md = xlsx_md.convert(d / "x.xlsx")
        r = _check_md(d / "x.xlsx", md, d)
        assert r["missing"] == 0 and r["container_missing"] == 0, r
        swapped = (md.replace("甲だけの値", "@@").replace("乙だけの値", "甲だけの値")
                   .replace("@@", "乙だけの値"))
        r = _check_md(d / "x.xlsx", swapped, d)
        assert r["missing"] == 0 and r["container_missing"] >= 2, r
        assert _check_md(d / "x.xlsx", md.replace("数式 =1+2; ", "数式 =9+9; ", 1), d)["missing"] == 1
        # pptx: スライド間の取り違えと a:fld の type 書き換え
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            slide = z.read("ppt/slides/slide1.xml").decode()
        slide = slide.replace("</a:p>", '<a:fld id="{x}" type="slidenum"><a:t>1</a:t></a:fld></a:p>', 1)
        src = _rezip(SAMPLE / "flow-deck.pptx", d / "p.pptx", replace={"ppt/slides/slide1.xml": slide})
        md = pptx_md.convert(src)
        r = _check_md(src, md, d)
        assert r["missing"] == 0 and r["container_missing"] == 0 and r["state_missing"] == 0, r
        a, b = "社内備品貸出 業務フロー説明資料", "貸出申請〜返却 業務フロー（スイムレーン）"
        r = _check_md(src, md.replace(a, "@@").replace(b, a).replace("@@", b), d)
        assert r["container_missing"] >= 2, r
        assert _check_md(src, md.replace("a:fld type=slidenum", "a:fld type=datetime"), d)["state_missing"] == 1
        r = _check_md(src, md.replace("## 〔スライド 2〕", "## 〔スライド 9〕"), d)
        assert r["container_missing"] > 0, r                          # 見出しの連続性


def test_container_pdf_aux_section_and_page_headings():
    from forge import pdf_md
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        md = pdf_md.convert(SAMPLE / "loan-guide.pdf")
        r = _check_md(SAMPLE / "loan-guide.pdf", md, d)
        assert r["container_missing"] == 0, r
        line = "> 閾値は未確定。部門長に確認すること。\n"
        r = _check_md(SAMPLE / "loan-guide.pdf", md.replace(line, "") + line, d)
        assert r["pdf_format"]["aux_missing"] == 0 and r["container_missing"] == 1, r
        assert _check_md(SAMPLE / "loan-guide.pdf",
                         md.replace("## 〔ページ 3〕", "## 〔ページ 2〕"), d)["container_missing"] > 0


def _ole_xlsx(d, book, extra_ole=1):
    """シート1に同じブックへの OLE 参照を extra_ole 件持つ xlsx。"""
    import zipfile
    from openpyxl import Workbook
    wb = Workbook(); wb.active["A1"] = "親シートの値"
    wb.create_sheet("別シート")["A1"] = "別シートの値"
    wb.save(d / "x.xlsx")
    with zipfile.ZipFile(d / "x.xlsx") as z:
        sheet = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet")][0]
        xml = z.read(sheet).decode()
    if "xmlns:r=" not in xml:
        xml = xml.replace("<worksheet", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', 1)
    oles = "".join(f'<oleObject progId="Excel.Sheet" shapeId="{1025 + i}" r:id="rId9"/>'
                   for i in range(extra_ole))
    xml = xml.replace("</worksheet>", f"<oleObjects>{oles}</oleObjects></worksheet>")
    rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"'
            ' Target="../embeddings/book.xlsx"/></Relationships>')
    return _rezip(d / "x.xlsx", d / "y.xlsx",
                  {"xl/embeddings/book.xlsx": book,
                   sheet.replace("worksheets/", "worksheets/_rels/") + ".rels": rels},
                  {sheet: xml})


def test_container_embedded_reference_count_duplicate_and_too_large_note():
    import io
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        src = _ole_xlsx(d, _book_bytes(d, "b.xlsx", "埋め込みの閾値"), extra_ole=2)
        md = xlsx_md.convert(src)
        assert md.count("<!-- embedded-xlsx ") == 2, md
        r = _check_md(src, md, d)
        assert r["missing"] == 0 and r["container_missing"] == 0 and r["embedded_workbooks"] == 2, r
        block = re.search(r"<!-- embedded-xlsx .*?\n<!-- /embedded-xlsx -->\n", md, re.S).group(0)
        assert _check_md(src, md.replace(block, "", 1), d)["container_missing"] > 0   # 片方削除
        assert _check_md(src, md + block, d)["container_missing"] > 0                  # 複製注入
        # 上限超過（パーツ数）の未展開注記は、消しても全体照合では見えない
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
            for i in range(10001):
                z.writestr(f"xl/parts/p{i}.xml", "")
        src2 = _rezip(SAMPLE / "flow-deck.pptx", d / "big.pptx",
                      {"ppt/embeddings/big.xlsx": buf.getvalue()})
        md2 = pptx_md.convert(src2)
        assert "未展開: ppt/embeddings/big.xlsx" in md2
        assert _check_md(src2, md2, d)["container_missing"] == 0
        stripped = "\n".join(l for l in md2.split("\n") if "未展開: ppt/embeddings/big.xlsx" not in l)
        assert _check_md(src2, stripped, d)["container_missing"] == 1


def test_container_chart_host_and_book_reference():
    """グラフの文字と externalData のブックは、描画を持つシートの容器で見る。"""
    import zipfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook(); wb.active["A1"] = "グラフのあるシート"
        wb.create_sheet("別")["A1"] = "別のシートの値"
        wb.save(d / "x.xlsx")
        with zipfile.ZipFile(d / "x.xlsx") as z:
            sheet = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet")][0]
            xml = z.read(sheet).decode()
        if "xmlns:r=" not in xml:
            xml = xml.replace("<worksheet", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', 1)
        xml = xml.replace("</worksheet>", '<drawing r:id="rId1"/></worksheet>')
        drawing = ('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
                   ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
                   ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
                   ' xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                   '<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>'
                   '<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>'
                   '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="図"/>'
                   '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>'
                   '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                   '<c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>'
                   '<xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>')
        def rels(rid, kind, tgt):
            return ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}"'
                    f' Target="{tgt}"/></Relationships>')
        chart = _CHART.replace('xmlns:a=', 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a=')
        chart = chart.replace("</c:chartSpace>", '<c:externalData r:id="rId1"/></c:chartSpace>')
        src = _rezip(d / "x.xlsx", d / "y.xlsx",
                     {"xl/drawings/drawing1.xml": drawing,
                      "xl/drawings/_rels/drawing1.xml.rels": rels("rId1", "chart", "../charts/chart1.xml"),
                      "xl/charts/chart1.xml": chart,
                      "xl/charts/_rels/chart1.xml.rels": rels("rId1", "package", "../embeddings/book.xlsx"),
                      "xl/embeddings/book.xlsx": _book_bytes(d, "b.xlsx", "グラフの元データ"),
                      sheet.replace("worksheets/", "worksheets/_rels/") + ".rels":
                          rels("rId1", "drawing", "../drawings/drawing1.xml")},
                     {sheet: xml})
        md = xlsx_md.convert(src)
        assert "グラフの元データ" in md and "架空の貸出件数" in md, md
        r = _check_md(src, md, d)
        assert r["missing"] == 0 and r["container_missing"] == 0, r
        block = re.search(r"<!-- embedded-xlsx .*?\n<!-- /embedded-xlsx -->\n", md, re.S).group(0)
        moved = md.replace(block, "", 1) + block     # 別シートの後ろへ移す
        assert _check_md(src, moved, d)["container_missing"] > 0


def test_guide_mechanical_hash_and_slide_correspondence():
    from forge import pptx_guide
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        can = pptx_md.convert(SAMPLE / "flow-deck.pptx")
        guide = pptx_guide.template(SAMPLE / "flow-deck.pptx", d)
        res = pptx_guide.verify(guide, can)
        assert res["ok"] and res["slides_empty"] and not res["mechanical_unhashed"], res
        tampered = guide.replace("- コネクタ", "- コネクタ改変", 1)
        res = pptx_guide.verify(tampered, can)
        assert not res["ok"] and res["mechanical_tampered"], res
        dropped = re.sub(r"<!-- forge:agent slide=2 -->.*?<!-- /forge:agent -->\n", "", guide, flags=re.S)
        res = pptx_guide.verify(dropped, can)
        assert not res["ok"] and res["structure_problems"], res
        old = re.sub(r"(<!-- forge:mechanical slide=\d+) sha256=[0-9a-f]{64}", r"\1", guide)
        res = pptx_guide.verify(old, can)
        assert res["ok"] and res["mechanical_unhashed"], res   # 旧ガイドは報告だけ



# 独立検証（2026-12-12）で見つけた欠陥の回帰テスト。改竄は実装側と別の作り方にする
def test_container_pptx_display_order_and_nonstandard_part():
    """表示順とパーツ番号がずれても、定型外パーツ名でも、クリーンな変換は通る。"""
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        with zipfile.ZipFile(SAMPLE / "flow-deck.pptx") as z:
            data = {n: z.read(n) for n in z.namelist()}
        pres = data["ppt/presentation.xml"].decode()
        ids = re.findall(r"<p:sldId [^>]*/>", pres)
        assert len(ids) >= 3
        pres = (pres.replace(ids[0], "@@0@@").replace(ids[1], "@@1@@").replace(ids[2], "@@2@@")
                .replace("@@0@@", ids[2]).replace("@@1@@", ids[0]).replace("@@2@@", ids[1]))
        rels = data["ppt/_rels/presentation.xml.rels"].decode().replace(
            "slides/slide3.xml", "slides/slideC.xml")
        src = d / "r.pptx"
        with zipfile.ZipFile(src, "w") as o:
            for n, b in data.items():
                if n == "ppt/slides/slide3.xml":
                    o.writestr("ppt/slides/slideC.xml", b)
                elif n == "ppt/slides/_rels/slide3.xml.rels":
                    o.writestr("ppt/slides/_rels/slideC.xml.rels", b)
                elif n == "ppt/presentation.xml":
                    o.writestr(n, pres)
                elif n == "ppt/_rels/presentation.xml.rels":
                    o.writestr(n, rels)
                else:
                    o.writestr(n, b)
        md = pptx_md.convert(src)
        r = _check_md(src, md, d)
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["container_missing"] == 0, r


def test_container_xlsx_nonstandard_sheet_shared_drawing_chartsheet():
    """ワークシート判定は rels の Type。共有描画はシート数だけ数え、チャートシートは孤児節。"""
    import zipfile
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook(); wb.active.title = "甲"; wb.active["A1"] = "甲のセル値"
        wb.create_sheet("乙")["A1"] = "乙のセル値"; wb.save(d / "x.xlsx")
        with zipfile.ZipFile(d / "x.xlsx") as z:
            data = {n: z.read(n) for n in z.namelist()}
        drawing = ('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
                   ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                   '<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>'
                   '<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="457200"/>'
                   '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="s"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/>'
                   '<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>共有描画の文字</a:t></a:r></a:p>'
                   '</xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>')
        rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"'
                ' Target="../drawings/drawing1.xml"/></Relationships>')
        for sp in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
            xml = data[sp].decode()
            if "xmlns:r=" not in xml:
                xml = xml.replace("<worksheet", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', 1)
            data[sp] = xml.replace("</worksheet>", '<drawing r:id="rId91"/></worksheet>')
            data[sp.replace("worksheets/", "worksheets/_rels/") + ".rels"] = rels
        data["xl/drawings/drawing1.xml"] = drawing
        # 1枚目を定型外パーツ名にする（rels の Type は worksheet のまま）
        data["xl/_rels/workbook.xml.rels"] = data["xl/_rels/workbook.xml.rels"].decode().replace(
            "worksheets/sheet1.xml", "sheets/partA.xml")
        data["[Content_Types].xml"] = data["[Content_Types].xml"].decode().replace(
            "/xl/worksheets/sheet1.xml", "/xl/sheets/partA.xml")
        data["xl/sheets/partA.xml"] = data.pop("xl/worksheets/sheet1.xml")
        data["xl/sheets/_rels/partA.xml.rels"] = data.pop("xl/worksheets/_rels/sheet1.xml.rels")
        src = d / "y.xlsx"
        with zipfile.ZipFile(src, "w") as o:
            for n, b in data.items():
                o.writestr(n, b)
        md = xlsx_md.convert(src)
        assert md.count("共有描画の文字") == 2
        r = _check_md(src, md, d)
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["container_missing"] == 0, r
        wb = Workbook(); ws = wb.active; ws.title = "甲"; ws["A1"] = "甲のセル値"; ws["A2"] = 3
        chart = BarChart(); chart.title = "チャートシート題"
        chart.add_data(Reference(ws, min_col=1, min_row=2, max_row=2))
        wb.create_chartsheet("図表").add_chart(chart); wb.save(d / "c.xlsx")
        r = _check_md(d / "c.xlsx", xlsx_md.convert(d / "c.xlsx"), d)
        assert r["missing"] == 0 and r["container_missing"] == 0 and r["container_unchecked"] == 0, r


def test_container_boundary_fake_notes_and_pdf_duplicate_section():
    """節見出し直前へのブロック移動、偽の注記での補償、PDF 節見出しの複製は落ちる。"""
    from forge import pdf_md
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        src = _ole_xlsx(d, _book_bytes(d, "b.xlsx", "埋め込みの値"), extra_ole=1)
        md = xlsx_md.convert(src)
        block = re.search(r"<!-- embedded-xlsx .*?\n<!-- /embedded-xlsx -->\n", md, re.S).group(0)
        without = md.replace(block, "", 1)
        i = without.find("## 〔シート: 別シート〕")
        # ブロックは元々1枚目。2枚目の見出し直前（＝1枚目の末尾）は正しい容器のままなので、
        # 別シート側の判定は「見出しの直後へ移す」ではなく末尾移動と偽注記で見る
        assert _check_md(src, without[:i] + block + without[i:], d)["container_missing"] == 0
        assert _check_md(src, without + block, d)["container_missing"] > 0
        fake = md + "\n> 【変換器】OLE埋め込みブック未展開: xl/embeddings/book.xlsx（偽）\n"
        assert _check_md(src, fake, d)["container_missing"] > 0
        wb = Workbook(); wb.active["A1"] = "=3+4"; wb.active["A2"] = "=3+4"; wb.save(d / "f.xlsx")
        md = xlsx_md.convert(d / "f.xlsx").replace("数式 =3+4; ", "数式 =9+9; ", 1)
        assert _check_md(d / "f.xlsx", md + "\n> 【変換器】数式 =3+4; 偽装\n", d)["missing"] == 1
        md = pdf_md.convert(SAMPLE / "loan-guide.pdf")
        line = "> 架空 花子\n"
        moved = md.replace(line, "", 1) + "\n## 〔フォーム〕\n" + line
        assert _check_md(SAMPLE / "loan-guide.pdf", moved, d)["container_missing"] > 0


def test_container_embedded_block_before_heading_is_previous_section():
    """2枚目のブックを2枚目の見出し直前へ移す改竄（直後の行で帰属すると通っていた）。"""
    import zipfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        wb = Workbook(); wb.active.title = "甲"; wb.active["A1"] = "甲の値です"
        wb.create_sheet("乙")["A1"] = "乙の値です"; wb.save(d / "x.xlsx")
        with zipfile.ZipFile(d / "x.xlsx") as z:
            data = {n: z.read(n) for n in z.namelist()}
        sp = "xl/worksheets/sheet2.xml"; xml = data[sp].decode()
        if "xmlns:r=" not in xml:
            xml = xml.replace("<worksheet", '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', 1)
        data[sp] = xml.replace("</worksheet>",
                               '<oleObjects><oleObject progId="Excel.Sheet" shapeId="1" r:id="rId9"/></oleObjects></worksheet>')
        data["xl/worksheets/_rels/sheet2.xml.rels"] = (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"'
            ' Target="../embeddings/book.xlsx"/></Relationships>')
        data["xl/embeddings/book.xlsx"] = _book_bytes(d, "b.xlsx", "乙のブック値")
        src = d / "y.xlsx"
        with zipfile.ZipFile(src, "w") as o:
            for n, b in data.items():
                o.writestr(n, b)
        md = xlsx_md.convert(src)
        assert _check_md(src, md, d)["container_missing"] == 0
        block = re.search(r"<!-- embedded-xlsx .*?\n<!-- /embedded-xlsx -->\n", md, re.S).group(0)
        without = md.replace(block, "", 1)
        i = without.find("## 〔シート: 乙〕")
        assert _check_md(src, without[:i] + block + without[i:], d)["container_missing"] > 0


def test_guide_heading_crlf_and_docx_unchecked_comments():
    from forge import pptx_guide
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        can = pptx_md.convert(SAMPLE / "flow-deck.pptx")
        guide = pptx_guide.template(SAMPLE / "flow-deck.pptx", d)
        assert pptx_guide.verify(guide.replace("\n", "\r\n"), can)["ok"]
        res = pptx_guide.verify(guide.replace("## スライド 1", "## スライド 99", 1), can)
        assert not res["ok"] and res["structure_problems"], res
        w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        _make_docx(d / "c.docx",
                   f'<w:document {w}><w:body><w:p><w:r><w:t>本文の文です</w:t></w:r></w:p></w:body></w:document>',
                   {"word/comments1.xml": f'<w:comments {w}><w:comment w:id="1">'
                    '<w:p><w:r><w:t>定型外コメント文</w:t></w:r></w:p></w:comment></w:comments>'})
        r = _check_md(d / "c.docx", docx_md.convert(d / "c.docx"), d)
        assert r["container_unchecked"] == 1 and r["missing"] == 1, r   # 黙って合格側に混ぜない

def test_index_clues_states_caps_and_sources():
    from forge import index_clues
    n = "> 【変換器】"
    docx = "\n".join(
        ["<!-- src: a.docx | 段落1 -->", n + "隠し文字: 次の段落中の「旧題名」は隠し文字", "旧題名",
         "<!-- src: a.docx | 段落2 -->", "生きている冒頭" + "長" * 200,
         "<!-- src: a.docx | 段落3 -->", n + "白文字: 次の段落中の「白い見出し」は白文字", "# 白い見出し"]
        + [x for i in range(12) for x in (f"<!-- src: a.docx | 段落{10 + i} -->", f"# 章{i}")]
        + ["## 〔付随パーツ: word/header1.xml〕", "<!-- src: a.docx | ヘッダ -->", "# ヘッダの見出し"])
    got = index_clues.extract(Path("a.docx"), ".docx", docx)
    flat = [t for c in got for t in c["items"]]
    assert not any("旧題名" in t or "白い見出し" in t or "ヘッダ" in t for t in flat)
    assert got[0]["items"][0].endswith("…（切り詰め）") and len(got[0]["items"][0]) <= 130
    assert got[1]["label"] == "最上位見出し" and len(got[1]["items"]) == 8
    pptx = "\n".join([
        "## 〔スライド 1〕", n + "このスライドは非表示スライド(show=0)",
        n + "id=2: プレースホルダ; プレースホルダ=title:0", "非表示の題名", "",
        "## 〔スライド 2〕",
        n + "id=2: プレースホルダ; 文字色=FFFFFF; プレースホルダ=ctrTitle:0", "色地の題名", "",
        n + "id=3: プレースホルダ; スライド領域の外に完全にはみ出している; プレースホルダ=title:0",
        "画面外の題名", "",
        "## 〔スライドマスタ・レイアウトの文字〕",
        n + "id=2: プレースホルダ; プレースホルダ=title:0", "マスタの題名"])
    got = index_clues.extract(Path("a.pptx"), ".pptx", pptx)
    assert got == [{"label": "スライド題名（タイトル枠）",
                    "items": ["スライド2: 色地の題名（文字色FFFFFF）"]}]
    xlsx = "\n".join([
        "## 〔シート: 隠し〕", n + "状態=hidden; 使用範囲=A1", "- 行1: A1=隠しシートの値",
        "## 〔シート: 表紙〕", n + "状態=visible; 使用範囲=A1:A3",
        "- 行1 [非表示行]: A1=非表示行の値", "- 行2: A2=生きている表題",
        "<!-- embedded-xlsx part=x depth=1 -->", "## 〔シート: 埋め込み〕",
        "<!-- /embedded-xlsx -->"])
    got = index_clues.extract(Path("a.xlsx"), ".xlsx", xlsx)
    assert got[0]["items"] == ["隠し（状態=hidden）", "表紙"]
    assert "生きている表題" in got[1]["items"][0]
    assert not any("非表示行の値" in t or "隠しシートの値" in t
                   for c in got for t in c["items"])
    pdf = "\n".join([
        n + "文書情報 Title（次行に原文）", "> 架空の題名",
        n + "しおり 深さ1 行き先=ページ3（次行に原文）", "> 第1章",
        "## 〔ページ 1〕", "- y=1-2: [x=1-2 9pt 白文字] 白い冒頭",
        "- y=3-4: [x=1-2 12pt] 生きている冒頭 | [x=3-4 9pt] 第1版"])
    got = index_clues.extract(Path("a.pdf"), ".pdf", pdf)
    assert [c["items"] for c in got] == [["架空の題名"], ["第1章（ページ3）"],
                                         ["生きている冒頭 | 第1版"]]
    assert index_clues.extract(Path("a.png"), ".png", "転記") == []


def test_index_clues_in_index_and_incremental_reuse():
    import shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; src.mkdir()
        shutil.copy(SAMPLE / "requirements.docx", src / "名前が違う資料.docx")
        shutil.copy(SAMPLE / "loan-ledger.xlsx", src / "台帳.xlsx")
        (src / "壊れた.pdf").write_bytes(b"not a pdf")
        rc, _ = _convert(src, out); assert rc == 1
        index = (out / "_index.md").read_text(encoding="utf-8")
        assert "資料の手がかり（機械抽出。正本ではない）" in index
        assert "「社内備品貸出管理システム」" in index and "最上位見出し" in index
        assert "メモ（状態=hidden）" in index
        clues = index.split("資料の手がかり")[1].split("## 人間の判断待ち")[0]
        assert "壊れた.pdf" not in clues          # 失敗した資料からは抜かない
        rc, err = _convert(src, out)              # 増分再利用でも索引は組み直る
        assert rc == 1 and "再利用" in err
        assert (out / "_index.md").read_text(encoding="utf-8") == index


def test_small_fixes_png_copy_incremental_and_verify():
    import contextlib, io, json, shutil
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); src, out = d / "src", d / "out"; (src / "図").mkdir(parents=True)
        shutil.copy(SAMPLE / "flow.png", src / "図" / "流れ.png")
        rc, _ = _convert(src, out); assert rc == 0
        copy = out / "図" / "media" / "流れ.png" / "流れ.png"
        assert copy.read_bytes() == (src / "図" / "流れ.png").read_bytes()
        assert "元画像のコピー: media/流れ.png/流れ.png" in (out / "図" / "流れ.png.md").read_text(encoding="utf-8")
        pr = json.loads((out / "_image-priority.json").read_text(encoding="utf-8"))
        assert pr["images"][0]["path"] == "図/media/流れ.png/流れ.png"
        assert pr["summary"]["unique_targets"] == 1 and pr["summary"]["target_placement_references"] == 1
        def verify():
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                return vf.main(["--src", str(src), "--md", str(out)])
        assert verify() == 0
        copy.write_bytes(b"tampered")
        assert verify() == 1                      # コピー改変は検証で落ちる
        rc, err = _convert(src, out)              # 増分も所有出力の改変を検出して直す
        assert rc == 0 and "再利用" not in err and copy.read_bytes() == (src / "図" / "流れ.png").read_bytes()
        rc, err = _convert(src, out); assert rc == 0 and "再利用" in err
        (src / "図" / "流れ.png").unlink()
        (src / "図" / "流れ.png.transcript.md").write_text("残す転記\n", encoding="utf-8")
        rc, _ = _convert(src, out, "--allow-empty"); assert rc == 0 and not copy.exists()


def test_small_fixes_xlsx_white_on_color_and_double_representation():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    with tempfile.TemporaryDirectory() as d:
        d = Path(d); wb = Workbook(); ws = wb.active
        ws["A1"], ws["B1"], ws["A2"], ws["B2"] = "見出し", "白地の白", "甲", "乙"
        ws["A1"].font = Font(color="FFFFFFFF"); ws["A1"].fill = PatternFill("solid", fgColor="FF1F3864")
        ws["B1"].font = Font(color="FFFFFFFF")
        wb.save(d / "x.xlsx")
        md = xlsx_md.convert(d / "x.xlsx")
        assert "文字色FFFFFF（白文字。solid背景1F3864上）" in md
        assert "B1=白地の白 {文字色FFFFFF（白文字。背景が白なら見えない）}" in md
        assert md.index("同じセルの二つの表現") < md.index("- 行1:")
        assert "二重表現の2回目" in md and "両方数えると2倍" in md
        (d / "x.xlsx.md").write_text(md, encoding="utf-8")
        r = vf.check_one(d / "x.xlsx", d / "x.xlsx.md")
        assert r["missing"] == 0 and r["residue_chars"] == 0 and r["state_missing"] == 0, r


def test_small_fixes_image_counts_distinguish_placements_and_unique():
    md = _pptx()   # 同じ画像の再配置を含むサンプル
    mt = re.search(r"画像の件数: 配置(\d+)件／メディア参照(\d+)件／転記対象の一意バイト列(\d+)件", md)
    assert mt and int(mt.group(1)) > int(mt.group(3)), mt
    assert "出現回数を一意画像数と読まない" in md
    from forge import pdf_md
    pdf = pdf_md.convert(SAMPLE / "loan-guide.pdf")
    assert re.search(r"画像の件数: 配置\d+件／抽出できた一意バイト列0件／未抽出の配置\d+件", pdf)


def test_trial_report_counts_only_no_names_or_text():
    """匿名試用レポート: 名前・本文・パス・ハッシュ・エラー文面を仕込んでも出ない。"""
    import json
    import forge_trial
    secret = "極秘案件アルファ"
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        (d / "_convert-report.json").write_text(json.dumps({
            "recursive": True,
            "converted": [f"{secret}/要件定義書.docx", "台帳.xlsx", "図.png"],
            "skipped": [{"file": f"{secret}.doc", "reason": "未対応の形式（.doc。対応は .docx）"},
                        {"file": f"{secret}.zzzproj", "reason": "未対応の形式（.zzzproj）"},
                        {"file": "~$台帳.xlsx", "reason": "Office 一時ファイル（~$）"},
                        {"file": secret, "reason": f"知らない理由 {secret}"}],
            "failed": [{"file": f"{secret}.docx", "status": "tracked_changes",
                        "error": f"変更履歴 {secret}", "stale_output_present": True},
                       {"file": "壊れた.xlsx",
                        "error": f"Office ファイルとして開けません（zip でない）（{secret}）"},
                       {"file": "謎.pdf", "error": f"想定外 {secret}"}],
            "warnings": [{"file": "a.docx", "warning": f"同一内容（sha256 一致）: {secret}"}],
            "not_attempted": [secret]}, ensure_ascii=False), encoding="utf-8")
        (d / "_loss.json").write_text(json.dumps({
            f"{secret}.docx": {"comments": {"count": 3, "method": secret},
                               f"秘密項目{secret}": {"count": 9}},
            "b.xlsx": {"comments": {"count": 2}, "images": {"count": "多い"}}},
            ensure_ascii=False), encoding="utf-8")
        (d / "_fidelity.json").write_text(json.dumps([
            {"file": f"{secret}.docx", "kind": "docx", "fragments": 10, "matched": 9,
             "missing": 1, "missing_samples": [secret], "residue_chars": 0,
             "residue_sample": secret, "container_missing": 2, "source_hash_ok": False,
             "pdf": {"status": "skipped", "reason": secret}},
            {"file": "図.png", "status": "png_copy", "image_checks": 2, "image_missing": 1},
            {"file": secret, "status": f"知らない{secret}", "error": secret}],
            ensure_ascii=False), encoding="utf-8")
        (d / "_image-priority.json").write_text(json.dumps({
            "summary": {"documents": 3, "untranscribed": 5, "unique_targets": 6},
            "images": [{"document": secret, "alt_texts": [secret],
                        "sha16": "deadbeefdeadbeef", "path": f"media/{secret}.png"}]},
            ensure_ascii=False), encoding="utf-8")
        (d / "_convert-state.json").write_text(json.dumps({"documents": {
            f"{secret}.docx": {"fingerprint": {"source_sha256": "a" * 64, "tool": {
                "converter_version": "1.7", "code_sha256": "b" * 64,
                "packages": {"openpyxl": "3.1.5", "lxml": secret}}}}}}),
            encoding="utf-8")
        rep = forge_trial.build(d, convert_seconds=12.5)
        text = json.dumps(rep, ensure_ascii=False)
        for leak in (secret, "要件定義書", "台帳", "deadbeef", "a" * 64, "zzzproj",
                     "変更履歴", "想定外", "知らない"):
            assert leak not in text, leak
        c = rep["convert"]
        assert c["converted"] == 3 and c["converted_by_format"] == {"docx": 1, "png": 1, "xlsx": 1}
        assert c["skipped_by_reason"]["unsupported_format"] == 2
        assert c["skipped_by_extension"]["other"] == 1 and c["skipped_by_extension"]["doc"] == 1
        assert c["failed_by_kind"] == {"not_office_zip_or_corrupt": 1, "other": 1,
                                       "tracked_changes": 1}
        assert c["failed_with_stale_output"] == 1 and c["not_attempted"] == 1
        assert rep["loss"]["nonzero"]["comments"] == {"total": 5, "documents": 2}
        assert rep["loss"]["unknown_items"] == 1
        v = rep["verify"]
        assert v["by_format"]["docx"]["missing"] == 1
        assert v["by_format"]["docx"]["documents_with_defects"] == 1
        assert v["by_format"]["png"]["image_missing"] == 1
        assert v["source_hash_mismatch"] == 1 and v["problems_by_status"]["other"] == 1
        assert rep["images"]["untranscribed"] == 5 and rep["seconds"]["convert"] == 12.5
        assert rep["environment"]["converter_versions_in_output"] == {"1.7": 1}
        assert rep["environment"]["packages"] == {"openpyxl": ["3.1.5"]}
        assert forge_trial.main(["--md", str(d), "--out", str(d / "r.json")]) == 0
        assert forge_trial.main(["--md", str(d / "無い")]) == 2


if __name__ == "__main__":
    fns = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    for fn in fns:
        fn()
        print("ok", fn.__name__)
    print(f"{len(fns)} passed")
