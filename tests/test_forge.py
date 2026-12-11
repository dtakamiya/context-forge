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
    assert "矢尻は始点側のみ" in md                          # 向きが逆のコネクタ
    assert "位置上の近接。接続ではない" in md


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
    fake = [Path("/abs/elsewhere/flow-deck-%d.png" % i) for i in range(1, 6)]
    orig = pptx_md.render_images
    pptx_md.render_images = lambda pptx, outdir: (fake, "")
    try:
        md = pptx_md.convert(SAMPLE / "flow-deck.pptx", Path("/abs/elsewhere"))
    finally:
        pptx_md.render_images = orig
    assert "/abs/elsewhere" not in md and "/tmp" not in md
    assert "5枚を slide-images/ に生成" in md
    assert "スライド画像: slide-images/flow-deck-1.png" in md
    assert "スライド画像: slide-images/flow-deck-5.png" in md


def test_xlsx_quirks():
    md = xlsx_md.convert(SAMPLE / "loan-ledger.xlsx")
    assert "[非表示行]" in md and "状態=hidden" in md          # 非表示行・シート
    assert "コメント(架空太郎): 14日は暫定値" in md
    assert "背景FFFF00" in md and "約10" in md and "7日" in md  # 色・型混在
    assert "数式 =SUM(D4:D4)" in md and "元値=46328" in md
    assert "承認 \\| 部門長" in md and "<br>返却日は未定" in md
    xl = xlsx_md.convert(SAMPLE / "requirements.xlsx")
    assert "非表示列" in xl and "B11(B11:B17結合)" in xl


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
    assert 'bullet="\\u30fb" numId=4 ilvl=1 @L1 -->\n- 破損時は総務へ連絡する' in md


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
    assert names == [NUM_DOCX.name + ".md"]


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
    assert p["connectors_unconnected"]["count"] == 1 and p["connectors_half_connected"]["count"] == 0
    assert p["connectors_connected"]["count"] == 11
    x = loss.report(SAMPLE / "requirements.xlsx")
    assert x["empty_filled_cells"]["count"] == 8 and x["print_titles"]["count"] == 1
    assert loss.summary_line("loan-ledger.xlsx", loss.report(SAMPLE / "loan-ledger.xlsx")).endswith("喪失なし")


if __name__ == "__main__":
    fns = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    for fn in fns:
        fn()
        print("ok", fn.__name__)
    print(f"{len(fns)} passed")
