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


if __name__ == "__main__":
    fns = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    for fn in fns:
        fn()
        print("ok", fn.__name__)
    print(f"{len(fns)} passed")
