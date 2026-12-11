#!/usr/bin/env python3
"""意地悪docx（自動採番・コメントのアンカー・フィールド）を手組みXMLで作る -> sample/numbering.docx

仕込み（内容は完全な架空）:
- 見出しの多段採番: スタイル側 numPr。見出し1は ilvl を持たず abstractNum の pStyle でレベルに紐付く
- スタイル継承: 「架空リスト」は basedOn「架空リスト基底」の numPr を継承
- 直接 numPr が ilvl だけ持つ（numId はスタイルから）/ numId=0 でスタイルの採番を解除
- 同じ抽象定義を共有する num（カウンタを引き継ぐ）と startOverride による振り直し
- lvlRestart=0（上位が進んでもリセットしない）、書式: decimal / aiueoFullWidth / decimalEnclosedCircle
- 記号箇条書き（Symbol フォントの私用領域文字と「・」）、未対応書式（ganada）
- 表セル内の採番段落、コメント（段落・表セル・空段落にアンカー、アンカー無し1件）
- 結果テキストのあるフィールドと、結果の無いフィールド
"""
from __future__ import annotations

import zipfile
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "sample" / "numbering.docx"
NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
</Relationships>"""


def _style(sid, name, num=None, ilvl=None, based=None, outline=None):
    numpr = ""
    if num is not None:
        numpr = "<w:numPr>" + (f'<w:ilvl w:val="{ilvl}"/>' if ilvl is not None else "") + f'<w:numId w:val="{num}"/></w:numPr>'
    ol = f'<w:outlineLvl w:val="{outline}"/>' if outline is not None else ""
    b = f'<w:basedOn w:val="{based}"/>' if based else ""
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/>{b}'
            f"<w:pPr>{numpr}{ol}</w:pPr></w:style>")


STYLES = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}>'
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="Noto Sans CJK JP"/></w:rPr></w:rPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
          + _style("Heading1", "heading 1", num=1, outline=0)
          + _style("Heading2", "heading 2", num=1, ilvl=1, outline=1)
          + _style("ListBase", "架空リスト基底", num=2)
          + _style("MyList", "架空リスト", based="ListBase")
          + "</w:styles>")


def _lvl(ilvl, fmt, text, start=1, restart=None, pstyle=None, font=None):
    rs = f'<w:lvlRestart w:val="{restart}"/>' if restart is not None else ""
    ps = f'<w:pStyle w:val="{pstyle}"/>' if pstyle else ""
    rpr = f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:hint="default"/></w:rPr>' if font else ""
    return (f'<w:lvl w:ilvl="{ilvl}"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/>{rs}{ps}'
            f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="{420 * (ilvl + 1)}" w:hanging="420"/></w:pPr>{rpr}</w:lvl>')


NUMBERING = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering {NS}>'
             '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
             + _lvl(0, "decimal", "%1.", pstyle="Heading1") + _lvl(1, "decimal", "%1.%2", pstyle="Heading2")
             + "</w:abstractNum>"
             '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>'
             + _lvl(0, "decimal", "(%1)") + _lvl(1, "aiueoFullWidth", "%2", restart=0)
             + _lvl(2, "decimalEnclosedCircle", "%3")
             + "</w:abstractNum>"
             '<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="hybridMultilevel"/>'
             + _lvl(0, "bullet", "", font="Wingdings") + _lvl(1, "bullet", "・")
             + "</w:abstractNum>"
             '<w:abstractNum w:abstractNumId="3"><w:multiLevelType w:val="singleLevel"/>'
             + _lvl(0, "ganada", "%1.")
             + "</w:abstractNum>"
             '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
             '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
             '<w:num w:numId="3"><w:abstractNumId w:val="1"/>'
             '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>'
             '<w:num w:numId="4"><w:abstractNumId w:val="2"/></w:num>'
             '<w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>'
             "</w:numbering>")


def _r(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def _p(text, style=None, num=None, ilvl=None, inner=""):
    ppr = f'<w:pStyle w:val="{style}"/>' if style else ""
    if num is not None or ilvl is not None:
        ppr += ("<w:numPr>" + (f'<w:ilvl w:val="{ilvl}"/>' if ilvl is not None else "")
                + (f'<w:numId w:val="{num}"/>' if num is not None else "") + "</w:numPr>")
    return f"<w:p><w:pPr>{ppr}</w:pPr>{_r(text) if text else ''}{inner}</w:p>"


def _cref(cid):
    return f'<w:r><w:commentReference w:id="{cid}"/></w:r>'


def _tc(paras):
    return f'<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{paras}</w:tc>'


BODY = "".join([
    _p("架空備品貸出 規程（採番サンプル）"),
    _p("概要", "Heading1"),                                  # 1.
    _p("目的", "Heading2"),                                  # 1.1
    _p("範囲", "Heading2"),                                  # 1.2
    _p("申請者が架空備品を申請する", "MyList"),              # (1)   スタイル継承
    _p("部門長が承認する", "MyList", ilvl=1),                 # ア    ilvl だけ直接指定
    _p("総務が確認する", "MyList", ilvl=1),                   # イ
    _p("申請者が返却する", "MyList"),                        # (2)
    _p("総務が返却を記録する", "MyList", ilvl=1),             # ウ    lvlRestart=0 でリセットしない
    _p("この段落は番号なし（numId=0 でスタイルの採番を解除）", "MyList", num=0),
    _p("業務ルール", "Heading1"),                            # 2.
    _p("貸出ルール", "Heading2"),                            # 2.1   上位が進んだのでリセット
    _p("貸出は1回5点まで", num=3, ilvl=0),                   # (1)   startOverride で振り直し
    _p("例外は部門長の承認で10点まで", num=3, ilvl=2),         # ①
    _p("延長は1回まで", num=2, ilvl=0),                      # (2)   同じ抽象定義のカウンタを引き継ぐ
    _p("備品は丁寧に扱う", num=4, ilvl=0),                   # 記号（Wingdings）
    _p("破損時は総務へ連絡する", num=4, ilvl=1),             # 記号（・）
    _p("架空の未対応書式の段落", num=5, ilvl=0),             # ganada: 未対応
    '<w:p><w:commentRangeStart w:id="1"/>' + _r("閾値は5万円とする") + '<w:commentRangeEnd w:id="1"/>'
    + _cref(1) + "</w:p>",
    '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>'
    '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
    "<w:tr>" + _tc(_p("項目") ) + _tc(_p("内容")) + "</w:tr>"
    "<w:tr>" + _tc(_p("手順")) + _tc(_p("申請", num=2, ilvl=0) + _p("承認", num=2, ilvl=0, inner=_cref(2))) + "</w:tr>"
    "</w:tbl>",
    _p("", inner=_cref(3)),                                  # 空段落にアンカー
    _p("参照先: ", inner='<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
       '<w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r>'
       '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + _r("第2章")
       + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'),
    _p("結果の無いフィールド: ", inner='<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
       '<w:r><w:instrText xml:space="preserve"> SEQ 図 \\* ARABIC </w:instrText></w:r>'
       '<w:r><w:fldChar w:fldCharType="end"/></w:r>'),
])

DOCUMENT = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{BODY}'
            '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
            "</w:body></w:document>")


def _comment(cid, author, text):
    return (f'<w:comment w:id="{cid}" w:author="{author}" w:date="2026-11-20T10:00:00Z" w:initials="架">'
            f"{_p(text)}</w:comment>")


COMMENTS = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {NS}>'
            + _comment(1, "架空太郎", "5万円は暫定。経理と要確認")
            + _comment(2, "架空花子", "承認者は部門長で確定か")
            + _comment(3, "架空太郎", "空段落に付いたコメント")
            + _comment(4, "架空次郎", "どこにも参照されないコメント")
            + "</w:comments>")


def main():
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in (("[Content_Types].xml", CONTENT_TYPES), ("_rels/.rels", RELS),
                           ("word/_rels/document.xml.rels", DOC_RELS), ("word/document.xml", DOCUMENT),
                           ("word/styles.xml", STYLES), ("word/numbering.xml", NUMBERING),
                           ("word/comments.xml", COMMENTS)):
            info = zipfile.ZipInfo(name, date_time=(2026, 12, 11, 0, 0, 0))   # 再生成でバイト列が変わらないよう固定
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data.encode("utf-8"))
    print(OUT)


if __name__ == "__main__":
    main()
