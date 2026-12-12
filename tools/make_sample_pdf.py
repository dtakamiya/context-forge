#!/usr/bin/env python3
"""意地悪 pdf（描画行・表っぽい配置・多段・注釈等）を手組みで作る -> sample/loan-guide.pdf

生成ライブラリ（reportlab 等）を実行時依存にしないため、PDF のオブジェクトと
xref を標準ライブラリだけで組み立てる。日本語は Type0（Identity-H）＋ ToUnicode で、
CID = Unicode コードポイントという合成の対応付け。フォントは埋め込んでいない
（BaseFont は HeiseiKakuGo-W5 と名乗るが CID が Adobe-Japan1 の実 CID ではないため、
ビューアでの見た目は保証しない。抽出の検証用）。実物の Word/Excel/PowerPoint 由来
PDF との差（フォント埋め込み・サブセット・タグ・生成器の癖）は
docs/pdf-validation-2026-12-12.md に記録する。

仕込み（内容は完全な架空）:
- 3ページ、ヘッダー・フッター・ページ番号、見出し（大きな文字）
- 罫線つきの表っぽい配置（セル構造は PDF に無い）、多段組み（行ごとに混ざる）
- 白文字・不可視（Tr 3）・回転文字・縦書き、画像（Flate RGB）＋ベクタ矢印
- しおり2件、注釈（付箋・リンク）、フォームフィールド、文書情報
テスト用に、テキスト層なし（スキャン相当）・ToUnicode なし・単純な1ページも作れる。
暗号化はテスト側で pypdf（実行時依存）を使って掛ける。
"""
from __future__ import annotations

import zlib
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "sample" / "loan-guide.pdf"


def _s(text: str) -> bytes:
    """PDF 文字列（UTF-16BE、括弧・バックスラッシュをエスケープ）。"""
    raw = b"\xfe\xff" + text.encode("utf-16-be")
    return b"(" + raw.replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)") + b")"


class PdfBuilder:
    def __init__(self):
        self.objs = {}          # id -> bytes
        self.used = set()       # ToUnicode に載せる文字

    def reserve(self) -> int:
        i = len(self.objs) + 1
        self.objs[i] = b""
        return i

    def set(self, i: int, body: bytes) -> int:
        self.objs[i] = body
        return i

    def add(self, body: bytes) -> int:
        return self.set(self.reserve(), body)

    def stream(self, i: int, attrs: bytes, data: bytes, compress: bool = True) -> int:
        if compress:
            data = zlib.compress(data)
            attrs += b" /Filter /FlateDecode"
        return self.set(i, b"<< " + attrs + b" /Length " + str(len(data)).encode()
                        + b" >>\nstream\n" + data + b"\nendstream")

    def jp(self, text: str) -> bytes:
        """Identity-H の16進文字列。CID = コードポイント（BMP のみ）。"""
        self.used.update(text)
        return b"<" + "".join(f"{ord(c):04X}" for c in text).encode() + b">"

    def text(self, x, y, size, text, font=b"F1", color=b"0 g", extra=b"0 Tr", matrix=None) -> bytes:
        m = matrix or f"1 0 0 1 {x} {y}".encode()
        shown = self.jp(text) if font != b"F2" else b"(" + text.encode("latin-1") + b")"
        return (b"BT /" + font + b" " + str(size).encode() + b" Tf " + color + b" " + extra
                + b" " + m + b" Tm " + shown + b" Tj ET\n")

    def fonts(self, to_unicode: bool = True) -> dict:
        """{名前: オブジェクトid}。内容を作った後（used が揃ってから）に呼ぶ。"""
        ids = {}
        tu = b""
        if to_unicode:
            chars = sorted(self.used)
            rows = [f"<{ord(c):04X}> <{ord(c):04X}>" for c in chars]
            blocks = []
            for i in range(0, len(rows), 100):
                part = rows[i:i + 100]
                blocks.append(f"{len(part)} beginbfchar\n" + "\n".join(part) + "\nendbfchar")
            cmap = ("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n"
                    "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
                    "/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n"
                    "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n"
                    + "\n".join(blocks) + "\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n")
            tu = b" /ToUnicode " + str(self.stream(self.reserve(), b"", cmap.encode())).encode() + b" 0 R"
        for name, enc in ((b"F1", b"Identity-H"), (b"F3", b"Identity-V")):
            desc = self.add(b"<< /Type /FontDescriptor /FontName /HeiseiKakuGo-W5 /Flags 4 "
                            b"/FontBBox [0 -200 1000 900] /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >>")
            cid = self.add(b"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /HeiseiKakuGo-W5 "
                           b"/CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 5 >> "
                           b"/FontDescriptor " + str(desc).encode() + b" 0 R /DW 1000 /DW2 [880 -1000] >>")
            ids[name] = self.add(b"<< /Type /Font /Subtype /Type0 /BaseFont /HeiseiKakuGo-W5 /Encoding /"
                                 + enc + b" /DescendantFonts [" + str(cid).encode() + b" 0 R]" + tu + b" >>")
        ids[b"F2"] = self.add(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica "
                              b"/Encoding /WinAnsiEncoding >>")
        return ids

    def write(self, path, root: int, info: int = None) -> Path:
        out = bytearray(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n")
        offsets = {}
        for i in sorted(self.objs):
            offsets[i] = len(out)
            out += f"{i} 0 obj\n".encode() + self.objs[i] + b"\nendobj\n"
        xref = len(out)
        n = max(self.objs) + 1
        out += f"xref\n0 {n}\n".encode() + b"0000000000 65535 f \n"
        for i in range(1, n):
            out += f"{offsets[i]:010d} 00000 n \n".encode()
        trailer = f"<< /Size {n} /Root {root} 0 R".encode()
        if info:
            trailer += f" /Info {info} 0 R".encode()
        out += b"trailer\n" + trailer + b" >>\nstartxref\n" + str(xref).encode() + b"\n%%EOF\n"
        Path(path).write_bytes(bytes(out))
        return Path(path)


def _image(b: PdfBuilder, w=120, h=60) -> int:
    """図っぽい RGB 画像（箱と矢印風の帯。文字は画素に無い）。"""
    px = bytearray()
    for y in range(h):
        for x in range(w):
            if 10 <= y < 50 and (10 <= x < 45 or 75 <= x < 110):
                px += bytes((220, 235, 250))
            elif 27 <= y < 33 and 45 <= x < 75:
                px += bytes((40, 40, 40))
            else:
                px += bytes((255, 255, 255))
    return b.stream(b.reserve(), f"/Type /XObject /Subtype /Image /Width {w} /Height {h} "
                    "/ColorSpace /DeviceRGB /BitsPerComponent 8".encode(), bytes(px))


def _finish(b: PdfBuilder, path, page_ops, annots=None, extra_root=b"", info=None,
            sizes=None, image=None, to_unicode=True):
    """page_ops: ページごとのコンテンツ bytes。annots: {ページ番号(0始まり): [id]}。"""
    fonts = b.fonts(to_unicode=to_unicode)
    font_dict = b"<< " + b" ".join(b"/" + k + b" " + str(v).encode() + b" 0 R"
                                   for k, v in sorted(fonts.items())) + b" >>"
    pages_id = b.reserve()
    page_ids = []
    for i, ops in enumerate(page_ops):
        w, h = (sizes or [(595, 842)] * len(page_ops))[i]
        content = b.stream(b.reserve(), b"", ops)
        res = b"<< /Font " + font_dict
        if image:
            res += b" /XObject << /Im1 " + str(image).encode() + b" 0 R >>"
        res += b" >>"
        body = (f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {w} {h}] ".encode()
                + b"/Resources " + res + f" /Contents {content} 0 R".encode())
        ann = (annots or {}).get(i, [])
        if ann:
            body += b" /Annots [" + b" ".join(str(a).encode() + b" 0 R" for a in ann) + b"]"
        page_ids.append(b.add(body + b" >>"))
    b.set(pages_id, b"<< /Type /Pages /Kids [" + b" ".join(str(i).encode() + b" 0 R" for i in page_ids)
          + f"] /Count {len(page_ids)} >>".encode())
    root = b.add(b"<< /Type /Catalog /Pages " + str(pages_id).encode() + b" 0 R" + extra_root + b" >>")
    return b.write(path, root, info), page_ids, pages_id, root


def make_sample(path=OUT) -> Path:
    b = PdfBuilder()
    img = _image(b)
    note_id = b.reserve()
    link_id = b.reserve()
    field_id = b.reserve()
    p1 = b"".join([
        b.text(60, 800, 9, "社内備品貸出ガイド（架空）"),
        b.text(500, 800, 9, "第0.9版"),
        b.text(60, 750, 20, "1. 貸出の手順"),
        b.text(60, 710, 12, "申請者は備品を検索し、貸出申請を登録する。"),
        b.text(60, 690, 12, "50,000円以上の備品は部門長の承認が要る。"),
        b.text(60, 670, 12, "承認閾値はdocx側の記述と食い違うことがある（直さない）。"),
        # 表っぽい配置（罫線＋文字。セル構造は無い）
        b"0.5 w 60 600 420 60 re S 60 640 m 480 640 l S 60 620 m 480 620 l S "
        b"180 600 m 180 660 l S 300 600 m 300 660 l S\n",
        b.text(70, 643, 12, "区分"), b.text(190, 643, 12, "期間"), b.text(310, 643, 12, "上限"),
        b.text(70, 623, 12, "通常貸出"), b.text(190, 623, 12, "14日"), b.text(310, 623, 12, "3点"),
        b.text(70, 603, 12, "長期貸出"), b.text(190, 603, 12, "30日"), b.text(310, 603, 12, "5点"),
        b.text(60, 560, 12, "【白文字】返却期限の例外あり", color=b"1 g"),
        b.text(60, 540, 12, "【不可視】旧版の閾値は100,000円", extra=b"3 Tr"),
        b"q 240 0 0 120 60 380 cm /Im1 Do Q\n",
        b.text(60, 360, 10, "図1 申請から承認への流れ（画像内の文字は転記工程）"),
        b.text(60, 40, 9, "株式会社サンプルワークス 総務部"),
        b.text(290, 40, 9, "1"),
    ])
    p2 = b"".join([
        b.text(60, 800, 9, "社内備品貸出ガイド（架空）"),
        b.text(60, 750, 20, "2. 多段組みの例"),
        # 2段組み: 同じ高さに左右の行が並ぶ（幾何の読み順では行ごとに混ざる）
        b.text(60, 710, 12, "左段の一行目。"), b.text(320, 710, 12, "右段の一行目。"),
        b.text(60, 690, 12, "左段の二行目。"), b.text(320, 690, 12, "右段の二行目。"),
        b.text(60, 640, 12, "回転した注記", matrix=b"0 1 -1 0 80 500"),
        b.text(540, 700, 12, "縦書きの注記", font=b"F3"),
        b.text(60, 600, 12, "ベクタの矢印は文字ではない:"),
        b"1 w 60 560 m 240 560 l S 240 560 m 225 552 l S 240 560 m 225 568 l S\n",
        b.text(60, 40, 9, "株式会社サンプルワークス 総務部"),
        b.text(290, 40, 9, "2"),
    ])
    p3 = b"".join([
        b.text(60, 750, 20, "3. 申請欄"),
        b.text(60, 710, 12, "申請者名はフォームフィールドに入っている。"),
        b.text(290, 40, 9, "3"),
    ])
    info = b.add(b"<< /Title " + _s("社内備品貸出ガイド（架空）") + b" /Author " + _s("架空 太郎")
                 + b" /Creator (context-forge make_sample_pdf) /Producer (hand-built) "
                   b"/CreationDate (D:20261212090000+09'00') >>")
    outlines = b.reserve()
    out1, out2 = b.reserve(), b.reserve()
    acro = b.add(b"<< /Fields [" + str(field_id).encode() + b" 0 R] >>")
    path, page_ids, _, root = _finish(
        b, path, [p1, p2, p3], annots={0: [note_id, link_id], 2: [field_id]}, image=img, info=info,
        extra_root=b" /Outlines " + str(outlines).encode() + b" 0 R /AcroForm " + str(acro).encode() + b" 0 R")
    # ページ id が決まってから注釈・しおりの中身を入れて書き直す
    b.set(note_id, b"<< /Type /Annot /Subtype /Text /Rect [500 700 520 720] /Contents "
          + _s("閾値は未確定。部門長に確認すること。") + b" /T " + _s("架空 太郎") + b" /Open true >>")
    b.set(link_id, b"<< /Type /Annot /Subtype /Link /Rect [60 665 300 685] /Border [0 0 0] "
                   b"/A << /S /URI /URI (https://example.invalid/loan) >> >>")
    b.set(field_id, b"<< /Type /Annot /Subtype /Widget /Rect [60 660 260 685] /FT /Tx /T "
          + _s("申請者名") + b" /V " + _s("架空 花子") + b" /P " + str(page_ids[2]).encode() + b" 0 R >>")
    b.set(outlines, f"<< /Type /Outlines /First {out1} 0 R /Last {out2} 0 R /Count 2 >>".encode())
    b.set(out1, b"<< /Title " + _s("1. 貸出の手順") + f" /Parent {outlines} 0 R /Next {out2} 0 R "
          f"/Dest [{page_ids[0]} 0 R /XYZ 0 842 null] >>".encode())
    b.set(out2, b"<< /Title " + _s("2. 多段組みの例") + f" /Parent {outlines} 0 R /Prev {out1} 0 R "
          f"/Dest [{page_ids[1]} 0 R /XYZ 0 842 null] >>".encode())
    return b.write(path, root, info)


def make_scan(path) -> Path:
    """テキスト層なし（全面画像1ページ。スキャン相当）。"""
    b = PdfBuilder()
    img = _image(b, 240, 320)
    return _finish(b, path, [b"q 595 0 0 842 0 0 cm /Im1 Do Q\n"], image=img)[0]


def make_simple(path, text="架空の本文。", to_unicode=True) -> Path:
    b = PdfBuilder()
    return _finish(b, path, [b.text(60, 750, 12, text)], to_unicode=to_unicode)[0]


if __name__ == "__main__":
    print(make_sample())
