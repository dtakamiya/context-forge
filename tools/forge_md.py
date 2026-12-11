#!/usr/bin/env python3
"""忠実MD化: docx / xlsx / pptx / 画像転記 -> md/ 配下に資料1つ=MD1つ。

使い方: python3 tools/forge_md.py [--src sample] [--out md] [--no-images]
  スライド画像化は既定で行う（pptx を soffice+pdftoppm で PNG 化。コマンドが無ければ MD に未生成と理由を明記して続行）。
  --no-images  画像化をしない（--images は互換のため受け付けるが既定と同じ）
  pptx 内の画像（p:pic）は <out>/media/<資料名>/ に抽出する（同じバイト列は1ファイル）
喪失レポート: <out>/_loss.json と標準出力の要約（forge/loss.py。MD本文には入れない）
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from forge import docx_md, loss, pptx_md, xlsx_md  # noqa: E402
from forge.markup import front_matter, note, src  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CONVERTERS = {".xlsx": xlsx_md.convert}


def convert_image(path: Path, transcript: Path) -> str:
    """画像は既存方式（エージェント視覚読み取りの転記）を入力に受ける。転記は解釈を含みうる。"""
    out = front_matter(path, "image")
    if transcript.exists():
        out.append(note("以下はエージェントによる視覚読み取りの転記であり、機械抽出ではない。"
                        "忠実度の機械検証の対象外（独立した抽出経路が無い）。"))
        out.append(src(path.name, f"転記ファイル {transcript.name}"))
        out.append(transcript.read_text(encoding="utf-8").rstrip())
    else:
        out.append(note("転記ファイルが無いため未変換。画像を視覚読み取りして転記ファイルを作ること。"))
    return "\n".join(out) + "\n"


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", type=Path, default=ROOT / "sample")
    ap.add_argument("--out", type=Path, default=ROOT / "md")
    ap.add_argument("--images", action="store_true", help="互換用（既定で画像化する）")
    ap.add_argument("--no-images", action="store_true", help="スライド画像化をしない")
    ap.add_argument("--transcript", type=Path,
                    default=ROOT / "legacy/structured-prototype/work/image-transcript.md")
    args = ap.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    n = 0
    losses = {}
    for p in sorted(args.src.iterdir()):
        if p.name.startswith("."):  # AppleDouble (._*) など隠しファイルは対象外
            continue
        ext = p.suffix.lower()
        stats = None
        if ext == ".docx":
            text, stats = docx_md.convert_with_stats(p)
        elif ext in CONVERTERS:
            text = CONVERTERS[ext](p)
        elif ext == ".pptx":
            text, stats = pptx_md.convert_with_stats(
                p, None if args.no_images else args.out / pptx_md.IMG_REL_DIR, args.out / "media" / p.name)
        elif ext == ".png":
            text = convert_image(p, args.transcript)
        else:
            continue
        dest = args.out / (p.name + ".md")
        dest.write_text(text, encoding="utf-8")
        print(f"{p.name} -> {dest}")
        n += 1
        items = loss.report(p, stats)
        if items is not None:
            losses[p.name] = items
    print(f"{n} files")
    (args.out / "_loss.json").write_text(json.dumps(losses, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"喪失レポート（数えた範囲。0 は『数えた範囲では無い』の意味）-> {args.out / '_loss.json'}")
    for name, items in losses.items():
        print("  " + loss.summary_line(name, items))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
