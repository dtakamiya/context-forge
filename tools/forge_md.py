#!/usr/bin/env python3
"""忠実MD化: docx / xlsx / pptx / 画像転記 -> md/ 配下に資料1つ=MD1つ。

使い方: python3 tools/forge_md.py [--src sample] [--out md] [--images]
  --images  pptx を soffice+pdftoppm でスライド画像化（無ければ MD に未生成と明記）
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from forge import docx_md, pptx_md, xlsx_md  # noqa: E402
from forge.markup import front_matter, note, src  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CONVERTERS = {".docx": docx_md.convert, ".xlsx": xlsx_md.convert}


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
    ap.add_argument("--images", action="store_true")
    ap.add_argument("--transcript", type=Path,
                    default=ROOT / "legacy/structured-prototype/work/image-transcript.md")
    args = ap.parse_args()
    args.out.mkdir(parents=True, exist_ok=True)
    n = 0
    for p in sorted(args.src.iterdir()):
        ext = p.suffix.lower()
        if ext in CONVERTERS:
            text = CONVERTERS[ext](p)
        elif ext == ".pptx":
            text = pptx_md.convert(p, args.out / "slide-images" if args.images else None)
        elif ext == ".png":
            text = convert_image(p, args.transcript)
        else:
            continue
        dest = args.out / (p.name + ".md")
        dest.write_text(text, encoding="utf-8")
        print(f"{p.name} -> {dest}")
        n += 1
    print(f"{n} files")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
