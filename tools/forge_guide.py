#!/usr/bin/env python3
"""読みガイドの雛形生成と図形id引用の検証（ガイド本文はエージェントが書く。docs/reading-guide.md）。

  python3 tools/forge_guide.py template [--src sample] [--md md] [--force]
  python3 tools/forge_guide.py verify md/<資料名>.pptx.guide.md [--canonical md/<資料名>.pptx.md]

template は既にあるガイドを上書きしない（エージェントの記入を消さないため。--force のときだけ）。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from forge import pptx_guide  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def main() -> int:
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    t = sub.add_parser("template")
    t.add_argument("--src", type=Path, default=ROOT / "sample", help="pptx ファイルかディレクトリ")
    t.add_argument("--md", type=Path, default=ROOT / "md")
    t.add_argument("--force", action="store_true", help="既にあるガイドも上書きする")
    v = sub.add_parser("verify")
    v.add_argument("guide", type=Path)
    v.add_argument("--canonical", type=Path, help="既定はガイド名から .guide を除いた正本MD")
    a = ap.parse_args()
    if a.cmd == "template":
        files = [a.src] if a.src.is_file() else sorted(
            p for p in a.src.iterdir() if p.suffix.lower() == ".pptx" and not p.name.startswith("."))
        a.md.mkdir(parents=True, exist_ok=True)
        for p in files:
            dest = a.md / pptx_guide.guide_name(p.name)
            if dest.exists() and not a.force:
                print(f"{dest}: 既にあるためスキップ（上書きは --force）")
                continue
            dest.write_text(pptx_guide.template(p, a.md), encoding="utf-8")
            print(f"{p.name} -> {dest}")
        return 0
    can = a.canonical or a.guide.with_name(a.guide.name.replace(".guide.md", ".md"))
    res = pptx_guide.verify(a.guide.read_text(encoding="utf-8"), can.read_text(encoding="utf-8"))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    print("引用の実在と引用漏れだけを見ている。解釈の正しさは測れていない。")
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
