#!/usr/bin/env python3
"""読みガイドの雛形生成と図形id引用の検証（ガイド本文はエージェントが書く。docs/reading-guide.md）。

入口は context-forge guide（tools/context_forge.py）。このスクリプトの直接実行も同じ。
  python3 tools/forge_guide.py template [--src sample] [--md md] [--no-recursive] [--force]
  python3 tools/forge_guide.py verify md/<相対パス>.pptx.guide.md [--canonical md/<相対パス>.pptx.md]

template は変換器と同じ範囲（tools/forge_tree.py。既定でサブフォルダまで再帰）の pptx に、
正本MDと同じフォルダへ雛形を置く。既にあるガイドは上書きしない（エージェントの記入を
消さないため。--force のときだけ）。1件の失敗で残りを落とさない。
終了コード: 0=成功（verify は引用が壊れていない） / 1=失敗・引用の不備 / 2=使い方・入力の誤り。
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import forge_tree  # noqa: E402
from forge import pptx_guide  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def main(argv=None, prog=None) -> int:
    ap = argparse.ArgumentParser(prog=prog, description="読みガイドの雛形生成と図形id引用の検証")
    sub = ap.add_subparsers(dest="cmd", required=True)
    t = sub.add_parser("template", help="pptx ごとのガイド雛形（既存は上書きしない）")
    t.add_argument("--src", type=Path, default=ROOT / "sample", help="pptx ファイルかフォルダ")
    t.add_argument("--md", type=Path, default=ROOT / "md", help="変換結果のフォルダ")
    t.add_argument("--no-recursive", action="store_true", help="直下のみ（変換時と同じ指定にすること）")
    t.add_argument("--force", action="store_true", help="既にあるガイドも上書きする")
    v = sub.add_parser("verify", help="ガイドの図形id引用が正本に実在するかを見る")
    v.add_argument("guide", type=Path)
    v.add_argument("--canonical", type=Path, help="既定はガイド名から .guide を除いた正本MD")
    a = ap.parse_args(argv)
    if a.cmd == "template":
        if not a.src.exists():
            print(f"エラー: 入力がありません: {a.src}", file=sys.stderr)
            return 2
        entries = forge_tree.scan(a.src, a.md, recursive=not a.no_recursive)
        pptxs = [e for e in entries if e.kind == "supported" and e.ext == ".pptx"]
        others = [e.rel for e in entries if e.kind == "supported" and e.ext != ".pptx"]
        if others:
            print(f"pptx 以外 {len(others)}件はガイド対象外: " + ", ".join(others))
        forge_tree.print_skipped(entries)
        rc = 0
        for e in pptxs:
            dest = a.md / (e.rel + ".guide.md")
            if dest.exists() and not a.force:
                print(f"{dest}: 既にあるためスキップ（上書きは --force）")
                continue
            try:
                text = pptx_guide.template(e.path, dest.parent)
            except Exception as ex:   # 壊れた資料1件で残りを落とさない
                print(f"失敗: {e.rel}: {type(ex).__name__}: {ex}", file=sys.stderr)
                rc = 1
                continue
            dest.parent.mkdir(parents=True, exist_ok=True)
            with open(dest, "w", encoding="utf-8", newline="\n") as f:   # WindowsでもLF
                f.write(text)
            print(f"{e.rel} -> {dest}")
        if not pptxs:
            print("対象の pptx がありません。")
        return rc
    can = a.canonical or a.guide.with_name(a.guide.name.replace(".guide.md", ".md"))
    for p in (a.guide, can):
        if not p.exists():
            print(f"エラー: ファイルがありません: {p}", file=sys.stderr)
            return 2
    res = pptx_guide.verify(a.guide.read_text(encoding="utf-8"), can.read_text(encoding="utf-8"))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    print("資料の版（source_version）・引用の実在・引用漏れ・別スライドの引用・エージェント欄のHTMLコメント・欄とスライドの1対1・機械的部分のハッシュだけを見ている。"
          "解釈の正しさは測れていない。")
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
