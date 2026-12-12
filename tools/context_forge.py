#!/usr/bin/env python3
"""context-forge の統一入口。

  context-forge convert [--src 資料フォルダ] [--out 出力]   忠実MD化＋喪失レポート
  context-forge verify  [--src 資料フォルダ] [--md 出力]    欠落・余分の独立検証（--pdf で描画照合）
  context-forge guide template / guide verify               読みガイド雛形と引用検証
  context-forge trial-report --md 出力                      件数と種別だけの匿名試用レポート

各コマンドの実体は tools/forge_md.py / verify_fidelity.py / forge_guide.py で、
直接実行も今までどおり使える（このファイルは振り分けだけ。仕様の正本は各スクリプト）。
終了コードは全コマンド共通: 0=成功 / 1=失敗・不備あり（残りは処理済み） / 2=使い方・入力の誤り。
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

USAGE = """使い方: context-forge <convert|verify|guide|trial-report> [オプション]

  convert   業務資料（docx/xlsx/pptx/pdf/png）を資料のまま Markdown にする
            （既定でサブフォルダまで再帰し、フォルダ構造を保って出力。喪失レポートつき）
  verify    元資料を独立に走査し、変換MDの欠落・余分を数える（--pdf は Office の描画照合オプション）
  guide     読みガイドの雛形生成（guide template）と図形id引用の検証（guide verify）
  trial-report  変換出力から件数と種別だけの匿名レポート（名前・本文・パスは含まない）

各コマンドの詳細は context-forge <コマンド> --help。
終了コード: 0=成功 / 1=失敗・不備あり（残りは処理済み） / 2=使い方・入力の誤り。
"""


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv or argv[0] in ("-h", "--help"):
        print(USAGE)
        return 0 if argv else 2
    cmd, rest = argv[0], argv[1:]
    if cmd == "convert":
        import forge_md
        return forge_md.main(rest, prog="context-forge convert")
    if cmd == "verify":
        import verify_fidelity
        return verify_fidelity.main(rest, prog="context-forge verify")
    if cmd == "guide":
        import forge_guide
        return forge_guide.main(rest, prog="context-forge guide")
    if cmd == "trial-report":
        import forge_trial
        return forge_trial.main(rest, prog="context-forge trial-report")
    print(f"エラー: 知らないコマンドです: {cmd}\n", file=sys.stderr)
    print(USAGE, file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
