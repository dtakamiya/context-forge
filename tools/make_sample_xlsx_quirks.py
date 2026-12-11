#!/usr/bin/env python3
"""変換器の試験用に、Excelの意地悪要素を詰めた架空の小さな帳票を作る -> sample/loan-ledger.xlsx

仕込み: セルコメント / 非表示行 / 非表示シート / 数式 / 日付 / 数値と文字の型混在 /
        縦横結合 / 背景色（黄=確認中の注記つき） / 改行を含むセル / パイプを含むセル。
実在の会社・人物とは無関係。
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

OUT = Path(__file__).resolve().parent.parent / "sample" / "loan-ledger.xlsx"
YELLOW = PatternFill("solid", fgColor="FFFF00")


def build():
    wb = Workbook()
    ws = wb.active
    ws.title = "貸出台帳"
    ws["A1"] = "貸出台帳（架空）"
    ws.merge_cells("A1:E1")
    ws.append([])
    ws.append(["区分", "備品", "貸出日", "日数", "備考"])
    ws.append(["一般", "ノートPC", dt.date(2026, 11, 2), 14, "延長不可"])
    ws.append(["一般", "プロジェクター", dt.date(2026, 11, 5), "約10", "黄色=確認中\n返却日は未定"])
    ws.append(["高額", "計測器", dt.date(2026, 11, 9), "7日", "承認 | 部門長"])
    ws.append(["高額", "カメラ", dt.date(2026, 11, 12), None, "日数未入力"])
    ws["E5"].fill = YELLOW
    ws["D4"].comment = Comment("14日は暫定値。docx側と要突合", "架空太郎")
    ws.row_dimensions[6].hidden = True          # 非表示行（計測器）
    ws.merge_cells("A4:A5")                     # 縦結合
    ws["D8"] = "=SUM(D4:D4)"
    ws["A8"] = "合計"
    ws2 = wb.create_sheet("メモ")
    ws2["A1"] = "非表示シートのメモ: 旧台帳は廃止予定"
    ws2.sheet_state = "hidden"
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
