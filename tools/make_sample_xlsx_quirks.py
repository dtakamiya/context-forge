#!/usr/bin/env python3
"""変換器の試験用に、Excelの意地悪要素を詰めた架空の小さな帳票を作る -> sample/loan-ledger.xlsx

仕込み: 改行・波括弧・日付らしい文字列を含むセルコメント / 非表示行 / 非表示シート / 数式 /
        日付 / 数値と文字の型混在 / 縦横結合 / 背景色（黄=確認中の注記つき） / 改行・パイプを含むセル /
        テーマ色（tintつき） / 値なし塗り（塊・結合起点・白。結合内は requirements.xlsx、空文字列は単体テスト） / 網掛け /
        データ検証（リスト・数値範囲・定義名参照、入力/エラーメッセージつき） /
        条件付き書式（セル値・式・カラースケール） / 印刷タイトル・印刷範囲 / 定義名。
実在の会社・人物とは無関係。
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Color, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).resolve().parent.parent / "sample" / "loan-ledger.xlsx"
YELLOW = PatternFill("solid", fgColor="FFFF00")
# テーマ色 accent5 の明るい方（Excel の色ピッカーが書く tint の桁数で）
THEME = PatternFill("solid", fgColor=Color(theme=8, tint=0.79998168889431442))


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
    ws["A1"].fill = THEME                       # 値のあるテーマ色
    ws["D4"].comment = Comment("14日は暫定値。docx側と要突合\n根拠は {仮} ; 2026-12-11 時点", "架空太郎")
    ws.row_dimensions[6].hidden = True          # 非表示行（計測器）
    ws.merge_cells("A4:A5")                     # 縦結合
    ws["D8"] = "=SUM(D4:D4)"
    ws["A8"] = "合計"
    # 値なし塗り: G3:H3 は結合起点（openpyxl は結合内セルを書かない）、G4:H5 は塊、H7 は白、H8 は網掛け
    for row in ws["G3:H5"]:
        for c in row:
            c.fill = THEME
    ws.merge_cells("G3:H3")
    ws["G7"].fill = PatternFill("solid", fgColor="C6EFCE")
    ws["H7"].fill = PatternFill("solid", fgColor="FFFFFF")
    ws["H8"].fill = PatternFill("lightGrid", fgColor="FF0000", bgColor="FFFFFF")
    ws2 = wb.create_sheet("メモ")
    ws2["A1"] = "非表示シートのメモ: 旧台帳は廃止予定"
    ws2["A3"], ws2["A4"] = "一般", "高額"
    ws2.sheet_state = "hidden"
    wb.defined_names["備品区分"] = DefinedName("備品区分", attr_text="メモ!$A$3:$A$4")
    dv = DataValidation(type="list", formula1='"貸出中, 返却済, 確認中"', allow_blank=True,
                        showInputMessage=True, promptTitle="入力方法",
                        prompt="状態を選ぶ\n未定なら確認中 {仮}",
                        showErrorMessage=True, errorTitle="状態エラー", error="一覧から選んでください")
    dv.add("F4:F7")
    ws.add_data_validation(dv)
    dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="30",
                         showErrorMessage=True, error="日数は1から30まで")
    dv2.add("D4:D7")
    ws.add_data_validation(dv2)
    dv3 = DataValidation(type="list", formula1="備品区分", showInputMessage=True,
                         promptTitle="区分", prompt="定義名の先を見ること")
    dv3.add("A4:A7")
    ws.add_data_validation(dv3)
    ws.conditional_formatting.add("D4:D7", CellIsRule(
        operator="greaterThan", formula=["10"],
        fill=PatternFill("solid", bgColor="FFC7CE"), font=Font(color="9C0006", bold=True)))
    ws.conditional_formatting.add("E4:E7", FormulaRule(
        formula=['ISNUMBER(SEARCH("確認中",$E4))'], fill=PatternFill("solid", bgColor="FFEB9C")))
    ws.conditional_formatting.add("D4:D7", ColorScaleRule(
        start_type="min", start_color="63BE7B", end_type="max", end_color="F8696B"))
    ws.print_title_rows = "1:3"
    ws.print_area = "A1:H8"
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
