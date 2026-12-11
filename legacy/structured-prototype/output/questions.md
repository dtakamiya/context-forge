# 曖昧さ・確認キュー

勝手に決めていない事項。回答が決まるまで、関係する要件は未確定として扱う。

## Q-01 最大貸出期間が14日か30日か

- 種類: 矛盾
- ありうる解釈: 14日 / 30日

- 出所: `SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-XLSX-0020`（requirements.xlsx / シート「要件一覧」 C13:K13）、`SRC-XLSX-0046`（requirements.xlsx / シート「画面・項目一覧」 D10:H10）
- 関連: BR-02

## Q-02 同時貸出上限が5点か3点か

- 種類: 矛盾
- ありうる解釈: 5点 / 3点

- 出所: `SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-XLSX-0021`（requirements.xlsx / シート「要件一覧」 D14:K14）
- 関連: BR-03

## Q-03 承認閾値が50,000円か100,000円か

- 種類: 矛盾
- ありうる解釈: 50,000円 / 100,000円

- 出所: `SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-XLSX-0023`（requirements.xlsx / シート「要件一覧」 C16:K16）、`SRC-XLSX-0050`（requirements.xlsx / シート「画面・項目一覧」 D14:H14）、`SRC-IMG-0002`（flow.png（エージェント視覚読み取り転記） / 承認分岐）
- 関連: BR-04

## Q-04 返却リマインドの送信時期

- 種類: 曖昧
- ありうる解釈: 前日1回 / 3日前と前日 / 設定可能にする

- 出所: `SRC-DOCX-0051`（requirements.docx / 段落48）、`SRC-XLSX-0032`（requirements.xlsx / シート「要件一覧」 B26:K26）
- 関連: REQ-08

## Q-05 性能の数値基準

- 種類: 曖昧
- ありうる解釈: 応答時間の目標値を決める / 性能試験条件を別途定義

- 出所: `SRC-DOCX-0071`（requirements.docx / 段落65）
- 関連: REQ-13

## Q-06 備品と資産の用語ゆれ

- 種類: 用語ゆれ
- ありうる解釈: 備品に統一 / 資産に統一 / 別概念として定義

- 出所: `SRC-DOCX-0028`（requirements.docx / 表2）、`SRC-XLSX-0014`（requirements.xlsx / シート「要件一覧」 B7:K7）、`SRC-XLSX-0018`（requirements.xlsx / シート「要件一覧」 B11:K11）、`SRC-XLSX-0032`（requirements.xlsx / シート「要件一覧」 B26:K26）
- 関連: TERM-01

## Q-07 延長できる日数

- 種類: 欠け
- ありうる解釈: 最大貸出期間の範囲内 / 別途上限を決める

- 出所: `SRC-DOCX-0042`（requirements.docx / 段落39）、`SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-XLSX-0027`（requirements.xlsx / シート「要件一覧」 D21:K21）
- 関連: BR-06

## Q-08 貸出履歴・個人情報の保持期間

- 種類: 欠け
- ありうる解釈: 監査ログと同じ1年 / 別途保持期間を決める

- 出所: `SRC-DOCX-0055`（requirements.docx / 段落52）、`SRC-DOCX-0057`（requirements.docx / 段落54）、`SRC-DOCX-0031`（requirements.docx / 段落28）
- 関連: REQ-09

## Q-09 承認されないままの場合と代理承認

- 種類: 欠け
- ありうる解釈: 督促のみで保留 / 期限で自動取消 / 代理承認者を置く

- 出所: `SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-XLSX-0023`（requirements.xlsx / シート「要件一覧」 C16:K16）
- 関連: REQ-04

## Q-10 当日申請・破損紛失の負担

- 種類: 欠け
- ありうる解釈: 当日不可 / 窓口のみ当日可 / 負担ルールは規程参照

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0044`（requirements.docx / 段落41）、`SRC-DOCX-0062`（requirements.docx / 表5）
- 関連: BR-01, REQ-06
