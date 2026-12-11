# 業務ルール

## BR-01 予約受付期間

貸出予定日の60日前から前日まで予約を受け付ける（当日申請の可否はQ-10）。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0038`（requirements.docx / 段落35）、`SRC-IMG-0001`（flow.png（エージェント視覚読み取り転記） / 申請）、`SRC-XLSX-0045`（requirements.xlsx / シート「画面・項目一覧」 D9:H9）
- 関連: Q-10

## BR-02 最大貸出期間

定義書は最大14日間、要件一覧・画面項目は最長30日。決めていない（Q-01）。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-XLSX-0020`（requirements.xlsx / シート「要件一覧」 C13:K13）、`SRC-XLSX-0046`（requirements.xlsx / シート「画面・項目一覧」 D10:H10）
- 関連: Q-01

## BR-03 同時貸出上限

定義書は予約確定分を含めて5点、要件一覧は3点（Q-02）。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-XLSX-0021`（requirements.xlsx / シート「要件一覧」 D14:K14）
- 関連: Q-02

## BR-04 承認基準

定義書・要件一覧は取得価格50,000円（5万円）以上で部門長承認、未満は自動承認。フロー図は100,000円以上（Q-03）。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-XLSX-0023`（requirements.xlsx / シート「要件一覧」 C16:K16）、`SRC-IMG-0002`（flow.png（エージェント視覚読み取り転記） / 承認分岐）
- 関連: Q-03

## BR-05 重複予約の禁止

同一備品・同一期間の予約は先着1件のみ確定。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0038`（requirements.docx / 段落35）、`SRC-XLSX-0020`（requirements.xlsx / シート「要件一覧」 C13:K13）
## BR-06 延長

次の予約がない場合に限り延長申請は1回まで。延長できる日数は未記載（Q-07）。取消は貸出開始前まで。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0042`（requirements.docx / 段落39）、`SRC-XLSX-0027`（requirements.xlsx / シート「要件一覧」 D21:K21）
- 関連: Q-07

## BR-07 延滞中の制限

延滞がある利用者は新規予約不可。期限翌日から毎日督促メール、3日超で部門長にも写し。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0044`（requirements.docx / 段落41）、`SRC-DOCX-0052`（requirements.docx / 段落49）、`SRC-XLSX-0028`（requirements.xlsx / シート「要件一覧」 C22:K22）
## BR-08 受け取り期限

貸出予定日の翌営業日までに受け取りがない申請は自動取消し利用者へ通知。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0042`（requirements.docx / 段落39）、`SRC-XLSX-0025`（requirements.xlsx / シート「要件一覧」 B19:K19）
## BR-09 棚卸し

年2回（6月・12月）実施し、差異一覧と結果を部門長へ報告。

- 出所: `SRC-DOCX-0059`（requirements.docx / 表4）、`SRC-DOCX-0046`（requirements.docx / 段落43）、`SRC-XLSX-0030`（requirements.xlsx / シート「要件一覧」 B24:K24）、`SRC-XLSX-0031`（requirements.xlsx / シート「要件一覧」 D25:K25）
