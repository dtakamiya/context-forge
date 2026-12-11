# 要件一覧

## REQ-01 備品台帳管理

備品コード（B-＋6桁連番）、名称、カテゴリ、メーカー・型番、シリアル番号、取得価格、取得日、保管拠点・場所、写真、付属品、状態を登録・変更。QRラベル印刷、CSV一括登録・更新、シリアル重複チェック、廃棄済として履歴保持。Excel FR-001〜004、画面SC-04（写真jpg/png 5MBまで、取得価格は円・税抜）。

- 分類: functional

- 出所: `SRC-DOCX-0036`（requirements.docx / 段落33）、`SRC-XLSX-0014`（requirements.xlsx / シート「要件一覧」 B7:K7）、`SRC-XLSX-0015`（requirements.xlsx / シート「要件一覧」 D8:K8）、`SRC-XLSX-0016`（requirements.xlsx / シート「要件一覧」 D9:K9）、`SRC-XLSX-0017`（requirements.xlsx / シート「要件一覧」 C10:K10）、`SRC-XLSX-0052`（requirements.xlsx / シート「画面・項目一覧」 B16:G16）、`SRC-XLSX-0053`（requirements.xlsx / シート「画面・項目一覧」 D17:H17）、`SRC-XLSX-0054`（requirements.xlsx / シート「画面・項目一覧」 D18:H18）、`SRC-XLSX-0055`（requirements.xlsx / シート「画面・項目一覧」 D19:H19）、`SRC-XLSX-0056`（requirements.xlsx / シート「画面・項目一覧」 D20:H20）
## REQ-02 検索・予約カレンダー

カテゴリ・キーワード・保管拠点・期間で検索し、期間内に借りられるものだけに絞り込める。月単位カレンダー、代替候補提示。FR-005/006/009、SC-01。

- 分類: functional

- 出所: `SRC-DOCX-0038`（requirements.docx / 段落35）、`SRC-XLSX-0018`（requirements.xlsx / シート「要件一覧」 B11:K11）、`SRC-XLSX-0019`（requirements.xlsx / シート「要件一覧」 D12:K12）、`SRC-XLSX-0022`（requirements.xlsx / シート「要件一覧」 D15:K15）、`SRC-XLSX-0041`（requirements.xlsx / シート「画面・項目一覧」 B5:H5）、`SRC-XLSX-0042`（requirements.xlsx / シート「画面・項目一覧」 D6:H6）、`SRC-XLSX-0043`（requirements.xlsx / シート「画面・項目一覧」 D7:H7）
## REQ-03 貸出申請

備品・貸出期間・利用目的・利用場所を指定して申請。期間・上限チェックは未確定値に依存（BR-02/BR-03）。FR-007/008、SC-02。

- 分類: functional

- 出所: `SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-XLSX-0020`（requirements.xlsx / シート「要件一覧」 C13:K13）、`SRC-XLSX-0021`（requirements.xlsx / シート「要件一覧」 D14:K14）、`SRC-XLSX-0044`（requirements.xlsx / シート「画面・項目一覧」 B8:H8）、`SRC-XLSX-0047`（requirements.xlsx / シート「画面・項目一覧」 D11:G11）、`SRC-XLSX-0048`（requirements.xlsx / シート「画面・項目一覧」 D12:H12）、`SRC-IMG-0001`（flow.png（エージェント視覚読み取り転記） / 申請）
- 関連: BR-02, BR-03

## REQ-04 承認

閾値以上は部門長承認（閾値はQ-03）、否認理由必須、3営業日無応答で督促メール、承認待ち一覧と一括承認。FR-010/011、SC-03。

- 分類: functional

- 出所: `SRC-DOCX-0040`（requirements.docx / 段落37）、`SRC-XLSX-0023`（requirements.xlsx / シート「要件一覧」 C16:K16）、`SRC-XLSX-0024`（requirements.xlsx / シート「要件一覧」 D17:K17）、`SRC-XLSX-0049`（requirements.xlsx / シート「画面・項目一覧」 B13:H13）、`SRC-XLSX-0050`（requirements.xlsx / シート「画面・項目一覧」 D14:H14）、`SRC-XLSX-0051`（requirements.xlsx / シート「画面・項目一覧」 D15:H15）、`SRC-IMG-0002`（flow.png（エージェント視覚読み取り転記） / 承認分岐）
- 関連: BR-04

## REQ-05 貸出・返却（窓口）

QRコードと社員証を読取って受け渡し・返却を記録。返却時は付属品・外観確認。延長・取消。FR-012〜014、SC-05。

- 分類: functional

- 出所: `SRC-DOCX-0042`（requirements.docx / 段落39）、`SRC-XLSX-0025`（requirements.xlsx / シート「要件一覧」 B19:K19）、`SRC-XLSX-0026`（requirements.xlsx / シート「要件一覧」 D20:K20）、`SRC-XLSX-0027`（requirements.xlsx / シート「要件一覧」 D21:K21）、`SRC-XLSX-0057`（requirements.xlsx / シート「画面・項目一覧」 B21:H21）、`SRC-XLSX-0058`（requirements.xlsx / シート「画面・項目一覧」 D22:G22）、`SRC-IMG-0003`（flow.png（エージェント視覚読み取り転記） / 貸出）
## REQ-06 延滞・破損対応

延滞一覧、毎日督促、延滞中予約不可。破損・紛失報告（発生日・状況・写真）登録と総務部通知、点検中への遷移。FR-015/016。

- 分類: functional

- 出所: `SRC-DOCX-0044`（requirements.docx / 段落41）、`SRC-XLSX-0028`（requirements.xlsx / シート「要件一覧」 C22:K22）、`SRC-XLSX-0029`（requirements.xlsx / シート「要件一覧」 C23:K23）、`SRC-IMG-0004`（flow.png（エージェント視覚読み取り転記） / 返却）
## REQ-07 棚卸し

拠点・カテゴリで対象一覧、スマホQRで現物確認、貸出中は借用者へ確認依頼、差異一覧。FR-017/018、SC-06。

- 分類: functional

- 出所: `SRC-DOCX-0046`（requirements.docx / 段落43）、`SRC-XLSX-0030`（requirements.xlsx / シート「要件一覧」 B24:K24）、`SRC-XLSX-0031`（requirements.xlsx / シート「要件一覧」 D25:K25）、`SRC-XLSX-0059`（requirements.xlsx / シート「画面・項目一覧」 B23:H23）、`SRC-XLSX-0060`（requirements.xlsx / シート「画面・項目一覧」 D24:H24）
## REQ-08 メール通知

申請・承認・否認・自動取消・督促・延滞・棚卸し確認依頼・返却リマインド。文面はテンプレート管理。リマインド時期は未確定（Q-04）。FR-019。

- 分類: functional

- 出所: `SRC-DOCX-0048`（requirements.docx / 段落45）、`SRC-DOCX-0049`（requirements.docx / 段落46）、`SRC-DOCX-0050`（requirements.docx / 段落47）、`SRC-DOCX-0051`（requirements.docx / 段落48）、`SRC-DOCX-0052`（requirements.docx / 段落49）、`SRC-DOCX-0053`（requirements.docx / 段落50）、`SRC-XLSX-0032`（requirements.xlsx / シート「要件一覧」 B26:K26）
- 関連: Q-04

## REQ-09 集計・履歴照会

カテゴリ別・拠点別・部門別の貸出件数・稼働率・延滞件数を月次集計しCSV出力。履歴は備品ごと・利用者ごと、利用者は自分の分のみ。FR-020。

- 分類: functional

- 出所: `SRC-DOCX-0055`（requirements.docx / 段落52）、`SRC-XLSX-0033`（requirements.xlsx / シート「要件一覧」 C27:K27）
## REQ-10 認証・権限・マスタ・監査

社内SSO（SAML）、独自パスワードなし、人事システムから日次連携し退職者自動無効化（貸出中があれば7日前に通知）。ロール4種、マスタ管理、監査ログ1年保持。FR-021/022。

- 分類: functional

- 出所: `SRC-DOCX-0030`（requirements.docx / 表3）、`SRC-DOCX-0031`（requirements.docx / 段落28）、`SRC-DOCX-0057`（requirements.docx / 段落54）、`SRC-XLSX-0034`（requirements.xlsx / シート「要件一覧」 B28:K28）、`SRC-XLSX-0035`（requirements.xlsx / シート「要件一覧」 C29:K29）
## REQ-11 状態遷移

備品: 貸出可能/予約済/貸出中/点検中/廃棄済。申請: 承認待ち/確定/貸出中/返却済/否認・取消。

- 分類: functional

- 出所: `SRC-DOCX-0062`（requirements.docx / 表5）、`SRC-DOCX-0064`（requirements.docx / 表6）
## REQ-12 画面・帳票

帳票3種（棚卸し差異一覧、月次利用実績、延滞一覧）をCSVと印刷レイアウトで。PCブラウザ主、棚卸しのみスマホ前提。

- 分類: functional

- 出所: `SRC-DOCX-0066`（requirements.docx / 段落60）、`SRC-XLSX-0039`（requirements.xlsx / シート「画面・項目一覧」 B2:B2）
## REQ-13 可用性・性能

平日7時〜21時、稼働率99.5%以上目標、計画停止は2週間前告知。同時接続最大120名程度、台帳5,000点まで。応答時間の数値基準なし（Q-05）。

- 分類: nonfunctional

- 出所: `SRC-DOCX-0069`（requirements.docx / 段落63）、`SRC-DOCX-0071`（requirements.docx / 段落65）
- 関連: Q-05

## REQ-14 セキュリティ・バックアップ・対応環境

TLS、ロール制御、監査ログ改ざん不可で1年、社外はVPNのみ。DB日次バックアップ30日分、前日時点へ復旧。Edge/Chrome最新版、社給スマホ。

- 分類: nonfunctional

- 出所: `SRC-DOCX-0073`（requirements.docx / 段落67）、`SRC-DOCX-0075`（requirements.docx / 段落69）、`SRC-DOCX-0077`（requirements.docx / 段落71）
## REQ-15 移行・前提

拠点別スプレッドシート3ファイル約2,400点を新規採番してCSV移行。人事連携は日次CSV、会計連携なし（手動突合）、2027年4月稼働・2月から本社試行。 優先度「高」は稼働開始に必須、「中」以下は稼働後の追加も可。概算工数は検討用の目安で基盤・テスト・移行支援を含まない。

- 分類: nonfunctional

- 出所: `SRC-DOCX-0079`（requirements.docx / 段落73）、`SRC-DOCX-0081`（requirements.docx / 段落75）、`SRC-DOCX-0082`（requirements.docx / 段落76）、`SRC-DOCX-0083`（requirements.docx / 段落77）、`SRC-DOCX-0084`（requirements.docx / 段落78）、`SRC-DOCX-0021`（requirements.docx / 段落20）、`SRC-XLSX-0011`（requirements.xlsx / シート「要件一覧」 B3:B3）、`SRC-XLSX-0036`（requirements.xlsx / シート「要件一覧」 B31:B31）
