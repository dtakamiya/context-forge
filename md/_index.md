# 索引（機械生成）

**これは変換器が機械生成した目次であって、正本ではない。** 状態とリンクと、正本から機械的に抜いた手がかり（切り詰めあり）だけを示す。正本は資料ごとの忠実MDで、解釈はガイド（`*.guide.md`）と転記（`*.transcript.md`）に分かれている。手で直しても次の変換で上書きされる。検証（欠落・余分）の結果はここに入れていない（変換後に古くなりうるため。`verify` を回して `_fidelity.json` を読む）。

資料 7件（変換済み 7 / 失敗 0 / 未処理 0） / 対象外 2件 / 警告 0件（サブフォルダまで再帰）

全体の記録: [_convert-report.json](_convert-report.json)、[_loss.json](_loss.json)、[_image-priority.md](_image-priority.md)

## 資料

| 資料 | 状態 | 正本 | ガイド | 画像・転記 | 喪失の要点（非0のみ） | 人間の判断待ち |
|---|---|---|---|---|---|---|
| `flow-deck.pptx` | 変換済み | [正本](flow-deck.pptx.md) | 無し | 転記対象の一意バイト列2（配置参照3、済み0/未転記2）、[抽出画像](media/flow-deck.pptx/)、[スライド画像6枚](slide-images/) | images=3, media_files=2, connectors_unconnected=2, connector_open_endpoints=4, arrow_shape_endpoints=4, slides_without_detected_lanes=4, image_transcripts=2 | 未転記の画像2件（どこまで転記するかは用途で決める） |
| `flow.png` | 変換済み | [正本](flow.png.md) | - | 転記対象の一意バイト列1（配置参照1、済み1/未転記0）、[抽出画像](media/flow.png/) | 数えた範囲では無し | - |
| `loan-guide.pdf` | 変換済み | [正本](loan-guide.pdf.md) | - | 転記対象の一意バイト列1（配置参照1、済み0/未転記1）、[抽出画像](media/loan-guide.pdf/) | image_transcripts=1, vector_graphics=8, hidden_or_offpage_chars=33 | 未転記の画像1件（どこまで転記するかは用途で決める） |
| `loan-ledger.xlsx` | 変換済み | [正本](loan-ledger.xlsx.md) | - | - | non_solid_filled_cells=1 | - |
| `numbering.docx` | 変換済み | [正本](numbering.docx.md) | - | - | unsupported_numbering=1, fields_without_result=1, unanchored_comments=1 | - |
| `requirements.docx` | 変換済み | [正本](requirements.docx.md) | - | - | 数えた範囲では無し | - |
| `requirements.xlsx` | 変換済み | [正本](requirements.xlsx.md) | - | - | other_text_formatting=40 | - |

喪失は「数えた範囲」で、非0が無いことは何も失っていない意味ではない（数え方と分母は `_loss.json`、限界の正本は docs/limitations.md）。画像は一意バイト列と配置参照を分けて示し（注記の出現回数は一意数ではない）、転記の順序の材料は `_image-priority.md`（スコアは重要さの判定ではない）。

## 資料の手がかり（機械抽出。正本ではない）

正本MDにある文字列を出所ラベルつきで抜いたもので、要約でも題名の判定でもない（「冒頭」は本文の最初の行）。切り詰めがあり、ファイル名と食い違うことがある（名前と中身が違う資料ではこちらが中身側）。隠し文字・非表示スライド等は使っておらず、失敗した資料と単独PNGには無い。判断は正本でする。

- `flow-deck.pptx`
  - スライド題名（タイトル枠）: 「スライド1: 社内備品貸出 業務フロー説明資料」
- `loan-guide.pdf`
  - 文書情報 Title: 「社内備品貸出ガイド（架空）」
  - しおり: 「1. 貸出の手順（ページ1）」／「2. 多段組みの例（ページ2）」
  - 冒頭（1ページ目）: 「社内備品貸出ガイド（架空） | 第0.9版」／「1. 貸出の手順」
- `loan-ledger.xlsx`
  - シート名: 「貸出台帳」／「メモ（状態=hidden）」
  - 冒頭（シート「貸出台帳」）: 「- 行1: A1(A1:E1結合)=貸出台帳（架空） {背景DBEEF4}」／「- 行3: A3=区分 | B3=備品 | C3=貸出日 | D3=日数 | E3=備考」
- `numbering.docx`
  - 冒頭: 「架空備品貸出 規程（採番サンプル）」／「1. 概要」／「1.1 目的」
  - 最上位見出し: 「1. 概要」／「2. 業務ルール」
- `requirements.docx`
  - 冒頭: 「株式会社サンプルワークス」／「社内備品貸出管理システム」／「業務要件定義書」
  - 最上位見出し: 「改訂履歴」／「1. 概要」／「2. 用語定義」／「3. 利用者と権限」／「4. 業務概要」／「5. 機能要件」／「6. 業務ルール」／「7. 状態遷移」
- `requirements.xlsx`
  - シート名: 「表紙」／「要件一覧」／「画面・項目一覧」／「改訂履歴」
  - 冒頭（シート「表紙」）: 「- 行3: B3(B3:F3結合)=株式会社サンプルワークス」／「- 行5: B5(B5:F5結合)=社内備品貸出管理システム」

## 人間の判断待ち（まとめ）

- `flow-deck.pptx`: 未転記の画像2件（どこまで転記するかは用途で決める）
- `loan-guide.pdf`: 未転記の画像1件（どこまで転記するかは用途で決める）

## 対象外（2件。変換していない）

- `_ground-truth.json`: 未対応の形式（.json。対応は .docx/.xlsx/.pptx/.pdf/.png）
- `flow.png.transcript.md`: 画像転記ファイル（変換の添え物）
