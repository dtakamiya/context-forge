# 索引（機械生成）

**これは変換器が機械生成した目次であって、正本ではない。** 資料の内容は写しておらず、状態とリンクだけを示す。正本は資料ごとの忠実MDで、解釈はガイド（`*.guide.md`）と転記（`*.transcript.md`）に分かれている。手で直しても次の変換で上書きされる。検証（欠落・余分）の結果はここに入れていない（変換後に古くなりうるため。`verify` を回して `_fidelity.json` を読む）。

資料 7件（変換済み 7 / 失敗 0 / 未処理 0） / 対象外 2件 / 警告 0件（サブフォルダまで再帰）

全体の記録: [_convert-report.json](_convert-report.json)、[_loss.json](_loss.json)、[_image-priority.md](_image-priority.md)

## 資料

| 資料 | 状態 | 正本 | ガイド | 画像・転記 | 喪失の要点（非0のみ） | 人間の判断待ち |
|---|---|---|---|---|---|---|
| `flow-deck.pptx` | 変換済み | [正本](flow-deck.pptx.md) | 無し | 転記対象2（済み0/未転記2）、[抽出画像](media/flow-deck.pptx/)、[スライド画像6枚](slide-images/) | images=3, media_files=2, connectors_unconnected=2, connector_open_endpoints=4, arrow_shape_endpoints=4, slides_without_detected_lanes=4, image_transcripts=2 | 未転記の画像2件（どこまで転記するかは用途で決める） |
| `flow.png` | 変換済み | [正本](flow.png.md) | - | 転記対象1（済み1/未転記0） | 数えた範囲では無し | - |
| `loan-guide.pdf` | 変換済み | [正本](loan-guide.pdf.md) | - | 転記対象1（済み0/未転記1）、[抽出画像](media/loan-guide.pdf/) | image_transcripts=1, vector_graphics=8, hidden_or_offpage_chars=33 | 未転記の画像1件（どこまで転記するかは用途で決める） |
| `loan-ledger.xlsx` | 変換済み | [正本](loan-ledger.xlsx.md) | - | - | non_solid_filled_cells=1 | - |
| `numbering.docx` | 変換済み | [正本](numbering.docx.md) | - | - | unsupported_numbering=1, fields_without_result=1, unanchored_comments=1 | - |
| `requirements.docx` | 変換済み | [正本](requirements.docx.md) | - | - | 数えた範囲では無し | - |
| `requirements.xlsx` | 変換済み | [正本](requirements.xlsx.md) | - | - | other_text_formatting=40 | - |

喪失は「数えた範囲」で、非0が無いことは何も失っていない意味ではない（数え方と分母は `_loss.json`、限界の正本は docs/limitations.md）。画像の件数は一意バイト列で、転記の順序の材料は `_image-priority.md`（スコアは重要さの判定ではない）。

## 人間の判断待ち（まとめ）

- `flow-deck.pptx`: 未転記の画像2件（どこまで転記するかは用途で決める）
- `loan-guide.pdf`: 未転記の画像1件（どこまで転記するかは用途で決める）

## 対象外（2件。変換していない）

- `_ground-truth.json`: 未対応の形式（.json。対応は .docx/.xlsx/.pptx/.pdf/.png）
- `flow.png.transcript.md`: 画像転記ファイル（変換の添え物）
