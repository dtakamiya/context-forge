# 実物系サンプル検証 (2026-12-11)

自作サンプルで100%だった忠実MD化を、本物のMicrosoft Officeで保存された公開資料で検証した。
実物ファイルと変換MD全文はrepoに入れていない (ローカル検証のみ)。ここには出典・ハッシュ・数値・所見だけを残す。

## サンプル

すべてデジタル庁「デジタル社会推進標準ガイドライン」ページ
https://www.digital.go.jp/resources/standard_guidelines から2026-12-11に取得。
利用条件: 公共データ利用規約(第1.0版) https://www.digital.go.jp/resources/open_data/public_data_license_v1.0
(出典記載で複製・翻案可。第三者権利・ロゴ等は除く。本検証はローカル変換と数値報告のみ)。

| ローカル名 | 資料 | 取得元 | SHA-256 (先頭16) |
|---|---|---|---|
| identity.pptx | 参考資料_政府機関における本人確認ガイドラインについて (61スライド, PowerPoint 16) | https://www.digital.go.jp/assets/contents/node/basic_page/field_ref_resources/e2a06143-ed29-4f1d-9c31-0f06fca67afc/72b87ecc/20261013_resources_standard_guideline_identityverification.pptx | 3133c4412d0757b7 |
| worksheet.xlsx | 本人確認手法の検討用ワークシート | https://www.digital.go.jp/assets/contents/node/basic_page/field_ref_resources/e2a06143-ed29-4f1d-9c31-0f06fca67afc/37a398f4/20260224_resources_standard_guideline_identityverification_2.xlsx | 00343a8439fe1481 |
| it-management.pptx / requirements-template.docx / project-plan.docx / wbs.xlsx | DS-120 各種テンプレートZIP内の ＩＴマネジメントの全体像.pptx / ５章 要件定義書標準テンプレート.docx / ２章 プロジェクト計画書テンプレート例.docx / １章 WBS例.xlsx | https://www.digital.go.jp/assets/contents/node/basic_page/field_ref_resources/e2a06143-ed29-4f1d-9c31-0f06fca67afc/9117f22a/20260715_resources_standard_guidelines_guideline_07.zip (ZIP SHA-256先頭16 ce582513fb9cbf56) | a36588dfdc7ba805 / 29f34fc98729f2d1 / c9112fd085d4e2ee / 073a8ea1ca6536f8 |

## 数値 (変換器そのまま → 小修正後)

6件ともクラッシュなし。テキスト断片の欠落は修正前から0だったが、余分文字 (原文にもMD構文にも由来しない) が3件で出た。

| 資料 | 断片 | 欠落 | 余分字 前→後 |
|---|---|---|---|
| identity.pptx | 1020 | 0 | 2558 → 0 |
| it-management.pptx | 100 | 0 | 217 → 0 |
| project-plan.docx | 1877 | 0 | 72 → 0 |
| requirements-template.docx | 2763 | 0 | 0 |
| wbs.xlsx | 2472 | 0 | 0 |
| worksheet.xlsx | 147 | 0 | 0 |

修正後、自作サンプルも100%・余分0、テスト18件合格を独立再実行で確認。

## 直したもの

1. **変換器ノートの改行リーク**: pptxの図形テキスト/代替テキスト/レーン名に改行があると `> ` 行が割れ、2行目以降が本文に漏れていた (identityで101行)。`markup.one_line()` でノート・構造見出しを必ず1行化 (改行は `<br>`)。原文本文の改行は保持。
2. **docx表セル内テキストボックスの二重出力**: `mc:Choice` と互換用 `mc:Fallback` の両方から拾っていた (project-planで25個・72字)。Fallback内段落を除くヘルパーを表セル・テキストボックス・付随パーツに適用。

## 実物で分かったこと (100%の裏側)

欠落0は「XMLにあるテキスト断片が含まれる」だけ。実物では次の喪失が数値に出ないまま大量にあった。

- **自動採番が本丸**: docxの numPr 段落が requirements 587 / project-plan 448。見出しは番号なしで出る (章番号は numbering.xml 由来)。業務要件書では章番号参照が壊れる。SEQフィールド73件 (図表番号) も同様の注意。
- **コメントのアンカー喪失**: requirements はコメント参照132件。本文は末尾に一括ダンプされ、どの段落へのコメントか分からない。テンプレート系資料ではコメントが本文級に重要。
- **画像内文字**: identity は画像参照187・メディア116。図が画像化されている部分は代替テキスト以外取れない。SmartArt/グラフ/OLE/動画は今回の6件には無く、出現頻度は未測定のまま。
- **矢印は大半が未接続**: identity のコネクタ82本に対し stCxn 26 / endCxn 24。接続事実だけではフローは復元できず、近接注記とスライド画像が頼り。接続されていても接続先が「文字なし図形」のことがある。
- **スイムレーン検出は実物で発火せず**: 2件のPPTともレーン判定0。幾何条件 (幅70%以上の無文字矩形+左端見出し) が実物のレイアウトに合っていない。
- **マスタ/レイアウト文言**: identity スライド59は図形ゼロでMDが空 (見た目はロゴ入り)。ページ番号も出ない。
- **読み順**: it-management (1スライドに全体像図+表2つ) はタイトルが表の後、右の凡例表が図の途中に割り込む。identity のフロー図スライドは左右2モデルが上→下バンドで交互に混ざる。欠落0でも読み物としては苦しい。スライド画像併記が必須。
- **xlsx**: 帳票型でも欠落0。ただし値のない塗りセル (wbs 48 / worksheet 57) は出ない、データ検証の選択肢 (worksheet 34件) は出ない、テーマ色は `背景theme8` でRRGGBBでない、印刷タイトル行の情報なし。セルコメントの改行でタグが割れる小不具合も発見 (未修正)。
- 表セル内テキストボックスは印なしでセル文字に混ざる (本文側と扱い不揃い、未修正)。

## 残課題の優先順位 (提案)

1. docx自動採番の再現 (numbering.xml + スタイル継承)。検証器の死角も同時に塞ぐ
2. コメントをアンカー段落の直後へ (commentReference の位置)
3. pptx読み順: タイトル先行、カラム検出、レーン検出条件の実物合わせ。画像併記を既定に
4. 画像内文字の扱い (転記工程との接続、画像抽出と位置の紐付け)
5. xlsx空セル塗り・データ検証・テーマ色解決
6. SmartArt/グラフ/OLEを含む実物の追加収集
