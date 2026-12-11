# 実物追加検証2: SmartArt・グラフ・OLEと多様な公開資料 (2026-12-11)

前回（デジタル庁6件）に無かった SmartArt・グラフ・OLE と、別の組織の公開実物を追加で検証した。
実物ファイルと変換MD全文は repo に入れていない（ローカル変換のみ）。ここには出典・ハッシュ・数値・所見だけを残す。

## サンプル（11件、2026-12-11取得）

業務資料らしい公開物5件と、機能を狙って選んだ Apache POI の公開テストコーパス6件。
後者は「実在の Office 保存物」ではあるが、業務資料の代表ではない（出現頻度の推定には使えない）。
政府・自治体サイトで SmartArt/ネイティブグラフ入りの配布ファイルは、今回の探索範囲では見つからなかった
（統計Excelは値だけ、フロー図は図形・コネクタ・画像が中心）。OLE は自治体実物に実在した（下記）。

| ローカル名 | 資料 | 取得元 | SHA-256 (先頭16) |
|---|---|---|---|
| ishikawa-spec.docx | 石川県 広域被災者データベース・システム標準仕様書（Word 16、採番62段落） | https://www.pref.ishikawa.lg.jp/johosei/documents/hisaisya-db_specification_document.docx | 0a7913173e447f00 |
| ishikawa-workflow.pptx | 同 別紙4 業務フロー（17スライド、コネクタ269本、think-cell OLE） | https://www.pref.ishikawa.lg.jp/johosei/documents/hisaisya-db_specification_document_appendix4_workflow.pptx | da7b82b72b427f7f |
| ipa-datamodel.xlsx | IPA チェックインシステム標準仕様書 別紙3 データモデル（18シート、ER図の線） | https://www.ipa.go.jp/digital/architecture/documents/rqr7mi000000e0qf-att/evacuee-data-checkin-system-spec-v1_0_annex3.xlsx | 739b5ad8d9f0ca2e |
| mlit-license-form.xlsx | 国土交通省 宅建業免許申請書様式（18シート、数式・検証・描画注記が大量） | https://www.mlit.go.jp/totikensangyo/const/content/002049227.xlsx | 4246426f210eb041 |
| shimane-form.docx | 島根大学 S-SPRING 申請書様式（表中心、PAGEフィールド） | https://www.shimane-u.ac.jp/_files/00405300/1-31-3.docx | 80cf39721d7cdcd5 |
| poi-smartart-rotated-text.pptx | POI test-data（Mac PowerPoint 16、SmartArt 1） | https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/smartart-rotated-text.pptx | a357985aec81b0bf |
| poi-bar-chart.pptx | POI test-data（Mac PowerPoint 15、棒グラフ＋埋め込みブック） | https://raw.githubusercontent.com/apache/poi/trunk/test-data/slideshow/bar-chart.pptx | 79e1d218bfb2903e |
| poi-WithThreeCharts.xlsx | POI test-data（Excel 12、折れ線・円・面グラフ3） | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/WithThreeCharts.xlsx | 629b69bd250d9b4e |
| poi-chartex.docx | POI test-data（Word 16、標準グラフ4＋ChartEx 2） | https://raw.githubusercontent.com/apache/poi/trunk/test-data/document/chartex.docx | 5d7f0ca9aa26d024 |
| poi-EmbeddedDocument.docx | POI test-data（Word 12、Excel OLE） | https://raw.githubusercontent.com/apache/poi/trunk/test-data/document/EmbeddedDocument.docx | 3cb521da0faab3b8 |
| poi-WithEmbeded.xlsx | POI test-data（Excel 12、OLE 2） | https://raw.githubusercontent.com/apache/poi/trunk/test-data/spreadsheet/WithEmbeded.xlsx | 2bdaa7dbae4e739a |

掲載ページ: 石川県 https://www.pref.ishikawa.lg.jp/johosei/wide-area_disaster_victim_detabase_system_working-group.html 、
IPA https://www.ipa.go.jp/digital/architecture/guidelines/evacuee-data-checkin-system-guideline.html 、
国交省 https://www.mlit.go.jp/totikensangyo/const/sosei_const_fr3_000049.html 、
島根大学 https://www.shimane-u.ac.jp/education/school_info/dr_aid/

利用条件（本検証はローカル変換と数値報告のみで、再配布しない）:
IPA は著作権が原則 IPA に帰属し引用・転載時は出所明示（https://www.ipa.go.jp/siteinfo.html ）。
石川県は私的使用・引用等を除き無断複製・転用不可（https://www.pref.ishikawa.lg.jp/about_site/sitepolicy/index.html ）。
国交省・島根大学の当該ファイル個別の利用条件は掲載ページで確認できなかったため、再配布不可前提で扱う。
POI は legal/LICENSE（Apache License 2.0、https://github.com/apache/poi/blob/trunk/legal/LICENSE ）だが、
テストデータ個別の出自は追っていないため、これも repo には入れない。
選定時に見た POI `SmartArt.pptx` は図形テキストが空だったため、文字のある rotated-text に替えた。

## 数値

クラッシュは11件とも無し。修正前は欠落・余分の誤判定が3件、グラフ/SmartArt/描画文字/x14検証は
検証器の断片定義の外（または未出力）だった。修正後は断片定義を広げた上で全件欠落0・余分0。

| 資料 | 断片 前→後 | 欠落 前→後 | 余分字 前→後 |
|---|---|---|---|
| ipa-datamodel.xlsx | 1899 → 1899 | 2 → 0 | 170 → 0 |
| ishikawa-spec.docx | 464 | 0 | 0 |
| ishikawa-workflow.pptx | 627 | 1 → 0 | 4 → 0 |
| mlit-license-form.xlsx | 13281 → 13337 | 2 → 0 | 0 |
| shimane-form.docx | 61 | 0 | 0 |
| poi-smartart-rotated-text.pptx | 未出力 → 4（SmartArt文字） | 未出力 → 0 | 0 |
| poi-bar-chart.pptx | 1 → 13 | 0 | 0 |
| poi-WithThreeCharts.xlsx | 25 → 66 | 0 | 0 |
| poi-chartex.docx | 1 → 357 | 0 | 0 |
| poi-EmbeddedDocument.docx / poi-WithEmbeded.xlsx | 1 / 3 | 0 | 0 |

前回6件と自作サンプルも再実行して欠落0・余分0、テスト54件合格。
石川県仕様書の PDF照合は採番一致 62/62。副指標の「PDFのみ」行は箇条書き記号・行分割ノイズが中心で、
島根大学様式ではページ番号（結果の無い PAGE フィールド5件）が実際に PDF 側だけに出た。

## SmartArt・グラフ・OLE の実在と扱い

- **SmartArt**: POI 実物1件（dgm:pt 40・cxn 36、文字段落4）。データパーツの図形テキストと
  接続 id 関係を出し、描画パーツ（同じ文字のコピー）は存在と段落数だけ。レイアウトの意味は解釈しない。
  文字の無い pt が大半（プレゼンテーション用ノード）なので、pt 数＝見える図形数ではない。
- **グラフ**: 標準（c:）8件と **ChartEx（cx:、箱ひげ・サンバースト）2件**。旧喪失レポートは
  uri が違う ChartEx を数え落とし、chartex.docx を「グラフ4件」と報告していた（実は6件）。
  タイトル等の段落・参照式・系列/カテゴリ/値キャッシュ（idx・formatCode つき）を XML 文字列のまま出す。
  キャッシュは保存時点の写しで参照先と食い違いうること、埋め込みブック7件は未転記であることを明記する。
  軸目盛り・データラベルの描画文字列、色・配置は出さない（喪失レポートの method に記載）。
  ChartEx の Fallback プレビュー画像は互換用コピーとして画像数に数えない。
- **OLE**: 自治体フロー図に think-cell の隠し OLE（スライド1＋マスタ1）、POI に docx 1・xlsx 2。
  スライド/文書/シート上のものは progId・パーツ・バイト数・ハッシュだけをMDに記録し、
  マスタ上の分は喪失レポートの件数（`master_layout_ole_objects`）のみでMDには出ない。
  中身はいずれも未転記として喪失に数える。
  pptx の OLE は `graphicFrame > mc:AlternateContent > p:oleObj` にあり、旧変換器は
  「表以外のフレーム。内容は未取得」としか書けなかった。xlsx の oleObject は喪失項目自体が無かった。

## 見つかった不具合と修正

1. **xlsx 数値の桁化け（変換器）**: float 経由で `9.2233720368547697E+18` が `9.22337203685477e+18`
   になっていた（IPA で8セル）。XML の `v` 文字列をそのまま出す（日付の元値も）。
2. **日付らしい文字列セルの誤削除（検証器）**: 日付セルの ISO 表記を除く正規表現が、
   文字列セル内の日付らしい部分まで消して欠落にしていた。`{日付` タグ直前だけに限定。
3. **貪欲な部分一致の誤消費（検証器）**: 改行入り断片が別図形の末尾を食い、同じ文字列が
   欠落＋余分に二重判定された（石川県フロー図）。境界に接する出現を優先する。
4. **数式中の座標をセルと誤認（検証器）**: 数式内の比較式や空文字比較をセル値と誤認し、
   実セルが欠落扱いになった（国交省様式2件）。セル構文の位置だけを見る。
5. **描画図形の文字が未出力（xlsx）**: 国交省様式の入力注記など文字入り図形25・段落34。
   アンカーつきで出す。文字なし図形・コネクタは数だけ（IPA の ER図はコネクタ21本とも
   接続情報 stCxn/endCxn が無く、位置だけから関係は言えない）。
6. **拡張（x14）データ検証が未出力**: 国交省様式にシート跨ぎリスト22件。標準と同様に
   対象・式を出し、検証器の断片にも入れた。x14 条件付き書式は今回も実物に無く未対応のまま。
7. **喪失レポートの数え落とし**: ChartEx、xlsx OLE、pptx マスタ上の OLE、グラフ埋め込みブック。
   解消項目は count=未出力数・出力済みは内訳、という既存規約に合わせた。

## 残る限界

- OLE・埋め込みブックの中身、グラフの軸目盛り/データラベル/色配置、SmartArt のレイアウト意味と
  描画位置は出さない。キャッシュと参照先の食い違いは判定しない。
- docx 画像の代替テキスト・画像内文字（石川県仕様書に画像2）、xlsx 既定書式だけの塗り
  （国交省 677・IPA 72）、ハイパーリンク先、スレッドコメント、x14 条件付き書式は未対応。
- 自治体フロー図はコネクタ269本中、両端接続165・片側26・未接続78、レーン検出0/17スライド。
  前回と同じく接続事実＋候補＋スライド画像が頼りで、読み順の正しさは数値化できない。
- 業務資料での SmartArt/ネイティブグラフの出現頻度は今回も測れていない（公開物では見つからず、
  POI コーパスで機能だけ検証した）。社内資料では頻度が違う可能性がある。
- 断片定義は変換器と同じ作者が書いている（検証器は要素単位で直接数える別経路だが、完全な独立ではない）。
