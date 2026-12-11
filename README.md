# context-forge — 業務資料の忠実MD化

業務要件定義の資料（docx / xlsx / pptx / 画像）を、**資料のまま** Markdown にする。
解釈・要約・言い換えはしない。システム要件定義はそのMDを元に別工程で行う。
設計は [DESIGN.md](DESIGN.md)。サンプルは完全な架空（社内備品貸出）で、実資料は使っていない。

## 動かし方（Python 3.9 / 3.12）

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
.venv/bin/python tools/make_sample.py          # 既存サンプル再生成（任意。要CJKフォント。生成済みを同梱）
.venv/bin/python tools/make_sample_pptx.py     # 意地悪PPT -> sample/flow-deck.pptx
.venv/bin/python tools/make_sample_xlsx_quirks.py  # 意地悪xlsx -> sample/loan-ledger.xlsx
.venv/bin/python tools/make_sample_docx_numbering.py  # 採番・コメントの意地悪docx（手組みXML）-> sample/numbering.docx
.venv/bin/python tools/forge_md.py             # sample/ -> md/<資料名>.md と md/_loss.json（喪失レポート）
.venv/bin/python tools/forge_md.py --no-images # スライド画像化をしない（既定は画像化する。soffice + pdftoppm が無ければ理由つきでスキップ）
.venv/bin/python tools/forge_guide.py template # 読みガイド雛形（既存は上書きしない）
.venv/bin/python tools/forge_guide.py verify md/flow-deck.pptx.guide.md  # 図形id引用の検証
.venv/bin/python tools/verify_fidelity.py      # 忠実度の数値（欠落・カバレッジ・余分）
.venv/bin/python tools/verify_fidelity.py --pdf  # さらに PDF 照合（soffice + pdftotext が必要。無ければ理由つきでスキップ）
.venv/bin/python tests/test_forge.py
```

`make_sample.py` を再実行すると docx/xlsx が上書きされる（内容は同じだが中身のタイムスタンプが変わる）。

## ディレクトリ

| パス | 役割 |
|---|---|
| `tools/forge_md.py`, `tools/forge/` | 忠実MD化（docx_md / docx_numbering / xlsx_md / xlsx_xml / pptx_md / pptx_model / pptx_geom / pptx_media / embedded / markup）と喪失レポート（loss） |
| `tools/forge_guide.py`, `docs/reading-guide.md` | 読みガイド雛形・図形id引用検証と、ガイド/画像転記の手順 |
| `tools/verify_fidelity.py` | 元XMLを独立に走査する忠実度検証と PDF 照合（`--pdf`） |
| `tools/make_sample*.py`, `sample/` | 架空サンプルと生成スクリプト（docx・pptx・xlsx の意地悪サンプルを含む） |
| `md/` | 変換結果一式（`_fidelity.json` は検証結果、`_loss.json` は喪失レポート） |
| `tests/test_forge.py` | 変換器・検証器のテスト（検証器が欠落/無印の追加を検出できることも確認） |
| `legacy/structured-prototype/` | 旧・構造化試作（下記） |

### 旧試作の扱い
旧版は資料を用語・業務ルール・要件・UC・確認キューに構造化する試作（検出率 8/8 を確認）。
今回の目的（資料のままMD化）とは別工程の仕事なので、**削除せず `legacy/structured-prototype/` に移した**
（`tools/{ingest,render,validate}.py`, `skill/`, `output/`, `work/`, `tests/test_tools.py`。
`ingest.py` の sample パスだけ移動に合わせて修正。`make_sample.py` と `sample/` は共用なので残置）。
別工程でシステム要件を作るとき、`md/` を入力にしてこの構造化・確認キューの考え方を再利用できる。

## 結果（2026-12-11、変換器 1.3、`verify_fidelity.py`）

| 資料 | 断片 | 欠落 | カバレッジ | 順序逆転 | 変換器の行 | 余分文字 | 採番段落 |
|---|---|---|---|---|---|---|---|
| requirements.docx | 193 | 0 | 100% | 0 | 3 | 0 | 0（記号箇条書き18） |
| numbering.docx | 30 | 0 | 100% | 0 | 7 | 0 | 15 |
| requirements.xlsx | 335 | 0 | 100% | 0 | 15 | 0 | — |
| loan-ledger.xlsx | 43 | 0 | 100% | 0 | 41 | 0 | — |
| flow-deck.pptx | 67 | 0 | 100% | （対象外） | 121 | 0 | — |
| flow.png | — | — | 検証対象外（転記） | — | — | — | — |

100% は「断片が含まれる」ことだけを示す。読み順・意味・矢印の正しさは別（DESIGN.md の限界）。
採番ラベルは XML に無い文字なので、出所コメントの申告どおりの位置にあるものだけ余分字から除いている。
**余分0は採番の正しさを意味しない**（正しさは `--pdf` の採番一致率で見る）。PDF照合（LibreOffice環境で実行、2026-12-11）: 自作 numbering.docx は採番一致 14/15
（不一致1件は lvlRestart=0 の段落で、仕様どおりリセットしない変換器と、リセットする
LibreOffice の描画差）。実物6件では requirements-template.docx 329/329・
project-plan.docx 64/64 とも採番一致100%、コメント132件は全件アンカー位置に出た。
副指標「PDFにありMDに無い行」は行分割ノイズが大きく、発見用の参考値にとどまる。

## docx: 自動採番

`word/numbering.xml` と `word/styles.xml` から段落ごとの採番ラベルを再現し（`tools/forge/docx_numbering.py`）、
段落本文の先頭に描画どおり置く。

- 出力例: 見出しは `## 1.1 目的`（見出し記号とラベルの両方）、本文は `(1) 申請者が…`、記号箇条書きは `- 備品は…`。
  ラベルと本文の区切りは suff=tab/space なら半角空白1つ、nothing なら無し。
  Markdown の順序付きリストと解釈されうる `1. …` もエスケープしない（DESIGN の「MD記法の置換は2つだけ」に従う）。
- 出所コメントの申告: `<!-- src: … | 段落12 | num="3.2" numId=5 ilvl=1 @L1 -->`。
  `@L` は出所コメント以降の行番号、表セルは `@L3C2P1`（行・列・セル内の `<br>` 区切りの何番目か）。
  記号は `bullet="\uf0b7"`、未対応書式は `num?=書式名`（ラベルは出さず `> 【変換器】採番ラベル未再現…` を置く）。
- 解決順: 直接 numPr > スタイル（pStyle → basedOn 連鎖、既定段落スタイル）の numPr。ilvl は直接 → スタイル →
  abstractNum の pStyle 紐付け → 0。numId=0 は採番なし（スタイルの採番を解除）。numStyleLink も辿る。
- カウンタは **abstractNum 単位**（同じ抽象定義を参照する num は番号を引き継ぐ）。num の startOverride は
  その numId の初使用時に適用。lvlOverride 内の lvl はレベル定義を置き換える。lvlRestart（0=リセットしない）と isLgl に対応。
  未使用の上位レベルを `%N` で参照したら、そのレベルの開始値を出す（近似）。
- カウンタ列の分け方: 本文（表セル内を含む・文書順）で1本 / 本文中テキストボックス群で1本 /
  コメント本文で1本 / ヘッダ・フッタ・脚注・文末脚注はパーツごとに1本。別ストーリーの数え方は Word/LibreOffice の
  実装依存なので、PDF照合で確かめる対象（未検証の近似）。
- 採番の無い段落は、スタイル名が「List…」でも `- ` を付けない（旧版は付けていた）。

| numFmt | 対応 |
|---|---|
| decimal, decimalHalfWidth, decimalZero, decimalFullWidth, decimalFullWidth2 | 対応 |
| decimalEnclosedCircle, decimalEnclosedCircleChinese | 1〜20（①〜⑳）のみ。21以上は未対応扱い |
| upperRoman, lowerRoman (1〜3999), upperLetter, lowerLetter (A..Z, AA, BB…) | 対応 |
| aiueo（半角ｱｲｳ）, aiueoFullWidth（アイウ）, iroha, irohaFullWidth | 文字数の範囲内のみ（46/48）。超えたら未対応扱い |
| japaneseCounting（一〜九十九） | 99 まで |
| none, bullet | 対応（none は空、bullet は `- ` と出所に記号） |
| 上記以外（ganada, chineseCounting, ideographTraditional, ordinal, cardinalText, ハングル・アラビア系、カスタム書式等） | **未対応**: ラベルを出さず変換器注記＋喪失レポートに数える |

## docx: コメントのアンカー

コメントは末尾に一括しない。`commentReference` のある段落（無ければ `commentRangeStart` の段落）の直後に置き、
`> 【変換器】コメント id=… 作者=… 日時=… 対象=段落12 対象範囲=「…」` の後にコメント本文を `> ` 引用で原文のまま出す
（対象範囲は60字で切り、全長を付記）。表内の段落なら表の直後（`対象=表3 行2列4の段落`）、空段落なら直前ブロックを示す。
本文に参照が無いものだけ末尾の `## 〔アンカー不明のコメント〕` に置く（付随パーツ内に参照がある場合はその旨を書く）。
返信関係（commentsExtended）は未対応。

## PDF照合（`verify_fidelity.py --pdf`）

LibreOffice（`soffice --headless --convert-to pdf`、専用の一時プロファイル）→ `pdftotext -layout` の描画文字を第二の正解にする。
コマンドが無い・タイムアウト（既定180秒、`--pdf-timeout`）・PDF未出力のときは `"status": "skipped"` と理由を記録し、黙って合格にしない。
結果は資料ごとに `_fidelity.json` の `pdf` キーへ（別ファイルにしないのは、XML照合と並べて読むため）。合否（終了コード）には使わない。

- 主指標 `numbering`: MDの採番つき段落ごとに「ラベル + 段落冒頭8字」が PDF の同じ行（空白除去後）にあるか。一致率と不一致例（最大10件）
- 副指標 `pdf_only`: PDFの行（空白除去後、2字以上）のうち MD 全体に無いものの行数・字数・例（最大10件）。
  ページ番号・マスタ文言・採番の取りこぼし等の発見用で、行分割・合字の癖でノイズが出る
- LibreOffice の描画は Word と一致しないことがある。不一致は切り分けの対象であって、即変換器の誤りではない

## 喪失レポート（`md/_loss.json`）

`forge_md.py` が資料ごとに、MDに写せなかったものを XML から数えて出す（MD本文には入れない。`--out` 先に書く）。
各項目は `{count, method}`。0 は「数えた範囲では無い」の意味。

| 形式 | 項目（数え方は JSON の method に記載） |
|---|---|
| docx | 画像参照（a:blip・v:imagedata）、media ファイル、OLE、動画、未対応の採番書式（書式別）、結果の無いフィールド（種類別）、アンカー不明コメント。グラフ/SmartArt は出力済み（count=参照切れ分）、グラフ埋め込みブックは未転記 |
| pptx | 画像（p:pic）、media ファイル、未接続/片側接続のコネクタ（参考に両端接続数）、未接続端点の候補あり/拮抗/なし、矢印図形の端点と未計算数、レーン未検出スライド、画像の転記済み/未転記（a:blip＋asvg:svgBlip）、SVG内<text>要素数、画像レイヤー参照、参照切れ、OLE（スライド/マスタ別）、動画・音声、マスタ/レイアウト上の非プレースホルダ文字図形。グラフ/SmartArt は docx と同じ |
| xlsx | 画像、media ファイル、OLE、ハイパーリンク先、スレッドコメント、行・列既定書式の solid 塗り、solid 以外のパターン塗り、RRGGBBに解決できない塗り、拡張（x14）の条件付き書式。解消済み項目（空セル塗り・標準＋x14の検証・標準の条件付き書式・印刷タイトル・描画図形の文字・グラフ/SmartArt）は count=未出力数、出力済み件数は内訳 |

## PPTサンプル（意地悪）と取得状況

| 仕込み | 結果 |
|---|---|
| スイムレーン4本の業務フロー | 取れた: レーンを幾何検出し、図形に「中心点がレーン『X』内」と付記 |
| 接続コネクタ（始点/終点が図形に接続） | 取れた: `A → B`、双方向 `⇔`、向きが逆のコネクタ |
| 未接続コネクタ・矢印オートシェイプ | 取れた: 「未接続」「コネクタではない」と明記。端点ごとに候補を距離つきで記載（拮抗も明記。接続ではない） |
| 画像3件（同じ画像2配置・回転した下矢印） | 取れた: メディア2件に抽出、参照箇所・代替テキスト・転記置き場を記載。画像内文字は転記工程 |
| 吹き出しが本文を隠す | 取れた: 本文は欠落せず出力し、覆う図形・重なり率・塗り有無を付記 |
| 非表示図形 / 画面外 / 白文字 | 取れた: 本文を出力し、hidden・領域外・文字色を付記 |
| 2段入れ子グループ | 取れた: 座標変換して展開、`グループ入れ子=id12>id13` |
| 確認中マーカー・赤字注記 | 取れた: 文字と塗り/文字色を事実として付記（意味づけはしない） |
| スピーカーノート・表（結合セルあり）・複数スライド | 取れた |

**この合成サンプル自体には入れられなかった/取れない意地悪**: 吹き出しの「指し先」(adj値)の解析、SmartArt、グラフ、埋め込みOLE（この3つは後述の実物追加検証2と手組みXMLテストで別途検証）、
画像内の文字（抽出と転記の接続までは実装。転記自体はエージェント工程）、アニメーション順、コネクタ経路（折れ線の途中点）、マスタ/レイアウト上の文言、
取り消し線/色だけで表す意味（取り消し線は検出するが色の意味は解釈しない）。
フロー矢印が「近くに置いただけ」か「意図した接続か」は、接続情報が無い限り判断しない。
サンプル生成は python-pptx で作った合成ファイルで、実際のPowerPoint保存物とはXMLの癖が違う可能性がある。
別バージョンのPowerPoint/Keynote由来のファイルでは未検証。

### 読み順の既知の不具合（サンプルで実際に起きたもの）
- スライド2: 非表示・画面外・白文字のテキストが「レーン外」に分類され、フローより**先**に出る
  （レーン外を最初に出す仕様のため。内容は欠落していないが、読み手には先頭に見える）
- スライド3: 「返却完了を記録」の中心がレーン枠の外（最下レーンより下）にあり、レーン外としてタイトルの直後、
  フロー本体より先に出る
- レーン所属は中心点判定のため、レーンを跨ぐ大きな図形や矢印は1レーンにだけ付く（矢印の所属レーンに意味は無い）
- 位置から読み順を決めるのは近似。フローの順序は矢印の接続事実を正とする

## pptx: 矢印候補・読みガイド・画像転記（第2段）

実測と判断の詳細は [docs/stage2-pptx-2026-12-11.md](docs/stage2-pptx-2026-12-11.md)、
手順は [docs/reading-guide.md](docs/reading-guide.md)。

- 未接続端点の候補: 閾値0.35インチ以内を距離つきで「候補（接続ではない）」、1位との
  距離差0.05インチ以内が2つ以上なら拮抗として並べる。内部（境界上を含む）は距離0と明記。背景的な
  大矩形・全体を囲む枠・非表示・コネクタ・グループ外枠は除き、文字なし図形・画像・表は含める。
  端点は反転→回転で計算（回転コネクタの接続済み端点17件が距離最大2.598→全件0で確認）。
  実物 identity: 未接続コネクタ端点114件（候補あり100/拮抗19/なし14）。目視27件では
  候補あり25件中20件が正しそう、5件が怪しい（区切り線・ラベル図形）。
- スイムレーン条件は広げなかった。実物2件に枠図形のレーンは無く、列は見出し帯・
  表の格子・パネルだった（文字なし幅70%以上の矩形は identity で3件だけ）。
  区切りは読みガイドの目視の解釈に任せ、未検出スライド数は喪失レポートにだけ数える。
- 読みガイド: `forge_guide.py template` が機械的部分とエージェント記入欄を分けた雛形を出し
  （既存は上書きしない）、`verify` は `[スライドN 図形id=X]` 引用の実在と引用漏れだけを見る。
- 画像: スライド上の p:pic の表示用参照（a:blip と Office SVG 拡張 asvg:svgBlip。両方あれば
  両方）を `md/media/<資料名>/` にハッシュ名で抽出（同じバイト列は1件）。a14:imgLayer は
  記録・計数のみ、SVG 内 <text> は件数だけ（本文は次段課題）。転記は `*.transcript.md` に
  エージェントが書き、正本には有無とパスだけ出る。実物 identity は187配置（PNG 136配置/79種＋
  SVG 51配置/26種）で一意メディア105件・抽出105件（当初の79件は svgBlip 漏れで訂正）。

## xlsx: 空セル塗り・テーマ色・データ検証・条件付き書式（2026-12-11）

書式・検証等は XML 直読み（`tools/forge/xlsx_xml.py`）。設計は DESIGN.md。

- 値なし solid 塗りはシート末尾に色ごとの矩形集約（結合起点は結合範囲つき、結合内は別）。
  空文字列セルを含むのが要点で、実物 wbs.xlsx は旧計数124件 → **902件**（空文字列778件）。
  3行・160範囲に集約され、MDは 96,367 → 99,026 バイト（+2.8%）。worksheet.xlsx は99件が6行。
  セルごとの tint 併記は wbs で約19KBと増分の大半だったため、元値は冒頭の凡例に1回だけ置く。
- テーマ色は近似 RRGGBB＋元値（例: `背景DAE3F3 = theme8 tint=0.79998168889431442`）。
  印刷タイトル（wbs 1件）と印刷範囲・定義名も出す。
- データ検証は worksheet の34件（list 12件＋入力メッセージのみ22件）を、選択肢・
  記入例を含むメッセージごと原文引用。検証器の断片は 147 → 227 件になり欠落0・余分0。
  MDが 16,497 → 39,493 バイトに増えた大半は、この隠れていた原文そのもの。
- 条件付き書式はルール・式・dxf の塗り/文字色を出すが評価しない。実物2件には
  条件付き書式もセルコメントも無かったため、改行コメント含め自作サンプル
  （loan-ledger.xlsx を拡張）でのみ検証済み。未対応は行・列既定書式だけの塗り、
  パターン塗り、拡張（x14）の条件付き書式、スレッドコメント、リンク先
  （いずれも喪失レポートに数える。x14検証と描画上の文字は後述の実物追加検証2で出力済み）。実物6件は全件欠落0・余分0を再確認。

## スライド画像化
既定で `soffice`（LibreOffice）と `pdftoppm` により `md/slide-images/` にスライド画像と PDF を生成し、
MD からは相対パス（`slide-images/flow-deck-N.png`）で参照する。`--no-images` で止められる。
- LibreOffice 環境で実行確認済み（自作6枚生成、忠実度100%維持）
- コマンドが無い環境では MD に「未生成（理由）」と明記して続行する
- 生成枚数がスライド数と食い違う場合（非表示スライド等）は対応付けを中止する

## グラフ・SmartArt・OLE・描画文字（2026-12-11、実物追加検証2）

詳細は [docs/real-world-validation2-2026-12-11.md](docs/real-world-validation2-2026-12-11.md)。
石川県・IPA・国交省・島根大学の公開物5件＋ Apache POI テストコーパス6件を検証し、
断片定義を広げた上で全件欠落0・余分0（前回6件も再確認）。

- グラフは標準（c:）と ChartEx（cx:）の両方。旧喪失レポートは ChartEx を数え落としていた
  （実物6グラフを4件と報告）。タイトル等の段落・参照式・キャッシュ値（idx・formatCode つき）を
  XML 文字列のまま出し、埋め込みブックは未転記として数える。軸目盛り等の描画文字列は出さない。
- SmartArt はデータパーツの図形テキストと接続 id 関係（描画パーツはコピーのため件数だけ）。
  OLE は progId・パーツ・ハッシュだけ記録し中身は未転記。自治体フロー図の think-cell OLE
  （graphicFrame 内 AlternateContent）と xlsx OLE の数え落としを直した。
- xlsx 描画図形の文字（国交省様式で段落34）と拡張（x14）データ検証22件を出力。
  数値は XML の `v` 文字列そのまま（float 経由で大きな数の桁が変わっていた）。
- 検証器の誤判定3件も修正: 日付らしい文字列セルの誤削除、貪欲な部分一致の誤消費、
  数式中の座標のセル誤認。業務資料での SmartArt/グラフ出現頻度は未測定のまま
  （公開物では見つからず、POI コーパスで機能だけ検証）。

## 次の一手
1. 読みガイドを実資料の全スライドで書いて、別工程（システム要件定義）の入力として使えるか評価する
2. スレッドコメント・拡張（x14）条件付き書式・ハイパーリンク先を含む実物の追加収集
3. 資料間の矛盾などの「気づき」を別ファイル `*.notes.md` として出す別工程の設計
