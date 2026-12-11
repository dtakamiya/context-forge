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
.venv/bin/python tools/forge_md.py             # sample/ -> md/<資料名>.md
.venv/bin/python tools/forge_md.py --images    # さらに pptx をスライド画像化（soffice + pdftoppm が必要）
.venv/bin/python tools/verify_fidelity.py      # 忠実度の数値（欠落・カバレッジ・余分）
.venv/bin/python tests/test_forge.py
```

`make_sample.py` を再実行すると docx/xlsx が上書きされる（内容は同じだが中身のタイムスタンプが変わる）。

## ディレクトリ

| パス | 役割 |
|---|---|
| `tools/forge_md.py`, `tools/forge/` | 忠実MD化（docx_md / xlsx_md / pptx_md / pptx_model / markup） |
| `tools/verify_fidelity.py` | 元XMLを独立に走査する忠実度検証 |
| `tools/make_sample*.py`, `sample/` | 架空サンプルと生成スクリプト（pptx・xlsx の意地悪サンプルを含む） |
| `md/` | 変換結果一式（`_fidelity.json` は検証結果） |
| `tests/test_forge.py` | 変換器・検証器のテスト（検証器が欠落/無印の追加を検出できることも確認） |
| `legacy/structured-prototype/` | 旧・構造化試作（下記） |

### 旧試作の扱い
旧版は資料を用語・業務ルール・要件・UC・確認キューに構造化する試作（検出率 8/8 を確認）。
今回の目的（資料のままMD化）とは別工程の仕事なので、**削除せず `legacy/structured-prototype/` に移した**
（`tools/{ingest,render,validate}.py`, `skill/`, `output/`, `work/`, `tests/test_tools.py`。
`ingest.py` の sample パスだけ移動に合わせて修正。`make_sample.py` と `sample/` は共用なので残置）。
別工程でシステム要件を作るとき、`md/` を入力にしてこの構造化・確認キューの考え方を再利用できる。

## 結果（2026-12-11、`verify_fidelity.py`）

| 資料 | 断片 | 欠落 | カバレッジ | 順序逆転 | 変換器の行 | 余分文字 |
|---|---|---|---|---|---|---|
| requirements.docx | 193 | 0 | 100% | 0 | 3 | 0 |
| requirements.xlsx | 335 | 0 | 100% | 0 | 10 | 0 |
| loan-ledger.xlsx | 28 | 0 | 100% | 0 | 6 | 0 |
| flow-deck.pptx | 66 | 0 | 100% | （対象外） | 93 | 0 |
| flow.png | — | — | 検証対象外（転記） | — | — | — |

100% は「断片が含まれる」ことだけを示す。読み順・意味・矢印の正しさは別（DESIGN.md の限界）。

## PPTサンプル（意地悪）と取得状況

| 仕込み | 結果 |
|---|---|
| スイムレーン4本の業務フロー | 取れた: レーンを幾何検出し、図形に「中心点がレーン『X』内」と付記 |
| 接続コネクタ（始点/終点が図形に接続） | 取れた: `A → B`、双方向 `⇔`、向きが逆のコネクタ |
| 未接続コネクタ・矢印オートシェイプ | 取れた: 「未接続」「コネクタではない」と明記。近接図形は「接続ではない」で参考記載 |
| 吹き出しが本文を隠す | 取れた: 本文は欠落せず出力し、覆う図形・重なり率・塗り有無を付記 |
| 非表示図形 / 画面外 / 白文字 | 取れた: 本文を出力し、hidden・領域外・文字色を付記 |
| 2段入れ子グループ | 取れた: 座標変換して展開、`グループ入れ子=id12>id13` |
| 確認中マーカー・赤字注記 | 取れた: 文字と塗り/文字色を事実として付記（意味づけはしない） |
| スピーカーノート・表（結合セルあり）・複数スライド | 取れた |

**作れなかった/取れない意地悪**: 吹き出しの「指し先」(adj値)の解析、SmartArt、グラフ、埋め込みOLE、
画像内の文字、アニメーション順、コネクタ経路（折れ線の途中点）、マスタ/レイアウト上の文言、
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

## スライド画像化
`soffice`（LibreOffice）と `pdftoppm` のある環境で `--images` を実行すると、`md/slide-images/` に
スライド画像（PNG 5枚）と PDF を生成し、MD からは相対パス（`slide-images/flow-deck-N.png`）で参照する。
- LibreOffice 環境で実行確認済み（5枚生成、忠実度100%維持）
- Mac 単体（soffice なし）では画像は未生成。MD には「未生成（理由）」と明記される
- 画像化の経路は LibreOffice 環境での実行で確認済み。Mac 単体ではコマンド有無の分岐と失敗時スキップのみテスト

## 次の一手
1. スライド画像（`md/slide-images/`）とMDを見比べて読み順の質を評価する
2. 実際のPowerPoint保存物（社外に出せる汚い資料）で pptx の座標・グループ・コネクタを検証する
3. 資料間の矛盾などの「気づき」を別ファイル `*.notes.md` として出す別工程の設計
