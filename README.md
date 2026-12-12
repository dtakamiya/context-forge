# context-forge — 業務資料の忠実MD化

業務要件定義の資料（docx / xlsx / pptx / pdf / png）を、**資料のまま** Markdown にする。
解釈・要約・言い換えはしない。システム要件定義はそのMDを元に別工程で行う。
矛盾や表記ゆれも直さず残し、読みの解釈は読みガイド、画像の文字は転記ファイルに分ける。

実資料の前に [docs/limitations.md](docs/limitations.md) を読むこと
（「欠落0」の正確な意味、未対応、信頼できない資料の扱いの正本）。

## 導入

前提: Git、Python 3.9 以上。スライド画像化と描画照合（`verify --pdf`）には
LibreOffice（`soffice`）と poppler（`pdftoppm` / `pdftotext`）も要るが、
無くても変換と検証はでき、理由が結果に残る。
Windowsは実機未検証（`context-forge.cmd` と注意点は
[docs/practical-trial.md](docs/practical-trial.md)）。

```bash
git clone https://github.com/dtakamiya/context-forge.git
cd context-forge
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
.venv/bin/python tests/test_forge.py   # 129 passed が出れば導入できている
```

## 基本の使い方

```bash
./context-forge convert --src <資料フォルダ> --out <出力フォルダ>
./context-forge verify  --src <資料フォルダ> --md <出力フォルダ>
./context-forge guide template --src <資料フォルダ> --md <出力フォルダ>
./context-forge guide verify <出力>/<相対パス>.pptx.guide.md
./context-forge <コマンド> --help
```

- `--src` はフォルダ（既定でサブフォルダまで再帰し、構造を保って出力）か単一ファイル。
  直下のみは `--no-recursive`（検証・ガイドでも揃える）。
- 変換は既定で増分。資料・転記・ツール・設定が変わっていない資料は再利用する。
  全件やり直しは `--full`。出力先は資料フォルダと1対1にすること。
- 未対応形式・隠しファイル等は理由つきで対象外に数え、壊れたファイルや
  未確定の変更履歴つき docx は1件の失敗として残りを続行する。
  終了コードは 0=成功 / 1=失敗・不備あり / 2=使い方・入力の誤り。
- 変更履歴つき docx は自動で承諾・却下しない。人間が履歴を解消してから再変換する。
- スライド画像化を止めるのは `--no-images`（埋め込み画像の抽出は止まらない）。
- 引数を省略すると同梱の架空サンプル `sample/` → `md/` を処理する。

## 出力の見方

まず `<出力>/_index.md`（機械生成の目次）を見る。資料ごとの状態、正本・ガイド・
画像へのリンク、転記状況、喪失の要点、人間の判断待ちと、正本から機械的に抜いた
手がかり（冒頭・見出し・シート名・スライド題名・しおり等。切り詰めありで、
要約でも題名の判定でもない）がまとまっている。

| 出力 | 内容 |
|---|---|
| `<相対パス>.md` | 正本。機械的な文字起こしで、手で直さない |
| `_index.md` | 人間向け索引（正本ではない） |
| `_loss.json` | 写せなかったものの件数。0 は「数えた範囲では無い」 |
| `_convert-report.json` | 変換・対象外・失敗の記録と理由 |
| `_fidelity.json` | `verify` の結果（欠落・余分・状態・画像・容器） |
| `_image-priority.md` / `.json` | 画像転記の優先順位表。スコアは重要さの判定ではない |
| `*.guide.md` | PPTの読みガイド。機械的部分とエージェント記入欄を分ける |
| `media/`、`slide-images/` | 抽出画像・単独PNGの元画像コピーとスライド画像。転記は `*.transcript.md` に書いて再変換 |

検証器は元資料を独立に走査し、定義した断片の欠落・余分、状態注記、画像、
容器（スライド・シート・パーツ等の置き場所）を見る。ただし「欠落0・余分0」は
その定義の範囲だけを示し、読み順・矢印の意味・画像内文字の正しさは含まない。

## Claude Code スキル

`skills/context-forge/` に、資料フォルダを渡されたエージェントが変換 → 検証 →
喪失確認 → 読みガイド・転記の判断 → 報告まで進める手順と、変換済みMDから
ID・項目等を全部列挙する網羅抽出の手順がある。

```bash
# プロジェクトだけに置く場合（推奨）
mkdir -p <プロジェクト>/.claude/skills
cp -R skills/context-forge <プロジェクト>/.claude/skills/

# 全プロジェクトで使う場合
mkdir -p ~/.claude/skills
cp -R skills/context-forge ~/.claude/skills/
```

コピーした場合はリポジトリの場所（スキル内の `$CF`）が分かるように依頼に含める。
リポジトリを更新したらコピー側も更新すること（版ずれに注意）。

## 限界の要点

- pptx コメント本文、スレッドコメント、拡張条件付き書式など未対応が残る
  （件数は喪失レポートに出る）。
- PDF は座標つき描画行が正本で、表構造と読み順は保証しない。OCR は無く、
  スキャンPDFは失敗として明示する。
- 読みガイドはスライド画像が無いと書かない。LibreOffice / poppler の無い環境では、
  導入する、画像のある環境で変換して持ち込む、未記入のままにする、のいずれか。
- 容器の中の段落・セル・図形単位の入れ替え、安定ID・差分追随、資料間矛盾の
  自動検出は対象外。
- 信頼できない資料は `--no-images` で変換し `--pdf` を避ける。詳しくは limitations。

## 詳細文書

- [DESIGN.md](DESIGN.md) — 設計判断の正本
- [docs/limitations.md](docs/limitations.md) — 限界と既知の不具合の正本
- [docs/details.md](docs/details.md) — CLIの細部、形式ごとの仕様、移行メモ、サンプル結果
- [docs/reading-guide.md](docs/reading-guide.md) — 読みガイドと画像転記の手順
- [docs/practical-trial.md](docs/practical-trial.md) — 実務試用の手順書（環境別の導入、
  小さく試す順序、件数と種別だけの匿名レポート `trial-report`、持ち帰りチェック表）
- `docs/*-2026-12-*.md` — 段ごとの実測・独立検証の記録

同梱サンプルは完全な架空（社内備品貸出）で、実資料は使っていない。
旧・構造化試作は `legacy/structured-prototype/` にある（詳細は docs/details.md）。
