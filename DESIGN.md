# context-forge 設計（1枚）

AI駆動開発のための「要件資料コンテキスト化ツール」試作。

## 目的

cc-sdd / Spec Kit のような仕様駆動開発ツールは、綺麗に構造化された入力を前提にしている。
しかし現場の入力は Word・Excel・画像（図）であり、帳票レイアウト、セル結合、資料間の矛盾、
曖昧表現が混ざっている。context-forge はその**前段**を埋める:

> 現場資料 → 出所つき・構造化済み・曖昧さ分離済みのコンテキスト → 仕様駆動開発ツール / コーディングエージェント

「変換」ではなく「コンテキスト化」が核心。Word→Markdown 変換だけなら既存品で足りる。

## 原則

1. **原文とAI解釈を混ぜない。** 取り込み層は原文忠実な中間表現のみ。解釈は構造化層で、
   必ず原文ブロックへの参照（出所）つきで行う。
2. **出所のない要件を作らない。** すべての構造化項目は 1 件以上の `SRC-` ブロックを参照する。
   エージェントの推測は要件にせず、確認キュー（`Q-`）に入れる。
3. **曖昧さは決めない。** 矛盾・欠け・曖昧表現・用語ゆれは勝手に解決せず `Q-` として分離し、
   関係する原文と選択肢を添えて人間に返す。
4. **機械で検証できることは機械で。** ID一意性、出所の実在、参照切れ、未参照原文、
   確認キューの集計はスクリプトで検証する。意味の判断だけをエージェントに任せる。
5. **LLM APIを直接呼ばない。** 構造化ステップは Claude Code 等のエージェントが
   `skill/SKILL.md` に従って実行する。ツール側にキーも課金も持たない。

## パイプライン

```
sample/ (docx, xlsx, png)
  │  tools/ingest.py        … 機械的・原文忠実
  ▼
work/intermediate.json      … SRC- ブロック列（出所つき）
work/image-transcript.md    … 画像はエージェント視覚読み取りの転記（別扱い、下記）
  │  エージェント（skill/SKILL.md） … 意味の構造化
  ▼
output/structured.json      … 正本（TERM/BR/REQ/UC/Q）
  │  tools/render.py / tools/validate.py … 機械的
  ▼
output/*.md + output/context-pack/   … 人間用とエージェント用
```

## 入力

| 形式 | 取り込み方 | 出所（locator） |
|---|---|---|
| docx | python-docx。見出し階層・段落・表を文書順に | ファイル名 / 見出しパス / 段落・表番号 |
| xlsx | openpyxl。シートごとに非空セルを行単位で、結合範囲を明記 | ファイル名 / シート名 / セル範囲 |
| 画像 (png) | OCR前提にしない。エージェントが視覚読み取りして転記ファイルを作り、それを入力として受ける | ファイル名 / 図中の要素名 |

画像を「転記ファイル経由」にする理由: 図の意味（矢印・分岐・条件）はOCRの文字列列では
失われる。視覚読み取りできるエージェントがいる前提の方が実務に合う。転記は解釈を含みうるため、
原文層とは分け、転記であることを明記する。

## 中間表現（work/intermediate.json）

```json
{"blocks": [
  {"id": "SRC-DOCX-0001", "file": "requirements.docx", "kind": "paragraph|heading|table|row",
   "locator": "見出しパス / 段落12", "heading_path": ["1. 概要"], "text": "原文そのまま",
   "cells": [["..."]], "merged": ["A1:F1"]}
]}
```

`text` は原文のまま（正規化・要約しない）。表・行は `cells` も保持する。

## IDルール

| 接頭辞 | 対象 | 例 |
|---|---|---|
| `SRC-` | 原文ブロック（取り込みが機械付与） | `SRC-DOCX-0007`, `SRC-XLSX-0031`, `SRC-IMG-0002` |
| `TERM-` | 用語 | `TERM-01` |
| `BR-` | 業務ルール | `BR-01` |
| `REQ-` | 要件（機能/非機能は `category` で） | `REQ-01` |
| `UC-` | ユースケース | `UC-01` |
| `Q-` | 確認キュー（矛盾/欠け/曖昧/用語ゆれ） | `Q-01` |

IDは安定させる（並び替えで振り直さない）。廃止は削除でなく `status: dropped`。

## 構造化出力（output/structured.json が正本）

各項目共通: `id`, `title`, `body`, `sources: [SRC-...]`, `refs: [他項目ID...]`（任意）

- `terms[]`: `definition`, `aliases[]`
- `rules[]`: 業務ルール。条件と帰結を分けて書く
- `requirements[]`: `category: functional|nonfunctional`
- `usecases[]`: Cockburn fully dressed ベース。`primary_actor`, `preconditions[]`,
  `main_flow[]`, `alternatives[]`, `postconditions[]`, `acceptance[]`（Given/When/Then）。
  **各ステップに `actor` を必須**とし、人間の作業か、どのマイクロサービスの処理かを明示する
  （例: `{"actor": "human:申請者", ...}` / `{"actor": "service:貸出サービス", ...}`）
- `questions[]`: `type: 矛盾|欠け|曖昧|用語ゆれ`, `detail`, `options[]`（ありうる解釈）、
  `sources[]`（関係する原文すべて）

Markdown（用語集・業務ルール・要件一覧・ユースケース・確認キュー）と
エージェント用コンテキストパックは `tools/render.py` が structured.json から生成する。
手で二重管理しない。

## 検証（tools/validate.py）

- ID重複 0 / ID形式
- すべての `sources` が intermediate に実在し、空でない（出所のない要件 0）
- `refs` の参照切れ 0
- ユースケース全ステップに actor がある
- 未参照の原文ブロック一覧（読み落としの検出材料。0でなくてよいが説明可能であること）
- 確認キューの種類別集計
- ground truth があれば検出率（試作の評価用。本番入力には存在しない）

## 試作でやらないこと

- 実資料の取り扱い（架空サンプルのみ）、LLM API呼び出し、GUI、差分更新（資料改訂への追随）、
  cc-sdd / Spec Kit 形式への直接エクスポート（コンテキストパックの形を見てから判断）
