#!/usr/bin/env python3
"""structured.json（正本）から人間用Markdownとエージェント用コンテキストパックを生成。"""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def src_line(it, blocks):
    parts = []
    for s in it.get("sources", []):
        b = blocks.get(s)
        parts.append(f"`{s}`（{b['file']} / {b['locator']}）" if b else f"`{s}`（不明）")
    return "- 出所: " + "、".join(parts)


def refs_line(it):
    return f"- 関連: {', '.join(it['refs'])}\n" if it.get("refs") else ""


def section(items, blocks, extra=lambda it: ""):
    out = []
    for it in items:
        out.append(f"## {it['id']} {it.get('title', '')}\n")
        if it.get("body"):
            out.append(it["body"] + "\n")
        out.append(extra(it))
        out.append(src_line(it, blocks))
        out.append(refs_line(it))
    return "\n".join(x for x in out if x)


def render_usecases(ucs, blocks):
    out = []
    for uc in ucs:
        out.append(f"## {uc['id']} {uc.get('title', '')}\n")
        out.append(f"- 主アクター: {uc.get('primary_actor', '')}")
        if uc.get("secondary_actors"):
            out.append(f"- 副アクター: {', '.join(uc['secondary_actors'])}")
        out.append(f"- 目的: {uc.get('body', '')}")
        out.append("\n**事前条件**\n" + "\n".join(f"- {x}" for x in uc.get("preconditions", [])))
        out.append("\n**基本フロー**（各ステップ: 人間の作業か、どのマイクロサービスの処理か）\n")
        out.append("| # | 担当 | ステップ |\n|---|---|---|")
        for i, st in enumerate(uc.get("main_flow", []), 1):
            out.append(f"| {i} | {st['actor']} | {st['step']} |")
        for alt in uc.get("alternatives", []):
            out.append(f"\n**代替フロー: {alt.get('name', '')}**\n")
            out.append("| # | 担当 | ステップ |\n|---|---|---|")
            for i, st in enumerate(alt.get("steps", []), 1):
                out.append(f"| {i} | {st['actor']} | {st['step']} |")
        out.append("\n**事後条件**\n" + "\n".join(f"- {x}" for x in uc.get("postconditions", [])))
        if uc.get("acceptance"):
            out.append("\n**受け入れシナリオ**\n")
            for a in uc["acceptance"]:
                out.append(f"- Given {a['given']} / When {a['when']} / Then {a['then']}")
        out.append("\n" + src_line(uc, blocks))
        out.append(refs_line(uc))
    return "\n".join(out)


def main():
    intermediate = json.loads((ROOT / "work/intermediate.json").read_text(encoding="utf-8"))
    s = json.loads((ROOT / "output/structured.json").read_text(encoding="utf-8"))
    blocks = {b["id"]: b for b in intermediate["blocks"]}
    out = ROOT / "output"
    pack = out / "context-pack"
    pack.mkdir(parents=True, exist_ok=True)

    files = {
        "glossary.md": "# 用語集\n\n" + section(
            s.get("terms", []), blocks,
            lambda it: (f"- 別名: {', '.join(it['aliases'])}\n" if it.get("aliases") else "")),
        "business-rules.md": "# 業務ルール\n\n" + section(s.get("rules", []), blocks),
        "requirements.md": "# 要件一覧\n\n" + section(
            s.get("requirements", []), blocks,
            lambda it: f"- 分類: {it.get('category', '')}\n"),
        "usecases.md": "# ユースケース\n\n" + render_usecases(s.get("usecases", []), blocks),
        "questions.md": "# 曖昧さ・確認キュー\n\n"
        "勝手に決めていない事項。回答が決まるまで、関係する要件は未確定として扱う。\n\n"
        + section(s.get("questions", []), blocks,
                  lambda it: f"- 種類: {it.get('type', '')}\n"
                  + (f"- ありうる解釈: {' / '.join(it['options'])}\n" if it.get("options") else "")),
    }
    for name, body in files.items():
        (out / name).write_text(body.rstrip() + "\n", encoding="utf-8")

    services = sorted({
        st["actor"].split(":", 1)[1]
        for uc in s.get("usecases", [])
        for st in uc.get("main_flow", []) + [x for a in uc.get("alternatives", []) for x in a.get("steps", [])]
        if st.get("actor", "").startswith("service:")
    })
    (pack / "CLAUDE.md").write_text(f"""# {s.get('system', '対象システム')} — エージェント用コンテキスト

このファイルは context-forge が現場資料（Word/Excel/図）から生成した雛形。
正本は `../structured.json`。原文は `../../work/intermediate.json` の `SRC-` ブロック。

## 読む順番

1. `../glossary.md` — 用語はここに統一する。別名を新規に作らない
2. `../business-rules.md` — 業務ルール。実装の条件分岐はここを根拠にする
3. `../requirements.md` / `../usecases.md` — 担当する範囲
4. `../questions.md` — **未確定事項。ここにある点は推測で実装しない。** 関係する実装は
   回答待ちとして分離し、勝手に決めた場合はその旨を明記する

## マイクロサービス（ユースケースの担当から抽出）

{chr(10).join(f'- {x}' for x in services) or '- （未抽出）'}

## ルール

- 要件・ルールには必ず ID（REQ-/BR-/UC-）で言及する。IDのない仕様を新造しない
- 資料にない数値・期限・上限を補わない。欠けは `Q-` として報告する
- 出所（SRC-）まで遡れば原文が確認できる。解釈に迷ったら原文を読む
""", encoding="utf-8")
    (pack / "README.md").write_text(
        "# コンテキストパック\n\n`CLAUDE.md` が入口。cc-sdd / Spec Kit へ渡す場合は、"
        "確定済み（questions.md に関係しない）要件から仕様を起こすこと。\n", encoding="utf-8")
    print("rendered:", ", ".join(files), "+ context-pack/CLAUDE.md")


if __name__ == "__main__":
    main()
