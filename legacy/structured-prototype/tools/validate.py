#!/usr/bin/env python3
"""structured.json の機械検証。意味の正しさは見ない（それはレビューの仕事）。

- ID重複 / 形式
- 出所のない項目 0、sources の実在
- refs の参照切れ 0
- ユースケース全ステップに actor
- 未参照原文ブロックの一覧
- 確認キューの種類別集計
- --ground-truth を渡すと検出率（Q の文面にキーワードが含まれるか。粗い近似）
"""
import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SECTIONS = ["terms", "rules", "requirements", "usecases", "questions"]
ID_RE = re.compile(r"^(TERM|BR|REQ|UC|Q)-\d{2,}$")


def validate(intermediate: dict, structured: dict) -> dict:
    src_ids = {b["id"] for b in intermediate["blocks"]}
    items = [it for s in SECTIONS for it in structured.get(s, [])]
    ids = [it["id"] for it in items]
    errors = []

    for dup, n in Counter(ids).items():
        if n > 1:
            errors.append(f"ID重複: {dup} x{n}")
    id_set = set(ids)
    referenced_src = set()
    for it in items:
        if not ID_RE.match(it["id"]):
            errors.append(f"ID形式: {it['id']}")
        sources = it.get("sources") or []
        if not sources:
            errors.append(f"出所なし: {it['id']}")
        for s in sources:
            referenced_src.add(s)
            if s not in src_ids:
                errors.append(f"出所が実在しない: {it['id']} -> {s}")
        for r in it.get("refs") or []:
            if r not in id_set:
                errors.append(f"参照切れ: {it['id']} -> {r}")
    for uc in structured.get("usecases", []):
        steps = list(uc.get("main_flow", []))
        for alt in uc.get("alternatives", []):
            steps += alt.get("steps", [])
        for i, st in enumerate(steps, 1):
            if not st.get("actor"):
                errors.append(f"actorなしステップ: {uc['id']} #{i} {st.get('step', '')[:30]}")
            elif not re.match(r"^(human|service):", st["actor"]):
                errors.append(f"actor形式: {uc['id']} #{i} {st['actor']}")

    unreferenced = [b for b in intermediate["blocks"] if b["id"] not in referenced_src]
    return {
        "errors": errors,
        "counts": {s: len(structured.get(s, [])) for s in SECTIONS},
        "question_types": dict(Counter(q.get("type", "?") for q in structured.get("questions", []))),
        "src_total": len(src_ids),
        "src_referenced": len(referenced_src & src_ids),
        "unreferenced": [
            {"id": b["id"], "locator": b["locator"], "text": b["text"][:80]} for b in unreferenced
        ],
    }


def detection_rate(structured: dict, ground_truth: list) -> dict:
    """Q 全体の文面に ground truth のキーワードが何個含まれるかで近似判定する。

    1件のQが複数GTに当たる誤判定を避けるため、GTごとに最もキーワードが
    一致するQを選び、半数以上一致で検出とみなす。最終判定は人間が目視で。
    """
    qs = structured.get("questions", [])
    q_texts = {
        q["id"]: " ".join(str(q.get(k, "")) for k in ("title", "detail", "body"))
        + " " + " ".join(q.get("options", []))
        for q in qs
    }
    results = []
    for gt in ground_truth:
        kws = gt.get("keywords", [])
        best, best_hits = None, []
        for qid, text in q_texts.items():
            hits = [k for k in kws if k in text]
            if len(hits) > len(best_hits):
                best, best_hits = qid, hits
        results.append({
            "gt": gt["id"], "type": gt.get("type"),
            "detected": bool(kws) and len(best_hits) * 2 >= len(kws),
            "matched_q": best if best_hits else None,
            "hits": best_hits, "keywords": kws,
        })
    return {
        "detected": sum(r["detected"] for r in results),
        "total": len(results),
        "results": results,
    }


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--ground-truth", type=Path)
    args = ap.parse_args()
    intermediate = json.loads((ROOT / "work/intermediate.json").read_text(encoding="utf-8"))
    structured = json.loads((ROOT / "output/structured.json").read_text(encoding="utf-8"))
    report = validate(intermediate, structured)
    if args.ground_truth:
        gt = json.loads(args.ground_truth.read_text(encoding="utf-8"))
        if isinstance(gt, dict):
            gt = gt.get("issues") or gt.get("ground_truth") or list(gt.values())[0]
        report["detection"] = detection_rate(structured, gt)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if report["errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
