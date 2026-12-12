"""人間向け索引（<出力>/_index.md）。変換のたびに機械生成する目次。

出力が数百ファイルになっても、資料ごとの状態・正本・ガイド・画像と転記・
喪失の要点・人間の判断待ちを1枚から辿れるようにする。これは目次であって
正本ではない。資料の内容は、探索用の機械的な手がかり（正本にある文字列を
出所ラベルつきで抜いた切り詰めありの抜粋。forge/index_clues.py）以外は写さない。
実行時刻や再利用の有無は書かない（同じ入力では増分でも全件でも同じ索引）。
検証（verify）の結果も入れない: 変換後に古くなりうるものを索引が
現在の事実のように見せないため（検証は _fidelity.json を直接読む）。
"""
from __future__ import annotations

import re
from pathlib import Path
from urllib.parse import quote

from .markup import cell_text

INDEX_NAME = "_index.md"
GUIDE_MARKER = re.compile(r"<!-- forge-guide source-sha256: ([0-9a-f]{64}) -->")
_AGENT = re.compile(r"<!-- forge:agent slide=(\d+) -->(.*?)<!-- /forge:agent -->", re.S)
_COMMENT = re.compile(r"<!--.*?(?:-->|\Z)", re.S)

_FAILED_TODO = {
    "tracked_changes": "変更履歴の承諾/却下を人間が決めて履歴を解消する",
    "password_protected": "パスワードを解除した写しを用意する",
    "no_text_layer": "テキスト層が無い。画像転記か OCR 済みの写しが要る（白紙なら写すものが無い）",
}


def guide_status(out: Path, rel: str, source_sha256) -> dict:
    """ガイドの有無と、どの版の資料に対して書かれたか。

    雛形は生成時の資料 sha256 を持つ（pptx_guide）。資料が変わっていれば
    ガイドは消さず・直さず「古い」と明示する（解釈の更新はエージェント工程）。
    印の無い旧雛形は版が分からないので、合っているとも古いとも言わない。
    """
    p = out / (rel + ".guide.md")
    if not p.is_file():
        return {"exists": False}
    try:
        text = p.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError):
        return {"exists": True, "version": "unreadable", "written": 0, "slides": 0}
    mt = GUIDE_MARKER.search(text)
    version = ("unknown" if not mt else
               "current" if source_sha256 and mt.group(1) == source_sha256 else "stale")
    sections = _AGENT.findall(text)
    written = sum(1 for _, body in sections if _COMMENT.sub("", body).strip())
    return {"exists": True, "version": version, "written": written, "slides": len(sections)}


def _link(label: str, rel: str) -> str:
    label = label.replace("[", "&#91;").replace("]", "&#93;").replace("`", "&#96;")
    return f"[{label}]({quote(rel, safe='/')})"


def _code(rel: str) -> str:
    return "`" + rel.replace("`", "&#96;") + "`"


def _loss_text(items) -> str:
    if not items:
        return "-"
    nz = [f"{k}={v['count']}" for k, v in items.items()
          if v.get("count") and k != "connectors_connected"]
    return ", ".join(nz) if nz else "数えた範囲では無し"


def build(out: Path, entries, results: dict, not_attempted, warnings,
          source_hashes: dict, recursive: bool) -> str:
    """results は相対パス -> 資料ごとの結果（forge_md の記録形式。未処理は含まない）。"""
    targets = [e for e in entries if e.kind == "supported"]
    skipped = [e for e in entries if e.kind == "skipped"]
    duplicates = {}
    for w in warnings:
        for rel in w.get("duplicates", []):
            duplicates[rel] = w["duplicates"]
    rows, todos, clue_rows = [], [], []
    expected_transcripts, protected_dirs = set(), []
    n_ok = n_failed = 0
    for e in targets:
        rel, res = e.rel, results.get(e.rel)
        parent = rel.rsplit("/", 1)[0] + "/" if "/" in rel else ""
        media_rel = f"{parent}media/{e.path.name}"
        todo = []
        if rel in duplicates:
            todo.append("同一内容の資料が複数（" + ", ".join(duplicates[rel])
                        + "）。新旧・正本の取り違えでないか確かめる")
        if res is None:
            status, canonical, images, loss_text = "未処理", "-", "-", "-"
            todo.append("--fail-fast で未処理。変換を再実行する")
            protected_dirs.append(media_rel + "/")
        elif res.get("failed"):
            n_failed += 1
            f = res["failed"]
            kind = f.get("status", "")
            status = f"失敗（{kind}）" if kind else "失敗"
            if kind == "no_text_layer":
                canonical = _link("MD（本文なし）", rel + ".md")
            elif f.get("stale_output_present"):
                canonical = "古い出力が残る（今回の結果ではない。使わない）"
            else:
                canonical = "-"
            todo.append(_FAILED_TODO.get(kind, f.get("error", "変換失敗")))
            if kind != "no_text_layer":
                protected_dirs.append(media_rel + "/")
            images = _images_text(out, e, res, media_rel, expected_transcripts, todo)
            loss_text = _loss_text(res.get("loss"))
        else:
            n_ok += 1
            status = "変換済み"
            canonical = _link("正本", rel + ".md")
            images = _images_text(out, e, res, media_rel, expected_transcripts, todo)
            loss_text = _loss_text(res.get("loss"))
        guide_text = "-"
        if e.ext == ".pptx":
            g = guide_status(out, rel, source_hashes.get(rel))
            if not g["exists"]:
                guide_text = "無し"
            else:
                label = {"current": "ガイド", "stale": "ガイド（古い）",
                         "unknown": "ガイド（版不明）", "unreadable": "ガイド（読めない）"}[g["version"]]
                guide_text = (_link(label, rel + ".guide.md")
                              + f" 記入{g['written']}/{g['slides']}枚")
                if g["version"] == "stale":
                    todo.append("資料が変わったのでガイドが古い（消していない。"
                                "正本と突き合わせて更新するか、作り直すかを決める）")
                elif g["version"] in ("unknown", "unreadable"):
                    todo.append("ガイドがどの版の資料向けか分からない（旧雛形等）。正本と突き合わせる")
        rows.append([_code(rel), status, canonical, guide_text, images, loss_text,
                     "／".join(todo) if todo else "-"])
        if res is not None and not res.get("failed") and res.get("index_clues"):
            clue_rows.append((rel, res["index_clues"]))
        todos += [(rel, t) for t in todo]
    orphans = _orphans(out, targets, expected_transcripts, protected_dirs)

    lines = ["# 索引（機械生成）", "",
             "**これは変換器が機械生成した目次であって、正本ではない。** 状態とリンクと、"
             "正本から機械的に抜いた手がかり（切り詰めあり）だけを示す。正本は資料ごとの忠実MDで、"
             "解釈はガイド（`*.guide.md`）と転記（`*.transcript.md`）に分かれている。"
             "手で直しても次の変換で上書きされる。検証（欠落・余分）の結果はここに"
             "入れていない（変換後に古くなりうるため。`verify` を回して `_fidelity.json` を読む）。", "",
             f"資料 {len(targets)}件（変換済み {n_ok} / 失敗 {n_failed} / 未処理 {len(not_attempted)}）"
             f" / 対象外 {len(skipped)}件 / 警告 {len(warnings)}件"
             f"（{'サブフォルダまで再帰' if recursive else '直下のみ'}）", "",
             "全体の記録: " + "、".join(_link(n, n) for n in
             ("_convert-report.json", "_loss.json", "_image-priority.md")), "",
             "## 資料", ""]
    if rows:
        lines.append("| 資料 | 状態 | 正本 | ガイド | 画像・転記 | 喪失の要点（非0のみ） | 人間の判断待ち |")
        lines.append("|---|---|---|---|---|---|---|")
        lines += ["| " + " | ".join(cell_text(c) for c in r) + " |" for r in rows]
    else:
        lines.append("対象の資料は無い。")
    lines += ["", "喪失は「数えた範囲」で、非0が無いことは何も失っていない意味ではない"
              "（数え方と分母は `_loss.json`、限界の正本は docs/limitations.md）。"
              "画像は一意バイト列と配置参照を分けて示し（注記の出現回数は一意数ではない）、転記の順序の材料は `_image-priority.md`"
              "（スコアは重要さの判定ではない）。", ""]
    if clue_rows:
        lines += ["## 資料の手がかり（機械抽出。正本ではない）", "",
                  "正本MDにある文字列を出所ラベルつきで抜いたもので、要約でも題名の判定でも"
                  "ない（「冒頭」は本文の最初の行）。切り詰めがあり、ファイル名と食い違う"
                  "ことがある（名前と中身が違う資料ではこちらが中身側）。隠し文字・非表示"
                  "スライド等は使っておらず、失敗した資料と単独PNGには無い。判断は正本でする。", ""]
        for rel, clues in clue_rows:
            lines.append(f"- {_code(rel)}")
            for c in clues:
                lines.append(f"  - {c['label']}: "
                             + "／".join(f"「{t}」" for t in c["items"]))
        lines.append("")
    lines += ["## 人間の判断待ち（まとめ）", ""]
    lines += [f"- {_code(rel)}: {t}" for rel, t in todos] or ["なし（機械的に分かる範囲では）。"]
    if orphans:
        lines += ["", "### 対応する資料・画像が今の変換に無いガイド・転記（消していない）", "",
                  "資料の削除・改名や画像の差し替えで残ったもの。改名先へ移すか、"
                  "要らなければ人間が消す（変換器はガイド・転記を消さない）。", ""]
        lines += [f"- {_link(r, r)}" for r in orphans]
    lines += ["", f"## 対象外（{len(skipped)}件。変換していない）", ""]
    lines += [f"- {_code(e.rel)}: {e.reason}" for e in skipped] or ["なし"]
    if warnings:
        lines += ["", f"## 警告（{len(warnings)}件）", ""]
        lines += [f"- {_code(w['file'])}: {w['warning']}" for w in warnings]
    return "\n".join(lines) + "\n"


def _images_text(out, e, res, media_rel, expected_transcripts, todo) -> str:
    images = res.get("priority_images") or []
    unavailable = res.get("priority_unavailable") or []
    for r in images:
        if r.get("transcript_path"):
            expected_transcripts.add(r["transcript_path"])
    todo_n = sum(1 for r in images if r.get("status") == "untranscribed")
    done_n = sum(1 for r in images if r.get("status") == "transcribed")
    parts = []
    if images or unavailable:
        refs_n = sum(len(r.get("placements") or []) for r in images)
        parts.append(f"転記対象の一意バイト列{len(images)}（配置参照{refs_n}、済み{done_n}/未転記{todo_n}）")
        if unavailable:
            parts.append(f"転記できない・対象外{len(unavailable)}")
    if (out / media_rel).is_dir():
        parts.append(_link("抽出画像", media_rel + "/"))
    slides = res.get("slide_images") or []
    if e.ext == ".pptx":
        parent = e.rel.rsplit("/", 1)[0] + "/" if "/" in e.rel else ""
        folder = parent + "slide-images/"
        pat = re.compile(re.escape(e.path.stem) + r"-\d+\.png")
        d = out / folder
        existing = [q for q in d.iterdir() if q.is_file() and pat.fullmatch(q.name)] if d.is_dir() else []
        if existing:
            # 描画できない環境で保持した既存画像を「なし」と言わない（実体で見る）
            suffix = "" if slides else "（既存。今回の生成ではない）"
            parts.append(_link(f"スライド画像{len(existing)}枚", folder) + suffix)
        elif not res.get("failed"):
            parts.append("スライド画像なし（理由は正本冒頭）")
    if todo_n:
        todo.append(f"未転記の画像{todo_n}件（どこまで転記するかは用途で決める）")
    if unavailable:
        todo.append(f"転記できない・対象外の画像{len(unavailable)}件（理由は _image-priority.md）")
    return "、".join(parts) if parts else "-"


def _orphans(out: Path, targets, expected_transcripts, protected_dirs) -> list:
    """今の資料・画像に対応しないガイド・転記。失敗・未処理資料の媒体は判定しない。"""
    rels = {e.rel for e in targets}
    found = []
    for p in sorted(out.rglob("*")):
        if not p.is_file() or any(part.startswith(".forge-") for part in p.relative_to(out).parts):
            continue
        rel = p.relative_to(out).as_posix()
        if rel.endswith(".guide.md") and rel[: -len(".guide.md")] not in rels:
            found.append(rel)
        elif rel.endswith(".transcript.md") and rel not in expected_transcripts \
                and not any(rel.startswith(d) for d in protected_dirs) \
                and rel[: -len(".transcript.md")] not in rels:
            found.append(rel)
    return found
