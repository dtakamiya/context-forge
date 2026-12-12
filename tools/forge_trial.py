#!/usr/bin/env python3
"""匿名の試用レポート: 変換出力のJSONから件数と種別だけを出す。

  context-forge trial-report --md <出力フォルダ> [--out レポート.json]
                             [--convert-seconds N] [--verify-seconds N]

実資料を職場の外へ持ち出さずに、試用の結果（何件変換できて、何が失敗し、
どこが写せなかったか）だけを持ち帰るためのもの（docs/practical-trial.md）。

担保は「伏せる」ではなく許可リスト方式:
- 入力JSONの文字列は原則として出力へコピーしない。理由・エラー・状態は
  固定の種別コードへ写像し、知らないものは other に数える。拡張子も
  既知のもの以外は other。通す文字列は、形式を検証した版番号だけ。
- 数値は項目名の許可リストにあるものだけを、有限の非負数として合計する。
- ファイル名・題名・本文・パス・ハッシュ・代替テキスト・断片サンプル・
  エラー文面・ホスト名・ユーザー名は読んでも出さない。
ただし件数自体も社内情報になりうる。持ち出してよいかは本人が規程で判断し、
生成物は必ず目で見てから使うこと（この仕組みは規程判断の代わりではない）。

時間は既存JSONに記録が無いので、測った秒数を引数で受け取る（無ければ未記録）。
終了コード: 0=生成 / 2=使い方・入力の誤り。
"""
from __future__ import annotations

import argparse
import json
import math
import platform
import re
import shutil
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from forge.markup import CONVERTER_VERSION  # noqa: E402

SCHEMA = 1
SUPPORTED = ("docx", "xlsx", "pptx", "pdf", "png")
# 対象外の拡張子は、よくあるものだけ名前を出し、それ以外は other
# （珍しい拡張子自体が資料の手がかりになりうるため）
KNOWN_EXTS = frozenset(SUPPORTED) | {
    "doc", "xls", "ppt", "docm", "xlsm", "pptm", "odt", "ods", "odp", "rtf", "txt",
    "md", "csv", "tsv", "json", "xml", "html", "htm", "jpg", "jpeg", "gif", "bmp",
    "tif", "tiff", "svg", "emf", "wmf", "zip", "7z", "rar", "msg", "eml", "vsd",
    "vsdx", "mpp", "log", "ini", "yaml", "yml", "sql", "bak", "tmp", "lnk", "url",
}
# 対象外理由（forge_tree.py の文言）→ 種別コード。文面自体は出さない
_SKIP = (
    ("Office 一時ファイル", "office_temp_file"),
    ("Office 一時フォルダ", "office_temp_folder"),
    ("隠しファイル", "hidden_file"),
    ("隠しフォルダ", "hidden_folder"),
    ("画像転記ファイル", "transcript_file"),
    ("未対応の形式", "unsupported_format"),
    ("シンボリックリンク", "symlink"),
    ("出力フォルダ自体", "output_folder"),
    ("空フォルダ", "empty_folder"),
    ("サブフォルダ", "subfolder_not_recursive"),
    ("フォルダを読めない", "unreadable_folder"),
    ("通常ファイルでもフォルダでもない", "not_a_file"),
)
# 失敗（forge_md.py / forge_tree.describe_error の文言）→ 種別コード
_FAILED_STATUS = {"tracked_changes", "password_protected", "no_text_layer"}
_FAILED = (
    ("出力パスが衝突", "output_collision"),
    ("Office ファイルとして開けません", "not_office_zip_or_corrupt"),
    ("資料の中の必要なパーツが見つかりません", "missing_part"),
    ("上限", "limit_exceeded"),
    ("確認できません", "unconfirmable"),
    ("ページがありません", "pdf_no_pages"),
    ("資料を読めませんでした", "unreadable_or_corrupt"),
)
_WARNINGS = (
    ("同一内容", "duplicate_content"),
    ("変更履歴の実体は無いが", "track_revisions_setting_on"),
    ("増分状態", "incremental_state"),
)
_FIDELITY_STATUS = {"collision", "error", "tracked_changes", "password_protected",
                    "missing_md", "no_text_layer", "png_copy"}
_PDF_CHECK_STATUS = {"ok", "skipped", "not_requested"}
_FIDELITY_NUMS = ("fragments", "matched", "missing", "residue_chars", "converter_lines",
                  "numbered_paragraphs", "label_misplaced", "embedded_workbooks",
                  "state_checks", "state_missing", "image_checks", "image_missing",
                  "container_checks", "container_missing", "container_unchecked")
_IMAGE_INFO_NUMS = ("placements", "entries", "targets", "unchecked_no_output",
                    "media_files", "unique", "unextracted")
_PDF_FORMAT_NUMS = ("pages", "pages_with_diff", "drawing_extra_chars", "aux_fragments",
                    "aux_missing", "aux_residue_chars", "unmapped_in_md")
_PRIORITY_NUMS = ("documents", "untranscribed", "transcribed", "unchecked",
                  "unavailable", "undecodable", "unique_targets",
                  "target_placement_references", "unavailable_placements")
# 喪失項目（forge/loss.py）。知らない項目名は出さず other_items に数える
_LOSS_KEYS = frozenset("""
annotation_appearances arrow_shape_endpoints arrow_shapes_undetermined attachments
chart_embedded_workbooks charts comments conditional_formats connector_open_endpoints
connectors_connected connectors_half_connected connectors_unconnected data_validations
default_style_solid_fills denominators drawing_text_shapes embedded_book_image_transcripts
embedded_workbook_parts empty_filled_cells fields fields_without_result
fill_colors_without_rrggbb font_colors hidden_or_offpage_chars hidden_white_text
hyperlinks image_layer_references image_references_out_of_scope
image_references_unresolved image_transcripts images images_not_decodable
master_layout_ole_objects master_layout_text_shapes media_files nested_tables
non_solid_filled_cells ole_objects ole_preview_images other_text_formatting
pages_without_text parse_warnings print_titles reading_order scripts_and_actions
slides_without_detected_lanes smartart svg_text_elements threaded_comments
tracked_changes unanchored_comments unextracted_images unmapped_chars
unsupported_numbering vector_graphics video video_audio
""".split())
_PACKAGES = ("python-docx", "openpyxl", "python-pptx", "Pillow", "lxml",
             "pdfminer.six", "pypdf")
_VERSION = re.compile(r"\d+(?:\.\d+){0,3}(?:[-+._][A-Za-z0-9]+)?")


def _num(v):
    """有限の非負数だけ通す（真偽値・文字列・負数・NaN/Inf は 0）。"""
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return 0
    return v if math.isfinite(v) and v >= 0 else 0


def _version(v):
    return v if isinstance(v, str) and _VERSION.fullmatch(v) else None


def _code(text, table):
    if isinstance(text, str):
        for prefix, code in table:
            if text.startswith(prefix) or prefix in text[:40]:
                return code
    return "other"


def _ext(name):
    if not isinstance(name, str) or "." not in name.rsplit("/", 1)[-1]:
        return "none"
    e = name.rsplit(".", 1)[-1].lower()
    return e if e in KNOWN_EXTS else "other"


def _load(p: Path):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def _counts(counter: Counter) -> dict:
    return {k: counter[k] for k in sorted(counter) if counter[k]}


def _convert(rep) -> dict:
    if not isinstance(rep, dict):
        return {"present": False}
    converted = [x for x in rep.get("converted") or [] if isinstance(x, str)]
    skipped = [x for x in rep.get("skipped") or [] if isinstance(x, dict)]
    failed = [x for x in rep.get("failed") or [] if isinstance(x, dict)]
    warnings = [x for x in rep.get("warnings") or [] if isinstance(x, dict)]
    kinds = Counter()
    for x in failed:
        st = x.get("status")
        kinds[st if st in _FAILED_STATUS else _code(x.get("error"), _FAILED)] += 1
    return {
        "present": True,
        "recursive": bool(rep.get("recursive")),
        "converted": len(converted),
        "converted_by_format": _counts(Counter(
            _ext(x) if _ext(x) in SUPPORTED else "other" for x in converted)),
        "skipped": len(skipped),
        "skipped_by_reason": _counts(Counter(_code(x.get("reason"), _SKIP) for x in skipped)),
        "skipped_by_extension": _counts(Counter(_ext(x.get("file")) for x in skipped)),
        "failed": len(failed),
        "failed_by_kind": _counts(kinds),
        "failed_by_format": _counts(Counter(_ext(x.get("file")) for x in failed)),
        "failed_with_stale_output": sum(1 for x in failed if x.get("stale_output_present")),
        "warnings": len(warnings),
        "warnings_by_kind": _counts(Counter(_code(x.get("warning"), _WARNINGS)
                                            for x in warnings)),
        "not_attempted": len(rep.get("not_attempted") or []),
    }


def _loss(loss) -> dict:
    if not isinstance(loss, dict):
        return {"present": False}
    totals, docs, other = Counter(), Counter(), 0
    for items in loss.values():
        if not isinstance(items, dict):
            continue
        for k, v in items.items():
            n = _num(v.get("count")) if isinstance(v, dict) else 0
            if k not in _LOSS_KEYS:
                other += 1
                continue
            totals[k] += n
            if n:
                docs[k] += 1
    return {"present": True, "documents": len(loss),
            "nonzero": {k: {"total": totals[k], "documents": docs[k]}
                        for k in sorted(totals) if totals[k]},
            "unknown_items": other}


def _fidelity(rows) -> dict:
    if not isinstance(rows, list):
        return {"present": False}
    by_kind, statuses, pdf_checks = {}, Counter(), Counter()
    hash_bad = 0
    for r in rows:
        if not isinstance(r, dict):
            continue
        if r.get("kind") not in SUPPORTED:
            st = r.get("status")
            statuses[st if st in _FIDELITY_STATUS else "other"] += 1
            if st == "png_copy":
                a = by_kind.setdefault("png", Counter())
                a["documents"] += 1
                a["image_checks"] += _num(r.get("image_checks"))
                a["image_missing"] += _num(r.get("image_missing"))
            continue
        a = by_kind.setdefault(r["kind"], Counter())
        a["documents"] += 1
        for k in _FIDELITY_NUMS:
            a[k] += _num(r.get(k))
        if isinstance(r.get("order_reversals"), (int, float)):
            a["order_reversals"] += _num(r["order_reversals"])
            a["order_reversals_documents"] += 1
        for k in _IMAGE_INFO_NUMS:
            a["image_" + k] += _num((r.get("image_info") or {}).get(k)) \
                if isinstance(r.get("image_info"), dict) else 0
        for k in _PDF_FORMAT_NUMS:
            a["pdf_" + k] += _num((r.get("pdf_format") or {}).get(k)) \
                if isinstance(r.get("pdf_format"), dict) else 0
        if r.get("source_hash_ok") is False:
            hash_bad += 1
        if any(_num(r.get(k)) for k in ("missing", "residue_chars", "state_missing",
                                        "image_missing", "container_missing")):
            a["documents_with_defects"] += 1
        st = (r.get("pdf") or {}).get("status") if isinstance(r.get("pdf"), dict) else None
        pdf_checks[st if st in _PDF_CHECK_STATUS else "other"] += 1
    return {"present": True,
            "by_format": {k: {n: by_kind[k][n] for n in sorted(by_kind[k])}
                          for k in sorted(by_kind)},
            "problems_by_status": _counts(statuses),
            "source_hash_mismatch": hash_bad,
            "render_check": _counts(pdf_checks)}


def _environment(state) -> dict:
    versions, packages = Counter(), {}
    docs = (state or {}).get("documents") if isinstance(state, dict) else None
    for rec in (docs or {}).values():
        tool = ((rec or {}).get("fingerprint") or {}).get("tool") \
            if isinstance(rec, dict) else None
        if not isinstance(tool, dict):
            continue
        v = _version(tool.get("converter_version"))
        if v:
            versions[v] += 1
        for name in _PACKAGES:
            pv = _version((tool.get("packages") or {}).get(name)) \
                if isinstance(tool.get("packages"), dict) else None
            if pv:
                packages.setdefault(name, set()).add(pv)
    system = platform.system()
    return {
        "converter_version_now": CONVERTER_VERSION,
        "converter_versions_in_output": _counts(versions),
        "os_family": system if system in ("Windows", "Darwin", "Linux") else "other",
        "python": ".".join(platform.python_version().split(".")[:2]),
        "packages": {k: sorted(packages[k]) for k in sorted(packages)},
        "soffice_present": bool(shutil.which("soffice") or shutil.which("libreoffice")),
        "pdftoppm_present": bool(shutil.which("pdftoppm")),
        "pdftotext_present": bool(shutil.which("pdftotext")),
    }


def build(md: Path, convert_seconds=None, verify_seconds=None) -> dict:
    prio = _load(md / "_image-priority.json")
    summary = (prio or {}).get("summary") if isinstance(prio, dict) else None
    return {
        "schema": SCHEMA,
        "note": "件数と種別だけ。ファイル名・題名・本文・パス・ハッシュ・エラー文面は"
                "含まない（許可リスト方式）。件数自体も社内情報になりうるので、"
                "持ち出し可否は規程で判断し、生成物を目で見てから使うこと。",
        "environment": _environment(_load(md / "_convert-state.json")),
        "seconds": {"convert": _num(convert_seconds) if convert_seconds is not None else None,
                    "verify": _num(verify_seconds) if verify_seconds is not None else None},
        "convert": _convert(_load(md / "_convert-report.json")),
        "verify": _fidelity(_load(md / "_fidelity.json")),
        "loss": _loss(_load(md / "_loss.json")),
        "images": ({"present": True,
                    **{k: _num(summary.get(k)) for k in _PRIORITY_NUMS}}
                   if isinstance(summary, dict) else {"present": False}),
    }


def main(argv=None, prog=None) -> int:
    ap = argparse.ArgumentParser(
        prog=prog, description="変換出力から件数と種別だけの匿名試用レポートを作る"
                               "（名前・本文・パス・ハッシュは含まない）")
    ap.add_argument("--md", type=Path, required=True, help="変換出力フォルダ")
    ap.add_argument("--out", type=Path, help="書き出し先（省略時は標準出力）")
    ap.add_argument("--convert-seconds", type=float, help="測った変換の秒数")
    ap.add_argument("--verify-seconds", type=float, help="測った検証の秒数")
    a = ap.parse_args(argv)
    if not a.md.is_dir():
        print(f"エラー: 出力フォルダがありません: {a.md}", file=sys.stderr)
        return 2
    rep = build(a.md, a.convert_seconds, a.verify_seconds)
    if not rep["convert"]["present"] and not rep["verify"]["present"]:
        print("エラー: _convert-report.json も _fidelity.json もありません"
              "（変換出力フォルダか確かめてください）", file=sys.stderr)
        return 2
    text = json.dumps(rep, ensure_ascii=False, indent=2) + "\n"
    if a.out:
        a.out.parent.mkdir(parents=True, exist_ok=True)
        with open(a.out, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        print(f"匿名試用レポート: {a.out}（件数と種別だけ。"
              "持ち出す前に中身を目で見て、規程で可否を判断してください）")
    else:
        sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
