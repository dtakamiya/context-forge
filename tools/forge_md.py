#!/usr/bin/env python3
"""忠実MD化: docx / xlsx / pptx / pdf / 画像転記 -> 出力先に資料1つ=MD1つ。

入口は context-forge convert（tools/context_forge.py）。このスクリプトの直接実行も同じ。
  python3 tools/forge_md.py [--src sample] [--out md] [--no-recursive] [--no-images]

- --src はフォルダ（既定でサブフォルダまで再帰し、出力はフォルダ構造を保つ。
  別フォルダの同名ファイルは衝突しない）か単一ファイル。直下のみは --no-recursive。
- 対象外（未対応形式・隠しファイル・~$ 一時ファイル・シンボリックリンク等）は
  黙って飛ばさず、理由つきで表示し <out>/_convert-report.json に残す（tools/forge_tree.py）。
  入力の中に出力フォルダがある場合はそのサブツリーを除外する（自分の出力を食わない）。
- 1件の失敗（壊れたファイル等）で全体は落とさない。残りを変換し、失敗を報告して
  終了コード1（--fail-fast で最初の失敗で止める）。対象外だけでは失敗にしない。
- docx に未確定の変更履歴があればその資料は変換せず失敗に数える（tools/docx_revisions.py。
  要素名・件数・パーツ名だけを _convert-report.json に残し、本文・作者名は出さない。
  承諾/却下の自動適用はしない）。古い出力MDがあっても消さない（再変換は古い出力を
  掃除しない保守側の方針どおり）が、今回の結果ではないことを stale_output_present と
  警告文に明記し、検証器も同じガードで止める。w:trackRevisions が ON なだけで履歴の
  実体が無い資料は変換し、警告としてレポートの warnings に残す。
- スライド画像化は既定で行う（pptx を soffice+pdftoppm で PNG 化し、MD と同じフォルダの
  slide-images/ へ。コマンドが無ければ MD に未生成と理由を明記して続行）。
  大文字小文字・Unicode正規化だけ違う名前は出力衝突として両方を失敗に数える
  （スライド画像名の衝突もこれに含まれる。黙って上書きしない）。
  pptx 内の画像（p:pic）は MD と同じフォルダの media/<資料名>/ に抽出する。
- pdf はページ単位の座標つき描画行（tools/forge/pdf_md.py）。パスワードが要るものは
  password_protected、全ページにテキスト層が無いもの（スキャン等）は MD（抽出できる画像があれば画像も）と
  喪失レポートを書いた上で no_text_layer の失敗に数える（空 MD で成功にしない）。
- 単独の .png は元バイト列を media/<資料名>/<資料名> へ写し、転記ファイル
  （<out>/<相対パス>.transcript.md、無ければ資料の隣の <資料名>.transcript.md）を
  取り込む。無ければ未変換と明記する。コピーはツール所有出力（増分のハッシュ対象）。
- docx / xlsx / pptx / pdf の埋め込み画像は media/<資料名>/ へ抽出して転記置き場を示す
  （埋め込みブック内は media/<資料名>/embedded-<ハッシュ>/。--no-images はスライド
  画像化だけを止め、埋め込み画像の抽出は止めない）。
- 喪失レポート: <out>/_loss.json（鍵は相対パス）と標準出力の要約（MD本文には入れない）。
  画像転記の優先順位表: <out>/_image-priority.md と .json（機械的に取れる材料だけで、
  スコアは重要さの判定ではない。forge/image_priority.py）。
- 既定で増分変換（forge/incremental.py、設計は DESIGN.md）。資料・転記・ツール
  （変換コードと依存の版）・設定・描画環境が変わっていない資料は再変換せず、
  全体レポートは資料ごとの結果から毎回組み直す。--full で全件やり直す。
  消えた資料の記録済み出力（正本・抽出画像・スライド画像）だけを消し、
  ガイド・転記は触らない。失敗した資料は毎回試す（テキスト層の無い pdf は除く）。
  人間向け索引 <out>/_index.md も毎回機械生成する（目次であって正本ではない）。

終了コード: 0=対象は全件変換 / 1=変換失敗あり（他は変換済み） / 2=使い方・入力の誤り。
"""
from __future__ import annotations

import argparse
import copy
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import docx_revisions  # noqa: E402
import forge_tree  # noqa: E402
from forge import convert_index, docx_md, image_priority, incremental, index_clues, loss, pdf_md, pptx_md, xlsx_md  # noqa: E402
from forge.markup import front_matter, note, src  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def convert_image(path: Path, transcript: Path = None, rel: str = None) -> str:
    """画像はエージェント視覚読み取りの転記を入力に受ける。転記は解釈を含みうる。"""
    out = front_matter(path, "image", rel)
    out.append(note(f"元画像のコピー: media/{path.name}/{path.name}"
                    "（元バイト列そのまま。転記を原画像で確かめるため。"
                    "コピーのハッシュは検証するが、転記の正しさは検証対象外）。"))
    if transcript is not None and transcript.exists():
        out.append(note("以下はエージェントによる視覚読み取りの転記であり、機械抽出ではない。"
                        "忠実度の機械検証の対象外（独立した抽出経路が無い）。"))
        out.append(src(path.name, f"転記ファイル {transcript.name}"))
        out.append(transcript.read_text(encoding="utf-8").rstrip())
    else:
        out.append(note("転記ファイルが無いため未変換。画像を視覚読み取りして、出力先の"
                        f"「{path.name}.transcript.md」に転記を書き、変換を再実行すること。"))
    return "\n".join(out) + "\n"




def _result(failed=None, loss_items=None, images=(), unavailable=(), document=False,
            warnings=(), slide_images=(), reusable=True, clues=()) -> dict:
    """資料1件分の結果。全体レポートは毎回これの集まりから組み直す（増分でも整合する）。"""
    return {"failed": failed, "loss": loss_items, "priority_images": list(images),
            "priority_unavailable": list(unavailable), "priority_document": bool(document),
            "warnings": list(warnings), "slide_images": list(slide_images),
            "reusable": bool(reusable), "index_clues": list(clues)}


def main(argv=None, prog=None) -> int:
    ap = argparse.ArgumentParser(prog=prog, description="業務資料（docx/xlsx/pptx/pdf/png）を資料のまま Markdown にする")
    ap.add_argument("--src", type=Path, default=ROOT / "sample", help="入力フォルダまたは単一ファイル")
    ap.add_argument("--out", type=Path, default=ROOT / "md", help="出力フォルダ（フォルダ構造を保って書く）")
    ap.add_argument("--no-recursive", action="store_true", help="直下のみ（既定はサブフォルダまで再帰）")
    ap.add_argument("--images", action="store_true", help="互換用（既定で画像化する）")
    ap.add_argument("--no-images", action="store_true", help="スライド画像化（LibreOffice 描画）をしない。docx/xlsx/pptx/pdf 内の埋め込み画像の抽出・復号は止めない")
    ap.add_argument("--fail-fast", action="store_true", help="最初の変換失敗で止める（既定は残りを続行）")
    ap.add_argument("--full", action="store_true",
                    help="増分状態を再利用せず全件変換し直す（既定は増分。消えた資料の記録済み出力の掃除は行う）")
    ap.add_argument("--allow-empty", action="store_true",
                    help="対象0件でも進める（既定は、既存の変換記録があるのに0件なら入力の取り違えを疑って止める）")
    ap.add_argument("--transcript", type=Path, default=None,
                    help="単独画像の転記ファイルを明示する（転記の無い png が1件のときだけ）")
    args = ap.parse_args(argv)
    if not args.src.exists():
        print(f"エラー: 入力がありません: {args.src}", file=sys.stderr)
        return 2
    err = forge_tree.check_roots(args.src, args.out)
    if err:
        print(f"エラー: {err}", file=sys.stderr)
        return 2
    args.out.mkdir(parents=True, exist_ok=True)
    entries = forge_tree.scan(args.src, args.out, recursive=not args.no_recursive)
    collisions = forge_tree.output_collisions(entries)
    targets = [e for e in entries if e.kind == "supported"]
    scope = {"kind": "file" if args.src.is_file() else "dir",
             "recursive": not args.no_recursive}
    state, state_warning = incremental.load_state(args.out)
    if state_warning:
        print(f"警告: {state_warning}", file=sys.stderr)
    prior_records = state.get("documents") or {}
    if not targets and prior_records and not args.allow_empty:
        print("エラー: 対象の資料が0件ですが、出力先には既存の変換記録があります。"
              "入力フォルダの取り違え・未マウントで全出力を消さないため止めます"
              "（本当に空なら --allow-empty）", file=sys.stderr)
        return 2
    tool = incremental.tool_fingerprint()
    render_env = (incremental.render_environment()
                  if not args.no_images and any(e.ext == ".pptx" for e in targets) else None)
    source_hashes = {}
    for e in targets:
        try:
            source_hashes[e.rel] = incremental.sha256_file(e.path)
        except OSError:
            source_hashes[e.rel] = None

    def transcript_for(e):
        for where, cand in (("output", args.out / (e.rel + forge_tree.TRANSCRIPT_SUFFIX)),
                            ("source", e.path.with_name(e.path.name + forge_tree.TRANSCRIPT_SUFFIX))):
            if cand.is_file():
                return where, cand
        return None, None

    if args.transcript is not None:
        bare = [e for e in targets if e.ext == ".png" and transcript_for(e)[1] is None]
        if len(bare) != 1:
            print(f"エラー: --transcript は転記の無い png が1件のときだけ使えます（{len(bare)}件）。"
                  "画像ごとに <資料名>.transcript.md を置いてください", file=sys.stderr)
            return 2

    def parent_rel(e) -> str:
        return e.rel.rsplit("/", 1)[0] + "/" if "/" in e.rel else ""

    def fingerprint(e) -> dict:
        """資料1件の依存全部。時刻は使わず中身のハッシュで見る（DESIGN.md）。"""
        deps = {"source_sha256": source_hashes[e.rel], "tool": tool, "settings": {},
                "transcripts": {}, "standalone_transcript": None, "slide_leftovers": None}
        if e.ext == ".png":
            where, tr = transcript_for(e)
            if tr is None and args.transcript is not None:
                where, tr = "explicit", args.transcript
            if tr is not None:
                deps["standalone_transcript"] = {
                    "where": where, "name": tr.name,
                    "sha256": incremental.sha256_file(tr) if tr.is_file() else None}
            return deps
        media = args.out / (parent_rel(e) + "media/" + e.path.name)
        if media.is_dir():
            deps["transcripts"] = {
                q.relative_to(media).as_posix(): incremental.sha256_file(q)
                for q in sorted(media.rglob("*" + forge_tree.TRANSCRIPT_SUFFIX)) if q.is_file()}
        if e.ext == ".pptx":
            deps["settings"] = {"no_images": bool(args.no_images), "render": render_env}
            if render_env is not None and not all(render_env.values()):
                # 描画できない環境では「同名ファイルが残っている」注記が実体に依存する。
                # 描画できる環境では生成物で丸ごと置き換えるので、事前の残り物に依存しない
                d = args.out / (parent_rel(e) + pptx_md.IMG_REL_DIR)
                deps["slide_leftovers"] = sorted(q.name for q in d.iterdir()
                                                 if q.is_file() and q.name.startswith(e.path.stem)) if d.is_dir() else []
        return deps

    def convert_one(e, prior_outputs: dict, synced: dict) -> dict:
        """一時フォルダで変換し、成功した実体だけを出力へ移す。

        失敗・途中終了で既存の正本や抽出画像を半端にしないため。転記は変換器が
        有無を見るので一時側へ写し、実体側の転記・ガイドには一切触らない。
        synced には移し終えたツール所有出力を入れ、後の工程で落ちても記録できる。
        """
        dest = args.out / (e.rel + ".md")
        media_prefix = parent_rel(e) + "media/" + e.path.name + "/"
        slide_prefix = parent_rel(e) + pptx_md.IMG_REL_DIR + "/"
        with tempfile.TemporaryDirectory(prefix=".forge-stage-", dir=str(args.out)) as d:
            stage = Path(d) / "doc"
            media_dir = stage / "media" / e.path.name
            real_media = args.out / media_prefix.rstrip("/")
            if real_media.is_dir():
                for q in real_media.rglob("*" + forge_tree.TRANSCRIPT_SUFFIX):
                    if q.is_file():
                        to = media_dir / q.relative_to(real_media)
                        to.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copyfile(q, to)
            stats = None
            if e.ext == ".docx":
                text, stats = docx_md.convert_with_stats(e.path, e.rel, media_dir)
            elif e.ext == ".xlsx":
                text, stats = xlsx_md.convert_with_stats(e.path, e.rel, media_dir)
            elif e.ext == ".pptx":
                image_dir = None
                if not args.no_images:
                    image_dir = stage / pptx_md.IMG_REL_DIR
                    real = args.out / slide_prefix.rstrip("/")
                    if real.is_dir():   # 未生成注記の「残っている同名ファイル」用に名前だけ写す
                        image_dir.mkdir(parents=True, exist_ok=True)
                        for q in real.iterdir():
                            if q.is_file() and q.name.startswith(e.path.stem):
                                (image_dir / q.name).touch()
                text, stats = pptx_md.convert_with_stats(e.path, image_dir, media_dir, e.rel)
            elif e.ext == ".pdf":
                text, stats = pdf_md.convert_with_stats(e.path, media_dir, e.rel)
            else:   # .png
                tr = transcript_for(e)[1] or args.transcript
                text = convert_image(e.path, tr, e.rel)
                media_dir.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(e.path, media_dir / e.path.name)  # ツール所有出力として増分状態へ
                stats = {"transcribed": bool(tr is not None and Path(tr).exists())}
            # 抽出画像: 今回の実体で置き換え、記録済みで今回無いものだけ消す
            # （状態が無い既存出力の不明ファイルは消さない。転記は対象外）
            fresh = {}
            if media_dir.is_dir():
                fresh = {media_prefix + q.relative_to(media_dir).as_posix(): q
                         for q in sorted(media_dir.rglob("*")) if q.is_file()
                         and not q.name.endswith(forge_tree.TRANSCRIPT_SUFFIX)}
            incremental.remove_outputs(args.out, [r for r in prior_outputs
                                                  if r.startswith(media_prefix) and r not in fresh])
            outputs = {}
            for rel, q in fresh.items():
                to = args.out / rel
                to.parent.mkdir(parents=True, exist_ok=True)
                os.replace(q, to)
                outputs[rel] = incremental.sha256_file(to)
            slide_rels = []
            if e.ext == ".pptx" and stats.slide_image_status == "rendered":
                real = args.out / slide_prefix.rstrip("/")
                pattern = re.compile(re.escape(e.path.stem) + r"-(\d+)\.png")
                if real.is_dir():   # 記録の無い古いPNG・旧版の描画PDFも含め、名前空間を丸ごと
                    incremental.remove_outputs(args.out, [slide_prefix + q.name for q in real.iterdir()
                                                          if q.is_file() and (pattern.fullmatch(q.name)
                                                                              or q.name == e.path.stem + ".pdf")])
                for name in stats.slide_images:
                    to = args.out / (slide_prefix + name)
                    to.parent.mkdir(parents=True, exist_ok=True)
                    os.replace(stage / pptx_md.IMG_REL_DIR / name, to)
                    outputs[slide_prefix + name] = incremental.sha256_file(to)
                    slide_rels.append(slide_prefix + name)
            else:
                # 描画しなかった・できなかった回は既存のスライド画像に触らない
                # （別環境で生成して持ち込んだ画像を消さない）。記録分は所有のまま残す
                for rel in prior_outputs:
                    if rel.startswith(slide_prefix) and (args.out / rel).is_file():
                        outputs[rel] = incremental.sha256_file(args.out / rel)
            incremental.atomic_write_text(dest, text)
            outputs[e.rel + ".md"] = incremental.sha256_file(dest)
            synced.update(outputs)
        items = loss.report(e.path, stats)
        got, un = image_priority.collect(e.rel, e.ext, stats, dest.parent, args.out, e.path)
        doc_warnings = ([{"file": e.rel, "warning": docx_revisions.TRACK_REVISIONS_WARNING}]
                        if getattr(stats, "track_revisions", False) else [])
        # 描画の失敗（タイムアウト等）は一時的なことがあるので、成功として再利用しない
        reusable = getattr(stats, "slide_image_status", "") != "failed"
        if e.ext == ".pdf" and stats.no_text_layer:
            n_extracted = len({r["extracted"] for r in stats.images if r["extracted"]})
            n_unextracted = sum(1 for r in stats.images if r["reason"])
            images_note = (f"MD と抽出画像{n_extracted}件は書きました" if n_extracted else
                           "MD は書きました（抽出画像は無し）")
            if n_unextracted:
                images_note += f"（未抽出の画像配置{n_unextracted}件は喪失レポート参照）"
            failed = {"file": e.rel, "status": "no_text_layer",
                      "error": f"全{stats.pages}ページにテキスト層の文字がありません（スキャン等）。"
                               + images_note + "が本文の文字起こしではありません。"
                               "画像転記か OCR 済みの写しが要ります（白紙なら写すものが無いだけです）。"}
            return _result(failed, items, got, un, True, doc_warnings, slide_rels, reusable)
        # 索引の手がかりは正本から機械的に抜く（失敗した資料からは抜かない）
        return _result(None, items, got, un, True, doc_warnings, slide_rels, reusable,
                       index_clues.extract(e.path, e.ext, text))

    warnings = []
    by_hash = {}
    for e in targets:
        if source_hashes[e.rel]:
            by_hash.setdefault(source_hashes[e.rel], []).append(e.rel)
    for rels in by_hash.values():
        if len(rels) > 1:
            msg = ("同一内容（sha256 一致）の資料が複数あります: " + ", ".join(rels)
                   + "。新旧・正本の取り違えでないか人間が確かめてください（両方変換します）")
            warnings.append({"file": rels[0], "warning": msg, "duplicates": rels})
            print(f"警告: {msg}", file=sys.stderr)

    results, records, reused = {}, dict(prior_records), 0
    for i, e in enumerate(targets, 1):
        if e.rel in collisions:
            print(f"[{i}/{len(targets)}] 変換中: {e.rel}", file=sys.stderr, flush=True)
            failed = {"file": e.rel, "error": "出力パスが衝突します（大文字小文字・Unicode正規化だけ違う名前）: "
                                              + ", ".join(collisions[e.rel])}
            results[e.rel] = _result(failed, reusable=False)   # 既存記録は残す（どちらの出力か決められない）
            print(f"失敗: {e.rel}: {failed['error']}", file=sys.stderr)
            if args.fail_fast:
                break
            continue
        deps = fingerprint(e)
        prior = prior_records.get(e.rel) or {}
        prior_outputs = prior.get("outputs") or {}
        cached = prior.get("result") or {}
        if (not args.full and cached.get("reusable") and prior.get("fingerprint") == deps
                and set(_result()) <= set(cached)
                and incremental.outputs_intact(args.out, prior_outputs)):
            reused += 1
            results[e.rel] = cached
            print(f"[{i}/{len(targets)}] 再利用: {e.rel}（資料・転記・ツール・設定に変更なし）",
                  file=sys.stderr, flush=True)
        else:
            print(f"[{i}/{len(targets)}] 変換中: {e.rel}", file=sys.stderr, flush=True)
            dest, synced = args.out / (e.rel + ".md"), {}
            try:
                res = convert_one(e, prior_outputs, synced)
                outputs = synced
            except docx_revisions.TrackedChangesError as ex:
                stale = dest.exists()
                res = _result({"file": e.rel, "status": "tracked_changes",
                               "error": str(ex) + ("既存の出力MDが残っていますが今回の変換結果では"
                                                   "ありません（使わないこと）。" if stale else ""),
                               "tracked_changes": ex.scan.as_dict(), "stale_output_present": stale},
                              reusable=False)
                outputs = synced or prior_outputs
            except pdf_md.PasswordProtectedError as ex:
                stale = dest.exists()
                res = _result({"file": e.rel, "status": "password_protected",
                               "error": str(ex) + ("既存の出力MDが残っていますが今回の変換結果では"
                                                   "ありません（使わないこと）。" if stale else ""),
                               "stale_output_present": stale}, reusable=False)
                outputs = synced or prior_outputs
            except Exception as ex:   # 壊れた資料1件で残りを落とさない。失敗は再利用せず毎回試す
                stale = dest.exists()
                res = _result({"file": e.rel, "error": forge_tree.describe_error(ex)
                               + ("既存の出力MDが残っていますが今回の変換結果ではありません"
                                  "（使わないこと）。" if stale else ""),
                               "stale_output_present": stale}, reusable=False)
                outputs = synced or prior_outputs
            results[e.rel] = res
            records[e.rel] = {"fingerprint": deps,
                              "outputs": {r: outputs[r] for r in sorted(outputs)},
                              "result": res}
            if not res["failed"]:
                print(f"{e.rel} -> {dest}")
            for w in res["warnings"]:
                print(f"警告: {e.rel}: {w['warning']}", file=sys.stderr)
        if results[e.rel]["failed"]:
            print(f"失敗: {e.rel}: {results[e.rel]['failed']['error']}", file=sys.stderr)
            if args.fail_fast:
                break

    # 消えた・改名された資料: 今回の範囲に入るはずの記録だけ、ツール所有出力を消す。
    # 範囲は状態の前回値でなく相対パスから決める（再帰→直下のみを2回続けただけで
    # 前回範囲が書き換わり、サブフォルダの出力が消える事故を防ぐ。2026-12-12 独立検証）。
    # ガイド・転記は残し、索引に「対応が無いもの」として出す（改名は削除＋追加で、
    # ガイド・転記を勝手に移さない）。範囲が違う実行（単一ファイル・--no-recursive 等）では
    # 範囲外の記録と出力をそのまま残す
    if scope["kind"] == "dir":
        in_scope = (lambda rel: True) if scope["recursive"] else (lambda rel: "/" not in rel)
        for rel in sorted(r for r in set(prior_records) - {e.rel for e in targets} if in_scope(r)):
            removed = incremental.remove_outputs(args.out, (prior_records[rel].get("outputs") or {}).keys())
            records.pop(rel, None)
            print(f"資料が無いため記録済み出力を削除: {rel}（{len(removed)}ファイル。"
                  "ガイド・転記は残しています）", file=sys.stderr)

    converted = [e.rel for e in targets if e.rel in results and not results[e.rel]["failed"]]
    failed = [results[e.rel]["failed"] for e in targets if e.rel in results and results[e.rel]["failed"]]
    losses = {e.rel: results[e.rel]["loss"] for e in targets
              if e.rel in results and results[e.rel]["loss"] is not None}
    warnings += [w for e in targets if e.rel in results for w in results[e.rel]["warnings"]]
    not_attempted = [e.rel for e in targets if e.rel not in results]
    forge_tree.print_skipped(entries)
    skipped = [{"file": e.rel, "reason": e.reason} for e in entries if e.kind == "skipped"]
    incremental.atomic_write_json(args.out / "_convert-report.json",
                                  {"recursive": not args.no_recursive,
                                   "converted": converted, "skipped": skipped, "failed": failed,
                                   "warnings": warnings, "not_attempted": not_attempted})
    incremental.atomic_write_json(args.out / "_loss.json", losses)
    print(f"変換 {len(converted)}件（うち再利用 {reused}件） / 対象外 {len(skipped)}件 / "
          f"失敗 {len(failed)}件 / 警告 {len(warnings)}件（記録: {args.out / '_convert-report.json'}）")
    prio = image_priority.write(
        args.out,
        copy.deepcopy([r for e in targets if e.rel in results for r in results[e.rel]["priority_images"]]),
        copy.deepcopy([r for e in targets if e.rel in results for r in results[e.rel]["priority_unavailable"]]),
        sum(1 for e in targets if e.rel in results and results[e.rel]["priority_document"]))
    print(f"画像転記の優先順位表（未転記 {prio['untranscribed']}件 / 転記済み {prio['transcribed']}件 / "
          f"転記できない・対象外 {prio['unavailable']}件。スコアは重要さの判定ではない）"
          f"-> {args.out / '_image-priority.md'}")
    incremental.atomic_write_text(
        args.out / convert_index.INDEX_NAME,
        convert_index.build(args.out, entries, results, not_attempted, warnings,
                            source_hashes, not args.no_recursive))
    print(f"人間向け索引（機械生成の目次。正本ではない）-> {args.out / convert_index.INDEX_NAME}")
    print(f"喪失レポート（数えた範囲。0 は『数えた範囲では無い』の意味）-> {args.out / '_loss.json'}")
    for name, items in losses.items():
        print("  " + loss.summary_line(name, items))
    # 状態は最後に書く。途中で落ちたら古い状態のままで、次回は依存の不一致で変換し直す
    incremental.atomic_write_json(args.out / incremental.STATE_NAME,
                                  {"schema": incremental.SCHEMA, "scope": scope,
                                   "documents": {r: records[r] for r in sorted(records)}})
    if failed:
        print("失敗した資料は変換できていない（上の「失敗:」と _convert-report.json を確認）。", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
