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
- 単独の .png は転記ファイル（<out>/<相対パス>.transcript.md、無ければ資料の隣の
  <資料名>.transcript.md）を取り込む。無ければ未変換と明記する。
- docx / xlsx / pptx / pdf の埋め込み画像は media/<資料名>/ へ抽出して転記置き場を示す
  （埋め込みブック内は media/<資料名>/embedded-<ハッシュ>/。--no-images はスライド
  画像化だけを止め、埋め込み画像の抽出は止めない）。
- 喪失レポート: <out>/_loss.json（鍵は相対パス）と標準出力の要約（MD本文には入れない）。
  画像転記の優先順位表: <out>/_image-priority.md と .json（機械的に取れる材料だけで、
  スコアは重要さの判定ではない。forge/image_priority.py）。

終了コード: 0=対象は全件変換 / 1=変換失敗あり（他は変換済み） / 2=使い方・入力の誤り。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import docx_revisions  # noqa: E402
import forge_tree  # noqa: E402
from forge import docx_md, image_priority, loss, pdf_md, pptx_md, xlsx_md  # noqa: E402
from forge.markup import front_matter, note, src  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def convert_image(path: Path, transcript: Path = None, rel: str = None) -> str:
    """画像はエージェント視覚読み取りの転記を入力に受ける。転記は解釈を含みうる。"""
    out = front_matter(path, "image", rel)
    if transcript is not None and transcript.exists():
        out.append(note("以下はエージェントによる視覚読み取りの転記であり、機械抽出ではない。"
                        "忠実度の機械検証の対象外（独立した抽出経路が無い）。"))
        out.append(src(path.name, f"転記ファイル {transcript.name}"))
        out.append(transcript.read_text(encoding="utf-8").rstrip())
    else:
        out.append(note("転記ファイルが無いため未変換。画像を視覚読み取りして、出力先の"
                        f"「{path.name}.transcript.md」に転記を書き、変換を再実行すること。"))
    return "\n".join(out) + "\n"




def main(argv=None, prog=None) -> int:
    ap = argparse.ArgumentParser(prog=prog, description="業務資料（docx/xlsx/pptx/pdf/png）を資料のまま Markdown にする")
    ap.add_argument("--src", type=Path, default=ROOT / "sample", help="入力フォルダまたは単一ファイル")
    ap.add_argument("--out", type=Path, default=ROOT / "md", help="出力フォルダ（フォルダ構造を保って書く）")
    ap.add_argument("--no-recursive", action="store_true", help="直下のみ（既定はサブフォルダまで再帰）")
    ap.add_argument("--images", action="store_true", help="互換用（既定で画像化する）")
    ap.add_argument("--no-images", action="store_true", help="スライド画像化（LibreOffice 描画）をしない。docx/xlsx/pptx/pdf 内の埋め込み画像の抽出・復号は止めない")
    ap.add_argument("--fail-fast", action="store_true", help="最初の変換失敗で止める（既定は残りを続行）")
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

    def transcript_for(e):
        for cand in (args.out / (e.rel + forge_tree.TRANSCRIPT_SUFFIX),
                     e.path.with_name(e.path.name + forge_tree.TRANSCRIPT_SUFFIX)):
            if cand.is_file():
                return cand
        return None

    if args.transcript is not None:
        bare = [e for e in entries if e.kind == "supported" and e.ext == ".png" and transcript_for(e) is None]
        if len(bare) != 1:
            print(f"エラー: --transcript は転記の無い png が1件のときだけ使えます（{len(bare)}件）。"
                  "画像ごとに <資料名>.transcript.md を置いてください", file=sys.stderr)
            return 2

    converted, failed, warnings, losses = [], [], [], {}
    prio_images, prio_unavailable, prio_documents = [], [], 0
    targets = [e for e in entries if e.kind == "supported"]
    # 同一バイト列の重複（旧版フォルダの複製等）は黙って両方変換せず注意として残す。
    # どちらが正かは決めない（変換自体は両方行う）
    by_hash = {}
    for e in targets:
        try:
            by_hash.setdefault(hashlib.sha256(e.path.read_bytes()).hexdigest(), []).append(e.rel)
        except OSError:
            pass
    for rels in by_hash.values():
        if len(rels) > 1:
            msg = ("同一内容（sha256 一致）の資料が複数あります: " + ", ".join(rels)
                   + "。新旧・正本の取り違えでないか人間が確かめてください（両方変換します）")
            warnings.append({"file": rels[0], "warning": msg, "duplicates": rels})
            print(f"警告: {msg}", file=sys.stderr)
    for i, e in enumerate(targets, 1):
        print(f"[{i}/{len(targets)}] 変換中: {e.rel}", file=sys.stderr, flush=True)
        if e.rel in collisions:
            failed.append({"file": e.rel, "error": "出力パスが衝突します（大文字小文字・Unicode正規化だけ違う名前）: "
                                                   + ", ".join(collisions[e.rel])})
            print(f"失敗: {e.rel}: {failed[-1]['error']}", file=sys.stderr)
            if args.fail_fast:
                break
            continue
        dest = args.out / (e.rel + ".md")
        try:
            stats = None
            if e.ext == ".docx":
                text, stats = docx_md.convert_with_stats(
                    e.path, e.rel, dest.parent / "media" / e.path.name)
            elif e.ext == ".xlsx":
                text, stats = xlsx_md.convert_with_stats(
                    e.path, e.rel, dest.parent / "media" / e.path.name)
            elif e.ext == ".pptx":
                text, stats = pptx_md.convert_with_stats(
                    e.path, None if args.no_images else dest.parent / pptx_md.IMG_REL_DIR,
                    dest.parent / "media" / e.path.name, e.rel)
            elif e.ext == ".pdf":
                text, stats = pdf_md.convert_with_stats(e.path, dest.parent / "media" / e.path.name, e.rel)
            else:   # .png
                tr = transcript_for(e) or args.transcript
                text = convert_image(e.path, tr, e.rel)
                stats = {"transcribed": bool(tr is not None and Path(tr).exists())}
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_text(text, encoding="utf-8")
            items = loss.report(e.path, stats)
            # テキスト層の無い pdf も画像は優先順位表に入れる（転記が唯一の手になるため）
            got, un = image_priority.collect(e.rel, e.ext, stats, dest.parent, args.out, e.path)
            prio_images += got
            prio_unavailable += un
            prio_documents += 1
        except docx_revisions.TrackedChangesError as ex:
            # 変更履歴は「壊れた」ではなく人間の判断待ち。件数の内訳を構造化して残す。
            # 古い出力MDは消さない（保守側の方針）が、今回の結果ではないと明記する
            stale = dest.exists()
            failed.append({"file": e.rel, "status": "tracked_changes",
                           "error": str(ex) + ("既存の出力MDが残っていますが今回の変換結果では"
                                               "ありません（使わないこと）。" if stale else ""),
                           "tracked_changes": ex.scan.as_dict(), "stale_output_present": stale})
            print(f"失敗: {e.rel}: {failed[-1]['error']}", file=sys.stderr)
            if args.fail_fast:
                break
            continue
        except pdf_md.PasswordProtectedError as ex:
            stale = dest.exists()
            failed.append({"file": e.rel, "status": "password_protected",
                           "error": str(ex) + ("既存の出力MDが残っていますが今回の変換結果では"
                                               "ありません（使わないこと）。" if stale else ""),
                           "stale_output_present": stale})
            print(f"失敗: {e.rel}: {failed[-1]['error']}", file=sys.stderr)
            if args.fail_fast:
                break
            continue
        except Exception as ex:   # 壊れた資料1件で残りを落とさない。理由は報告に残す
            stale = dest.exists()   # 壊れた PDF・上限超過・0ページ等でも、古いMDを今回の結果に見せない
            failed.append({"file": e.rel, "error": forge_tree.describe_error(ex)
                           + ("既存の出力MDが残っていますが今回の変換結果ではありません"
                              "（使わないこと）。" if stale else ""),
                           "stale_output_present": stale})
            print(f"失敗: {e.rel}: {failed[-1]['error']}", file=sys.stderr)
            if args.fail_fast:
                break
            continue
        if e.ext == ".pdf" and stats is not None and stats.no_text_layer:
            # MD・喪失レポート（と抽出できる画像）は転記の足場として書くが、本文は写せていないので失敗
            if items is not None:
                losses[e.rel] = items
            n_extracted = len({r["extracted"] for r in stats.images if r["extracted"]})
            n_unextracted = sum(1 for r in stats.images if r["reason"])
            images_note = (f"MD と抽出画像{n_extracted}件は書きました" if n_extracted else
                           "MD は書きました（抽出画像は無し）")
            if n_unextracted:
                images_note += f"（未抽出の画像配置{n_unextracted}件は喪失レポート参照）"
            failed.append({"file": e.rel, "status": "no_text_layer",
                           "error": f"全{stats.pages}ページにテキスト層の文字がありません（スキャン等）。"
                                    + images_note + "が本文の文字起こしではありません。"
                                    "画像転記か OCR 済みの写しが要ります（白紙なら写すものが無いだけです）。"})
            print(f"{e.rel} -> {dest}（テキスト層なし）", file=sys.stderr)
            print(f"失敗: {e.rel}: {failed[-1]['error']}", file=sys.stderr)
            if args.fail_fast:
                break
            continue
        print(f"{e.rel} -> {dest}")
        converted.append(e.rel)
        if getattr(stats, "track_revisions", False):
            warnings.append({"file": e.rel, "warning": docx_revisions.TRACK_REVISIONS_WARNING})
            print(f"警告: {e.rel}: {docx_revisions.TRACK_REVISIONS_WARNING}", file=sys.stderr)
        if items is not None:
            losses[e.rel] = items

    forge_tree.print_skipped(entries)
    skipped = [{"file": e.rel, "reason": e.reason} for e in entries if e.kind == "skipped"]
    done = set(converted) | {f["file"] for f in failed}
    not_attempted = [e.rel for e in entries if e.kind == "supported" and e.rel not in done]
    (args.out / "_convert-report.json").write_text(json.dumps(
        {"recursive": not args.no_recursive,   # 入力の絶対パスは書かない（個人のパスを成果物に残さない）
         "converted": converted, "skipped": skipped, "failed": failed, "warnings": warnings,
         "not_attempted": not_attempted},
        ensure_ascii=False, indent=2), encoding="utf-8")
    (args.out / "_loss.json").write_text(json.dumps(losses, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"変換 {len(converted)}件 / 対象外 {len(skipped)}件 / 失敗 {len(failed)}件 / 警告 {len(warnings)}件"
          f"（記録: {args.out / '_convert-report.json'}）")
    prio = image_priority.write(args.out, prio_images, prio_unavailable, prio_documents)
    print(f"画像転記の優先順位表（未転記 {prio['untranscribed']}件 / 転記済み {prio['transcribed']}件 / "
          f"転記できない・対象外 {prio['unavailable']}件。スコアは重要さの判定ではない）"
          f"-> {args.out / '_image-priority.md'}")
    print(f"喪失レポート（数えた範囲。0 は『数えた範囲では無い』の意味）-> {args.out / '_loss.json'}")
    for name, items in losses.items():
        print("  " + loss.summary_line(name, items))
    if failed:
        print("失敗した資料は変換できていない（上の「失敗:」と _convert-report.json を確認）。", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
