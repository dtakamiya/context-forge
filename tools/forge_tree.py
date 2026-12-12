"""入力ツリーの走査: 変換器・検証器・ガイドで「何が対象か」の範囲を1つに保つ。

検証器（verify_fidelity.py）の抽出経路は変換器と独立のままだが、対象ファイルの
列挙だけはここを共有する。別々に書くと、変換した範囲と検証した範囲がずれて
「検証していない資料が黙って残る」事故になるため。

規約:
- 既定でサブフォルダを再帰し、出力はフォルダ構造を保つ（<out>/<相対パス>.md）。
  別フォルダの同名ファイルはこれで衝突しない。--no-recursive は直下のみ。
- 対象外は黙って飛ばさない。全項目を理由つきで返す（呼び出し側が表示・記録する）。
    隠しファイル/フォルダ（. で始まる。AppleDouble ._、.git 等。フォルダは中に入らない）
    Office 一時ファイル（~$ で始まる）
    画像転記ファイル（*.transcript.md。変換の入力ではなく添え物）
    未対応の拡張子（.doc/.xls/.ppt/.jpg 等。対応は .docx/.xlsx/.pptx/.pdf/.png）
    シンボリックリンク（フォルダは循環・範囲外参照の恐れがあるため辿らない。
      ファイルも、指定フォルダの外を黙って読まないため対象外にする）
    出力フォルダ自体（入力の中に出力がある場合。再帰が自分の出力を食わない）
- 出力 = 入力、または入力が出力の中にある場合はエラー（出力を入力へ書き戻しうる）。
- 大文字小文字・Unicode 正規化（NFC/NFD）だけが違う出力パスは衝突として扱う
  （macOS 等では同じファイルになる。片方を黙って上書きしない）。
"""
from __future__ import annotations

import unicodedata
import zipfile
from dataclasses import dataclass
from pathlib import Path

SUPPORTED = (".docx", ".xlsx", ".pptx", ".pdf", ".png")
TRANSCRIPT_SUFFIX = ".transcript.md"


@dataclass
class Entry:
    path: Path          # 実パス
    rel: str            # 入力ルートからの相対パス（/ 区切り。レポートの鍵）
    kind: str           # "supported" | "skipped"
    reason: str = ""    # skipped の理由（supported は空）

    @property
    def ext(self) -> str:
        return self.path.suffix.lower()



def describe_error(ex: Exception) -> str:
    """壊れた資料の理由を、例外名だけで終わらせず次の手つきで言う（詳細は末尾に残す）。"""
    detail = f"{type(ex).__name__}: {ex}"
    if type(ex).__name__ in ("PdfLimitError", "PdfNoPagesError") or "確認できません" in str(ex) or str(ex) == "ページがありません":
        return str(ex)   # 上限超過等は破損ではない。既存の正確な理由をそのまま
    if isinstance(ex, zipfile.BadZipFile):
        return ("Office ファイルとして開けません（zip でない、または破損の疑い）。"
                "元のアプリで開けるか確かめ、開ければ再保存した写し、開けなければ再入手した写しを用意してください"
                f"（{detail}）")
    if isinstance(ex, (KeyError, FileNotFoundError)):
        return (f"資料の中の必要なパーツが見つかりません（破損・不完全な保存の疑い）。"
                f"元のアプリで再保存した写しを用意してください（{detail}）")
    return f"資料を読めませんでした（破損の疑い。元のアプリで開けるか確かめてください）（{detail}）"


def collision_key(rel: str) -> str:
    """出力パスの衝突判定用（大文字小文字・Unicode 正規化の違いを潰す）。"""
    return unicodedata.normalize("NFC", rel).casefold()


def _skip_reason(p: Path):
    """ファイル1件の対象外理由。対象なら None。"""
    name = p.name
    if name.startswith("~$"):
        return "Office 一時ファイル（~$）"
    if name.startswith("."):
        return "隠しファイル" + ("（AppleDouble）" if name.startswith("._") else "")
    if name.lower().endswith(TRANSCRIPT_SUFFIX):
        return "画像転記ファイル（変換の添え物）"
    if p.suffix.lower() not in SUPPORTED:
        return f"未対応の形式（{p.suffix or '拡張子なし'}。対応は {'/'.join(SUPPORTED)}）"
    return None


def check_roots(src: Path, out: Path = None) -> str:
    """入力/出力の位置関係のエラー文字列（問題なければ空）。出力が入力の中にあるのは可。"""
    if out is None:
        return ""
    s, o = src.resolve(), out.resolve()
    if s.is_file():
        if o == s:
            return "出力先が入力ファイル自体です"
        return ""       # 単一ファイル入力は再帰しないので、出力が近くても自分を食わない
    if s == o:
        return "出力先が入力フォルダ自体です（変換結果が資料フォルダに混ざります）"
    if s in o.parents:
        return ""       # 出力が入力の中: 走査でそのサブツリーを除外する
    if o in s.parents:
        return "入力フォルダが出力先の中にあります（構造を保った出力が入力へ書き戻りえます）"
    return ""


def scan(src: Path, out: Path = None, recursive: bool = True) -> list:
    """src（フォルダまたは単一ファイル）を走査して Entry の一覧を相対パス順で返す。

    out を渡すと、入力の中にある出力サブツリーを1項目の skipped として除外する。
    """
    if src.is_symlink():
        return [Entry(src, src.name, "skipped", "シンボリックリンク（辿らない）")]
    if src.is_file():
        r = _skip_reason(src)
        return [Entry(src, src.name, "skipped" if r else "supported", r or "")]
    out_resolved = out.resolve() if out is not None else None
    entries = []

    def walk(d: Path, prefix: str):
        try:
            children = sorted(d.iterdir(), key=lambda p: p.name)
        except OSError as ex:
            entries.append(Entry(d, prefix.rstrip("/") or d.name, "skipped",
                                 f"フォルダを読めない（{type(ex).__name__}: {ex}）"))
            return
        if not children and prefix:
            entries.append(Entry(d, prefix.rstrip("/"), "skipped", "空フォルダ"))
            return
        for p in children:
            rel = prefix + p.name
            if p.is_symlink():
                entries.append(Entry(p, rel, "skipped", "シンボリックリンク（辿らない）"))
            elif p.is_dir():
                if out_resolved is not None and p.resolve() == out_resolved:
                    entries.append(Entry(p, rel, "skipped", "出力フォルダ自体（再帰から除外）"))
                elif p.name.startswith("."):
                    entries.append(Entry(p, rel, "skipped", "隠しフォルダ（中に入らない）"))
                elif p.name.startswith("~$"):
                    entries.append(Entry(p, rel, "skipped", "Office 一時フォルダ（~$）"))
                elif not recursive:
                    entries.append(Entry(p, rel, "skipped", "サブフォルダ（--no-recursive のため対象外）"))
                else:
                    walk(p, rel + "/")
            elif p.is_file():
                r = _skip_reason(p)
                entries.append(Entry(p, rel, "skipped" if r else "supported", r or ""))
            else:
                entries.append(Entry(p, rel, "skipped", "通常ファイルでもフォルダでもない"))

    walk(src, "")
    return sorted(entries, key=lambda e: e.rel)


def output_collisions(entries) -> dict:
    """出力MDパスが衝突する supported 項目 {rel: 衝突相手の rel 一覧}。"""
    by_key = {}
    for e in entries:
        if e.kind == "supported":
            by_key.setdefault(collision_key(e.rel + ".md"), []).append(e.rel)
    return {rel: [x for x in rels if x != rel]
            for rels in by_key.values() if len(rels) > 1 for rel in rels}


def print_skipped(entries, label: str = "対象外") -> None:
    skipped = [e for e in entries if e.kind == "skipped"]
    if skipped:
        print(f"{label} {len(skipped)}件（変換・検証していない）:")
        for e in skipped:
            print(f"  - {e.rel}: {e.reason}")
