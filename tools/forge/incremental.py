"""増分変換の状態（<出力>/_convert-state.json）と依存指紋。

設計の正本は DESIGN.md「増分変換と人間向け索引」。要点:

- 増分の単位は資料1件。資料のバイト列・ツール（変換コード全ファイルの
  ハッシュ＋版表記＋Python＋依存パッケージの版）・その資料に効く設定・
  転記ファイル・描画環境（pptx）のどれかが変われば、その資料だけ再変換する。
  時刻（mtime）は使わない（複製・展開で変わり、中身が同じでも変わるため）。
- 全体レポート（_convert-report / _loss / _image-priority / _index）は毎回、
  今回変換した資料の結果と状態に残した資料ごとの結果から組み直す。
  実行時刻や「今回は再利用した」等の実行ごとの情報はファイルに書かない
  （標準出力だけ）。だから同じ入力・同じ転記・ガイド・同じ環境では、
  増分実行と全件変換（--full）の出力ファイルは一致するはずである
  （例外は DESIGN.md の非決定部分の一覧）。
- 状態は機械用で、手で直すものではない。壊れている・版が違う状態は
  警告して無視し、全件変換する（不明な既存ファイルは消さない）。
- 正本MD・抽出画像・スライド画像はツール所有（状態にハッシュつきで記録し、
  欠け・改変があれば再変換して上書きし、資料が消えれば記録分だけ消す）。
  ガイド・転記・メモは人間の仕事なので、変換は一切触らない。
"""
from __future__ import annotations

import hashlib
import json
import os
import platform
import shutil
import subprocess
import tempfile
import re
from pathlib import Path

from .markup import CONVERTER_VERSION

STATE_NAME = "_convert-state.json"
SCHEMA = 1
_TOOLS = Path(__file__).resolve().parent.parent
# ガイド専用コードは変換結果に効かないので、ツール指紋から外す
_GUIDE_ONLY = {"pptx_guide.py", "pptx_candidates.py"}
_PACKAGES = ("python-docx", "openpyxl", "python-pptx", "Pillow", "lxml",
             "pdfminer.six", "pypdf")


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def atomic_write_text(p: Path, text: str) -> None:
    """同じフォルダの一時ファイルへ書いて置き換える（途中で落ちても半端な実体を残さない）。"""
    p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".forge-tmp-", dir=str(p.parent))
    try:
        # newline="\n": WindowsでもLF（正本のバイト列を環境依存にしない）
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        os.replace(tmp, p)
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


def atomic_write_json(p: Path, data) -> None:
    atomic_write_text(p, json.dumps(data, ensure_ascii=False, indent=2, sort_keys=False))


def _code_hash() -> str:
    files = [_TOOLS / "forge_md.py", _TOOLS / "forge_tree.py", _TOOLS / "docx_revisions.py"]
    files += sorted(q for q in (_TOOLS / "forge").glob("*.py") if q.name not in _GUIDE_ONLY)
    h = hashlib.sha256()
    for q in files:
        h.update(q.relative_to(_TOOLS).as_posix().encode("utf-8") + b"\0")
        h.update(q.read_bytes() + b"\0")
    return h.hexdigest()


def tool_fingerprint() -> dict:
    """変換コード・版・Python・依存パッケージ。どれか変われば全件無効化される。

    フォントの追加・OS の更新等、描画に効いてもここに現れないものは検出できない
    （心当たりがあれば --full。docs/limitations.md）。
    """
    from importlib import metadata
    pkgs = {}
    for name in _PACKAGES:
        try:
            pkgs[name] = metadata.version(name)
        except Exception:
            pkgs[name] = None
    return {"converter_version": CONVERTER_VERSION, "code_sha256": _code_hash(),
            "python": platform.python_version(), "packages": pkgs}


def _version_line(cmd) -> str:
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=15)
        text = (r.stdout or "") + (r.stderr or "")
        return text.strip().splitlines()[0].strip() if text.strip() else "不明"
    except Exception:
        return "不明"


def render_environment() -> dict:
    """スライド画像化の外部コマンド（有無と版。絶対パスは記録しない）。"""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    ppm = shutil.which("pdftoppm")
    return {"soffice": _version_line([soffice, "--version"]) if soffice else None,
            "pdftoppm": _version_line([ppm, "-v"]) if ppm else None}


_RESERVED = {STATE_NAME, "_convert-report.json", "_loss.json", "_index.md",
             "_image-priority.md", "_image-priority.json", "_fidelity.json"}


def safe_output_rel(rel) -> bool:
    """状態に記録されたツール所有出力として消してよい相対パスか。

    状態は機械用だが、手直し・取り違えで ../ やガイド・転記・全体レポートを
    指していても、削除や再利用の根拠にしない。
    """
    return (isinstance(rel, str) and rel and not rel.startswith("/")
            and all(part not in ("", ".", "..") for part in rel.split("/"))
            and rel not in _RESERVED
            and not rel.endswith((".guide.md", ".transcript.md", ".notes.md")))


def _valid_record(rec) -> bool:
    return (isinstance(rec, dict) and isinstance(rec.get("fingerprint"), dict)
            and isinstance(rec.get("result"), dict)
            and isinstance(rec.get("outputs"), dict)
            and all(safe_output_rel(k) and isinstance(v, str)
                    and re.fullmatch(r"[0-9a-f]{64}", v)
                    for k, v in rec["outputs"].items()))


def load_state(out: Path):
    """(状態 dict, 警告文字列)。無い・壊れている・版違いは空の状態で全件変換。"""
    p = out / STATE_NAME
    empty = {"schema": SCHEMA, "scope": None, "documents": {}}
    if not p.is_file():
        return empty, ""
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        if not isinstance(data, dict) or data.get("schema") != SCHEMA \
                or not isinstance(data.get("documents"), dict):
            raise ValueError("形式が違う")
        docs = data["documents"]
        valid = {k: v for k, v in docs.items()
                 if isinstance(k, str) and _valid_record(v)}
        data["documents"] = valid
        if len(valid) != len(docs):
            return data, (f"増分状態（{STATE_NAME}）の記録{len(docs) - len(valid)}件が"
                          "壊れているか出力先の外・ガイド等を指すため無視します"
                          "（その分は再変換し、不明な既存ファイルは消しません）")
        return data, ""
    except Exception as ex:
        return empty, (f"増分状態（{STATE_NAME}）を読めないため無視して全件変換します"
                       f"（{type(ex).__name__}: {ex}）。不明な既存ファイルは消しません")


def outputs_intact(out: Path, outputs: dict) -> bool:
    """記録したツール所有出力が全部、記録どおりのバイト列で実在するか。"""
    if not outputs:
        return False
    for rel, digest in outputs.items():
        if not safe_output_rel(rel):
            return False
        p = out / rel
        try:
            if not p.is_file() or sha256_file(p) != digest:
                return False
        except OSError:
            return False
    return True


def remove_outputs(out: Path, rels) -> list:
    """記録済みのツール所有出力だけを消す。空になったフォルダは畳む（出力ルートは残す）。"""
    removed = []
    for rel in sorted(r for r in rels if safe_output_rel(r)):
        p = out / rel
        # 途中のシンボリックリンクで出力先の外へ出る削除はしない
        try:
            if out.resolve() not in p.parent.resolve().parents and p.parent.resolve() != out.resolve():
                continue
        except OSError:
            continue
        try:
            if p.is_file() or p.is_symlink():
                p.unlink()
                removed.append(rel)
        except OSError:
            continue
        d = p.parent
        while d != out and out in d.parents:
            try:
                d.rmdir()          # 空のときだけ成功する（ガイド・転記があれば残る）
            except OSError:
                break
            d = d.parent
    return removed
