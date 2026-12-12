"""索引（_index.md）への機械的な題名・見出しの手がかり。

規模測定（2026-12-13）で、索引に中身の手がかりが無いため下流役が棚卸しで
全正本の冒頭を開いた。ここは解釈・要約をせず、**正本MDに既にある文字列**を
出所ラベルつきで抜くだけである（Office の文書プロパティ題名だけ docProps から
直接読む。正本冒頭の文書プロパティ行にも同じ値が出ているが、区切り文字を
含む題名を行の切り分けで壊さないため）。「冒頭」は題名の判定ではない:
表紙が段落スタイルでない資料、見出しの無い様式、名前と中身が違う資料では
見出しだけでは分からないため、本文の最初の行をそのまま「冒頭」と名乗る。

状態のあるものは生きている題名に見せない。隠し文字・白文字の注記がある
docx の塊、非表示行、非表示スライド・非表示図形・スライド外の図形、PDF の
白文字・不可視の描画行は使わない。非表示シートは状態つきで名前を出し、
白い文字色のスライド題名（色地の題名でありうる）は文字色を添える。
失敗した資料と単独 PNG からは抜かない（呼び出し側で分ける）。
"""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

_NOTE = "> 【変換器】"
_STRUCT = re.compile(r"^(#{2,3}) 〔(.*)〕$")
_HEADING = re.compile(r"^(#{1,6}) (.+)$")
_TABLE_SEP = re.compile(r"^\|(?:---\|)+$")
_ITEM_MAX = 100
_OPENING_MAX = 120


def _clip(text: str, limit: int = _ITEM_MAX) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[:limit] + "…（切り詰め）"


def _clue(label: str, items, limit: int = _ITEM_MAX):
    items = [_clip(t, limit) for t in items if t and t.strip()]
    return {"label": label, "items": items} if items else None


def _docprops_title(path: Path):
    try:
        with zipfile.ZipFile(path) as z:
            root = ET.fromstring(z.read("docProps/core.xml"))
    except Exception:   # 読めない docProps で変換を落とさない（正本側に事実が残る）
        return None
    for el in root.iter():
        if el.tag.split("}")[-1] == "title" and (el.text or "").strip():
            return el.text.strip()
    return None


def _without_embedded(lines):
    """埋め込みブックの塊を除く（ホスト資料の見出し・シート名と混ぜない）。"""
    out, depth = [], 0
    for line in lines:
        if line.startswith("<!-- embedded-xlsx "):
            depth += 1
        elif line.startswith("<!-- /embedded-xlsx"):
            depth = max(0, depth - 1)
        elif not depth:
            out.append(line)
    return out


def _docx(lines):
    # 出所コメントごとの塊で見る。状態注記は段落の直前・表の直後の両方に
    # ありうるため、注記のある塊は丸ごと手がかりにしない（保守側）
    chunks, cur = [], []
    for line in lines:
        if line.startswith("<!-- src:") or _STRUCT.match(line):
            chunks.append(cur)
            cur = [line]
        else:
            cur.append(line)
    chunks.append(cur)
    opening, top, any_head = [], [], []
    for chunk in chunks:
        if chunk and (m := _STRUCT.match(chunk[0])) and (
                m.group(2).startswith("付随パーツ:") or m.group(2) == "アンカー不明のコメント"):
            break   # ヘッダ・脚注・コメントの見出しを本文の見出しに見せない
        if any(c.startswith(_NOTE + "隠し文字:") or c.startswith(_NOTE + "白文字:")
               for c in chunk):
            continue
        for line in chunk:
            s = line.strip()
            if (not s or s.startswith(("<!--", ">")) or _STRUCT.match(s)
                    or _TABLE_SEP.match(s)):
                continue
            if m := _HEADING.match(s):
                (top if len(m.group(1)) == 1 else any_head).append(m.group(2))
                s = m.group(2)
            if len(opening) < 3:
                opening.append(s)
    return [_clue("冒頭", opening, _OPENING_MAX),
            _clue("最上位見出し", top[:8]) if top else _clue("見出し", any_head[:6])]


def _xlsx(lines):
    sheets, current = [], None
    for line in lines:
        if (m := _STRUCT.match(line)) and m.group(2).startswith("シート: "):
            current = {"name": m.group(2)[len("シート: "):], "state": "", "rows": []}
            sheets.append(current)
        elif (m := _STRUCT.match(line)) and m.group(1) == "##":
            current = None
        elif current is not None and line.startswith(_NOTE + "状態="):
            current["state"] = line[len(_NOTE + "状態="):].split(";")[0].strip()
        elif current is not None and re.match(r"- 行\d+: ", line):
            current["rows"].append(line)   # 非表示行は「- 行N [非表示行]:」で当たらない
    names = [s["name"] + (f"（状態={s['state']}）"
                          if s["state"] and s["state"] != "visible" else "")
             for s in sheets[:12]]
    if len(sheets) > 12:
        names.append(f"ほか{len(sheets) - 12}シート")
    first = next((s for s in sheets if s["state"] in ("", "visible") and s["rows"]), None)
    return [_clue("シート名", names),
            _clue(f"冒頭（シート「{first['name']}」）" if first else "冒頭",
                  first["rows"][:2] if first else [], _OPENING_MAX)]


def _pptx(lines):
    titles, first_text, slide, hidden = [], [], None, False
    i = 0
    while i < len(lines):
        line = lines[i]
        if m := _STRUCT.match(line):
            if mm := re.fullmatch(r"スライド (\d+)", m.group(2)):
                slide, hidden = int(mm.group(1)), False
            elif m.group(1) == "##":
                slide = None   # コメント・マスタ・画像一覧
            i += 1
            continue
        if slide is None:
            i += 1
            continue
        if line.startswith(_NOTE + "このスライドは非表示スライド"):
            hidden = True
        if (line.startswith(_NOTE)
                and re.search(r"プレースホルダ=(?:title|ctrTitle):", line)
                and not hidden and "非表示(hidden)設定" not in line
                and "スライド領域の外に完全にはみ出している" not in line):
            j = i + 1
            while j < len(lines) and lines[j].startswith(_NOTE):
                j += 1   # フィールド・重なり等の注記
            text = []
            while (j < len(lines) and lines[j].strip()
                   and not lines[j].startswith(("<!--", _NOTE))
                   and not _STRUCT.match(lines[j])):
                text.append(lines[j].strip())
                j += 1
            if text and len(titles) < 8:
                colors = line.split("文字色=")[1].split(";")[0] if "文字色=" in line else ""
                state = "（文字色FFFFFF）" if "FFFFFF" in colors else ""
                titles.append(f"スライド{slide}: " + " ".join(text) + state)
            i = j
            continue
        s = line.strip()
        if (s and not hidden and not s.startswith(("<!--", ">", "|"))
                and (not first_text
                     or (slide == first_text[0][0] and len(first_text) < 3))):
            first_text.append((slide, s))
        i += 1
    if titles:
        return [_clue("スライド題名（タイトル枠）", titles)]
    return [_clue(f"冒頭（スライド{first_text[0][0]}）" if first_text else "冒頭",
                  [t for _, t in first_text], _OPENING_MAX)]


def _pdf(lines):
    title, marks, opening, page = None, [], [], None
    for i, line in enumerate(lines):
        if line == _NOTE + "文書情報 Title（次行に原文）" and i + 1 < len(lines):
            title = lines[i + 1].removeprefix("> ")
        elif m := re.match(re.escape(_NOTE) + r"しおり 深さ\d+ 行き先=(\S+)（次行に原文）$", line):
            if i + 1 < len(lines) and len(marks) < 8:
                marks.append(lines[i + 1].removeprefix("> ") + f"（{m.group(1)}）")
        elif (m := _STRUCT.match(line)) and (mm := re.fullmatch(r"ページ (\d+)", m.group(2))):
            page = int(mm.group(1))
        elif page == 1 and line.startswith("- y=") and len(opening) < 2:
            if re.search(r"\[[^\]]*(?:白文字|不可視)[^\]]*\]", line):
                continue
            body = line.split(": ", 1)[1] if ": " in line else line
            opening.append(re.sub(r"\[[^\]]*\] ", "", body))
    return [_clue("文書情報 Title", [title] if title else []),
            _clue("しおり", marks), _clue("冒頭（1ページ目）", opening, _OPENING_MAX)]


def extract(path: Path, ext: str, canonical: str) -> list:
    """変換済み資料1件分の手がかり [{"label", "items"}]。正本は変えない。"""
    if ext == ".png":
        return []
    lines = _without_embedded(canonical.splitlines())
    clues = []
    if ext in (".docx", ".xlsx", ".pptx"):
        clues.append(_clue("文書プロパティ題名",
                           [t] if (t := _docprops_title(path)) else []))
    clues += {".docx": _docx, ".xlsx": _xlsx, ".pptx": _pptx, ".pdf": _pdf}[ext](lines)
    return [c for c in clues if c]
