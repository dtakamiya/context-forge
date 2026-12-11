import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "tools"))
from ingest import ingest_transcript, _range_covers_row  # noqa: E402
from validate import validate, detection_rate  # noqa: E402

INTER = {"blocks": [
    {"id": "SRC-DOCX-0001", "file": "a.docx", "kind": "paragraph", "locator": "段落1", "text": "x"},
    {"id": "SRC-XLSX-0001", "file": "a.xlsx", "kind": "row", "locator": "シート「s」 A1:B1", "text": "y"},
]}


def base():
    return {
        "terms": [], "rules": [], "questions": [],
        "requirements": [{"id": "REQ-01", "title": "t", "sources": ["SRC-DOCX-0001"]}],
        "usecases": [{"id": "UC-01", "title": "u", "sources": ["SRC-XLSX-0001"],
                      "refs": ["REQ-01"],
                      "main_flow": [{"actor": "human:申請者", "step": "申請する"},
                                    {"actor": "service:貸出サービス", "step": "登録する"}]}],
    }


def test_clean():
    r = validate(INTER, base())
    assert r["errors"] == [] and r["src_referenced"] == 2 and r["unreferenced"] == []


def test_missing_source_and_dangling_ref():
    s = base()
    s["requirements"][0]["sources"] = []
    s["usecases"][0]["refs"] = ["REQ-99"]
    errs = validate(INTER, s)["errors"]
    assert any("出所なし" in e for e in errs) and any("参照切れ" in e for e in errs)


def test_duplicate_and_fake_source():
    s = base()
    s["rules"] = [{"id": "REQ-01", "title": "dup", "sources": ["SRC-DOCX-9999"]}]
    errs = validate(INTER, s)["errors"]
    assert any("ID重複" in e for e in errs) and any("実在しない" in e for e in errs)


def test_actor_required():
    s = base()
    s["usecases"][0]["main_flow"][1] = {"step": "誰がやるか不明"}
    assert any("actorなし" in e for e in validate(INTER, s)["errors"])


def test_transcript(tmp_path):
    p = tmp_path / "image-transcript.md"
    p.write_text("前置き\n\n## SRC-IMG-0001 | 申請ボックス\n申請する\n\n"
                 "## SRC-IMG-0002 | 分岐\n金額で分岐\n", encoding="utf-8")
    blocks = ingest_transcript(p)
    assert [b["id"] for b in blocks] == ["SRC-IMG-0001", "SRC-IMG-0002"]
    assert blocks[1]["locator"] == "分岐"


def test_merged_range():
    assert _range_covers_row("A1:F2", 2) and not _range_covers_row("A1:F2", 3)


def test_detection_rate():
    s = base()
    s["questions"] = [{"id": "Q-01", "type": "矛盾", "title": "貸出期間",
                       "detail": "14日と10日", "sources": ["SRC-DOCX-0001"]}]
    gt = [{"id": "GT-01", "type": "矛盾", "keywords": ["貸出期間", "14日"]},
          {"id": "GT-02", "type": "欠け", "keywords": ["保持期間", "個人情報"]}]
    d = detection_rate(s, gt)
    assert d["detected"] == 1 and d["total"] == 2


if __name__ == "__main__":
    import tempfile
    fns = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_")]
    for name, fn in fns:
        if fn.__code__.co_argcount:
            with tempfile.TemporaryDirectory() as d:
                fn(Path(d))
        else:
            fn()
        print("ok", name)
    print(f"{len(fns)} tests passed")
