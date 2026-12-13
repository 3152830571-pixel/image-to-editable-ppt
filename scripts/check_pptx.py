"""Compare editable objects, text, cells and optional PowerPoint previews with the task."""
import argparse
import json
import sys
from collections import Counter
from pathlib import Path

from inspect_pptx import digest, inspect


def load(path):
    return Path(path).read_text(encoding="utf-8-sig")


def norm(value):
    return "".join(str(value).split())


def cells(tables):
    return [[[norm(x) for x in row] for row in table] for table in tables]


def validate_render(info, report_path, errors):
    report = json.loads(load(report_path))
    count = len(info["slides"])
    records = report["previews"]
    if report["sha256"].lower() != info["sha256"]:
        errors.append("Render belongs to another PPTX")
    if report["slideCount"] != count or [r["slide"] for r in records] != list(range(1, count + 1)):
        errors.append("Missing, duplicate or unordered previews")
    for r in records:
        i = r["slide"]
        expected = Path(report_path).parent / f"slide-{i:02d}.png"
        if not expected.is_file() or expected.read_bytes()[:8] != b"\x89PNG\r\n\x1a\n" or (
                digest(expected) != r.get("sha256", "").lower()):
            errors.append(f"{i}: missing or modified PNG")
        for item in r["textObjects"]:
            if item["overflow"]:
                errors.append(f"{i}: overflowing text in {item['name']}")


def check(pptx, manifest, render=None, spec=None):
    info = inspect(pptx)
    pages, errors = [], []
    size = info["slideSizeInches"]
    width, height = size["cx"], size["cy"]
    count = len(info["slides"])
    if count == 0 or count != len(manifest["pages"]):
        errors.append("Slide count differs from transcript or deck is empty")
    if spec is not None:
        if count != len(spec["slides"]):
            errors.append("Slide count differs from layout")
        if abs(spec["width"] - width) > .002 or abs(spec["height"] - height) > .002:
            errors.append("Slide dimensions differ from layout")
    for i, slide in enumerate(info["slides"], 1):
        objects = slide["objects"]
        texts = [o["text"] for o in objects if o.get("text")]
        tables = [o["cells"] for o in objects if o["type"] == "table"]
        counts = {
            "text": len(texts),
            "shape": sum(o["type"] in ("sp", "cxnSp") and not o.get("text") for o in objects),
            "image": sum(o["type"] == "pic" for o in objects),
            "table": len(tables),
            "chart": sum(o["type"] == "chart" for o in objects),
        }
        pages.append({"page": i, "native": counts})
        if not any(counts[k] for k in ("text", "shape", "table", "chart")):
            errors.append(f"{i}: no editable objects")
        for o in objects:
            b = o.get("bounds", {})
            if not all(k in b for k in ("x", "y", "cx", "cy")):
                continue
            if o["type"] == "pic" and b["cx"] * b["cy"] >= .94 * width * height:
                errors.append(f"{i}: full-slide picture")
            if (min(b["x"], b["y"]) < -.02 or b["x"] + b["cx"] > width + .02
                    or b["y"] + b["cy"] > height + .02):
                errors.append(f"{i}: outside slide: {o['name']}")
        if spec and i <= len(spec["slides"]):
            expected = Counter(o["type"] for o in spec["slides"][i - 1]["objects"])
            if expected != Counter(counts):
                errors.append(f"{i}: layout expected {dict(expected)}, found {counts}")
        if i > len(manifest["pages"]):
            continue
        page = manifest["pages"][i - 1]
        expected = page["expectedText"]
        if not isinstance(expected, list) or not all(isinstance(t, str) for t in expected):
            raise ValueError(f"{i}: expectedText must be a list of strings")
        if "sourcePages" in manifest and "tables" not in page:
            # Previous studio manifests mixed captions, fragments and cell values.
            expected_tables = [page[k] for k in ("evidence", "table", "comparison") if k in page]
            all_text = [norm(t) for t in texts + [v for t in tables for r in t for v in r]]
            for t in expected:
                if norm(t) and not any(norm(t) in actual for actual in all_text):
                    errors.append(f"{i}: missing fragment {t!r}")
            pages[-1]["textMode"] = "legacy fragments"
        else:
            expected_tables = page.get("tables", [])
            got = Counter(norm(t) for t in texts if norm(t))
            want = Counter(norm(t) for t in expected if norm(t))
            if want != got:
                errors.append(f"{i}: missing {dict(want - got)}, unexpected {dict(got - want)}")
        if cells(tables) != cells(expected_tables):
            errors.append(f"{i}: native table cells differ from transcript")
        for key, value in page.get("counts", {}).items():
            if key not in counts or counts[key] != value:
                errors.append(f"{i}: expected {value} {key} objects")
    if render:
        validate_render(info, render, errors)
    return {"sha256": info["sha256"], "slideCount": count, "slides": pages, "slideSizeInches": size,
            "passed": not errors, "rendered": bool(render), "visualReview": "pending", "errors": errors}


def save_report(path, result):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("x", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)
    print(json.dumps({k: result[k] for k in ("passed", "slideCount", "rendered", "errors")},
                     ensure_ascii=False))
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--content", type=Path, required=True)
    ap.add_argument("--spec", type=Path)
    ap.add_argument("--render-report", type=Path)
    ap.add_argument("--out", type=Path, required=True)
    args = ap.parse_args()
    result = check(args.pptx, json.loads(load(args.content)), args.render_report,
                   json.loads(load(args.spec)) if args.spec else None)
    sys.exit(save_report(args.out, result))
