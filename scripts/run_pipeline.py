"""Build a new version, optionally apply a PowerPoint layout, render and verify."""
import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

from check_pptx import check, load, save_report
from inspect_pptx import digest

HERE = Path(__file__).resolve().parent


def office(script, *params):
    shell = shutil.which("pwsh") or "powershell.exe"
    subprocess.run([shell, "-NoProfile", "-NonInteractive", "-File",
                    str(HERE / script), *map(str, params)], check=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--spec", required=True, type=Path, help="layout JSON")
    ap.add_argument("--content", required=True, type=Path, help="independent transcript JSON")
    ap.add_argument("--out", required=True, type=Path, help="new revision directory")
    ap.add_argument("--reference", type=Path, help="trusted .pptx with the desired master")
    ap.add_argument("--reference-slide", type=int, default=1, help="1-based slide number")
    ap.add_argument("--no-render", action="store_true", help="structural checks only")
    args = ap.parse_args()
    if (args.reference or not args.no_render) and os.name != "nt":
        ap.error("PowerPoint automation requires Windows. Use --no-render without --reference.")
    if args.reference and (args.reference.suffix.lower() != ".pptx" or not args.reference.is_file()):
        ap.error("Expected an existing .pptx reference")
    if args.reference_slide < 1:
        ap.error("Reference slide numbering starts at 1")
    spec = json.loads(load(args.spec))
    transcript = json.loads(load(args.content))
    if len(spec["slides"]) != len(transcript["pages"]):
        ap.error("Transcript and layout page counts differ")
    out = args.out.resolve()
    if out.exists():
        ap.error("Revision already exists. Choose a fresh --out directory.")
    base = args.spec.resolve().parent
    images = []
    for slide in spec["slides"]:
        for obj in slide["objects"]:
            if obj["type"] != "image":
                continue
            file = (base / obj["path"]).resolve(strict=True)
            if not file.is_relative_to(base) or not file.is_file():
                ap.error("Image must be local to the spec directory")
            images.append((obj, file))
    out.mkdir(parents=True, exist_ok=False)
    source = out / "source"
    source.mkdir()
    # Save only the files used in this revision. Rebase paths for independent replay.
    for index, (obj, file) in enumerate(images, 1):
        obj["path"] = f"asset-{index}{file.suffix.lower()}"
        shutil.copyfile(file, source / obj["path"])
    snapshot = source / "spec.json"
    snapshot.write_text(json.dumps(spec, indent=2, ensure_ascii=False), encoding="utf-8")
    shutil.copyfile(args.content, source / "content.json")
    final = out / "editable.pptx"
    draft = source / "content.pptx" if args.reference else final
    subprocess.run(["node", HERE / "generate_pptx.mjs", snapshot, draft], check=True)
    reference_hash = None
    if args.reference:
        reference_hash = digest(args.reference)
        office("apply_reference_multi.ps1", "-ContentPptx", draft, "-ReferencePptx",
               args.reference.resolve(), "-OutputPptx", final, "-ReferenceSlide", args.reference_slide)
        if digest(args.reference) != reference_hash:
            raise RuntimeError("Template changed during composition")
    report = None
    if not args.no_render:
        office("render_powerpoint.ps1", "-Pptx", final, "-OutDir", out / "preview")
        report = out / "preview" / "render-report.json"
    result = check(final, transcript, report, spec)
    if reference_hash:
        result.update(referenceSha256=reference_hash, referenceSlide=args.reference_slide)
    code = save_report(out / "checks.json", result)
    print("Review each PNG against its source." if report else "No render. Visual review pending.")
    return code


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.exit(main())
