"""Read native slide objects in presentation order, including layout/master attribution."""
import argparse
import collections
import hashlib
import json
import posixpath
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}
EMU = 914400


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def relationships(z, part):
    folder, name = posixpath.split(part)
    rel = posixpath.join(folder, "_rels", name + ".rels")
    if rel not in z.namelist():
        return {}
    return {e.get("Id"): (e.get("Type").split("/")[-1],
                          posixpath.normpath(posixpath.join(folder, e.get("Target"))).lstrip("/"))
            for e in ET.fromstring(z.read(rel)) if e.get("TargetMode") != "External"}


def text(node):
    return "\n".join("".join(t.text or "" for t in p.findall(".//a:t", NS))
                     for p in node.findall(".//a:p", NS)).strip()


def read_objects(z, part):
    root = ET.fromstring(z.read(part))
    objects = []
    for e in root.findall(".//p:spTree//*", NS):
        tag = e.tag.split("}")[-1]
        if tag not in {"sp", "pic", "cxnSp", "graphicFrame"}:
            continue
        label = e.find(".//p:cNvPr", NS)
        obj = {"name": label.get("name") if label is not None else "", "type": tag}
        geom = e.find(".//a:prstGeom", NS)
        if geom is not None:
            obj["geometry"] = geom.get("prst")
        xfrm = e.find("p:xfrm", NS) if tag == "graphicFrame" else e.find("p:spPr/a:xfrm", NS)
        if xfrm is not None:
            obj["bounds"] = {k: round(int(v) / EMU, 5) for n in xfrm for k, v in n.items()
                             if k in ("x", "y", "cx", "cy")}
        tbl = e.find(".//a:tbl", NS)
        if tbl is not None:
            obj["type"] = "table"
            obj["cells"] = [[text(cell) for cell in row.findall("a:tc", NS)]
                            for row in tbl.findall("a:tr", NS)]
        elif e.find(".//c:chart", NS) is not None:
            obj["type"] = "chart"
        elif tag == "sp":
            obj["text"] = text(e)
        obj["fonts"] = sorted({t.get("typeface") for key in ("a:latin", "a:ea")
                               for t in e.findall(".//" + key, NS) if t.get("typeface")})
        obj["fontSizes"] = sorted({int(t.get("sz")) / 100 for t in e.findall(".//a:rPr", NS)
                                   if t.get("sz")})
        obj["colors"] = sorted({t.get("val") for t in e.findall(".//a:srgbClr", NS) if t.get("val")})
        objects.append(obj)
    return objects


def inspect(path):
    with ZipFile(path) as z:
        corrupt = z.testzip()
        if corrupt:
            raise ValueError("Corrupt ZIP entry: " + corrupt)
        part = "ppt/presentation.xml"
        pres = ET.fromstring(z.read(part))
        size = pres.find("p:sldSz", NS)
        rels = relationships(z, part)
        slides, layers = [], {}
        for item in pres.findall("p:sldIdLst/p:sldId", NS):
            _, name = rels[item.get("{" + NS["r"] + "}id")]
            slide = {"part": name, "objects": read_objects(z, name)}
            for kind in ("slideLayout", "slideMaster"):
                name = next((v for k, v in relationships(z, name).values() if k == kind), None)
                if not name:
                    break
                slide[kind] = name
                if name not in layers:
                    layers[name] = read_objects(z, name)
            slides.append(slide)
        return {"sha256": digest(path),
                "slideSizeInches": {k: int(size.get(k)) / EMU for k in ("cx", "cy")},
                "slides": slides, "layers": layers}


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--out", type=Path)
    args = ap.parse_args()
    info = inspect(args.pptx)
    data = json.dumps(info, ensure_ascii=False, indent=2)
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        with args.out.open("x", encoding="utf-8") as f:
            f.write(data)
        print(info["slideSizeInches"])
        for i, slide in enumerate(info["slides"], 1):
            print(i, dict(collections.Counter(o["type"] for o in slide["objects"])))
    else:
        print(data)
