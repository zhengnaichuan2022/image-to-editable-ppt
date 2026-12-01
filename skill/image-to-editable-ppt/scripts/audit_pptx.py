"""Check a native PPTX's XML, relationships, IDs, bounds and absence of pictures."""
from __future__ import annotations

import argparse
import json
import posixpath
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def audit(path):
    report = {"file": str(path), "passed": False, "media_files": [],
              "slides": [], "errors": [], "warnings": []}
    errors, warnings = report["errors"], report["warnings"]
    try:
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            damaged = z.testzip()
            if damaged:
                errors.append(f"Corrupt ZIP entry: {damaged}")
            report["media_files"] = sorted(n for n in names if n.startswith("ppt/media/"))
            if report["media_files"]:
                errors.append("Embedded media is present")
            if any(n.startswith("ppt/embeddings/") for n in names):
                errors.append("Embedded object or workbook is present")
            for required in ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml"):
                if required not in names:
                    errors.append(f"Missing part: {required}")
            roots = {}
            for n in sorted(names):
                if n.endswith((".xml", ".rels")):
                    try:
                        roots[n] = ET.fromstring(z.read(n))
                    except ET.ParseError as exc:
                        errors.append(f"Malformed XML: {n}: {exc}")
            for n, root in roots.items():
                if not n.endswith(".rels"):
                    continue
                base = "" if n == "_rels/.rels" else posixpath.dirname(posixpath.dirname(n))
                for rel in root.findall(f"{{{REL}}}Relationship"):
                    target = rel.get("Target", "")
                    if rel.get("TargetMode") == "External":
                        if rel.get("Type", "").endswith(("/image", "/oleObject")):
                            errors.append(f"External picture/object in {n}")
                        continue
                    resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(base, target))
                    if resolved not in names:
                        errors.append(f"Missing relationship target: {n} -> {resolved}")
            presentation = roots.get("ppt/presentation.xml")
            slide_names = []
            if presentation is not None:
                # Use presentation order rather than lexical slide-file order.
                rel_root = roots.get("ppt/_rels/presentation.xml.rels")
                rels = {} if rel_root is None else {
                    r.get("Id"): r.get("Target", "") for r in rel_root.findall(f"{{{REL}}}Relationship")}
                for sid in presentation.findall(f"{{{P}}}sldIdLst/{{{P}}}sldId"):
                    target = rels.get(sid.get(f"{{{R}}}id"))
                    if target is None:
                        errors.append("Slide ID has no relationship")
                    else:
                        slide_names.append(posixpath.normpath(posixpath.join("ppt", target)))
            if not slide_names:
                errors.append("No presentation slides found")
            for n in slide_names:
                root = roots.get(n)
                if root is None:
                    continue
                props = root.findall(f".//{{{P}}}cNvPr")
                ids = [p.get("id") for p in props]
                if len(ids) != len(set(ids)):
                    errors.append(f"Duplicate shape IDs: {n}")
                pictures = len(root.findall(f".//{{{P}}}pic"))
                blips = len(root.findall(f".//{{{A}}}blip"))
                ole = len(root.findall(f".//{{{P}}}oleObj"))
                frames = len(root.findall(f".//{{{P}}}graphicFrame"))
                if pictures or blips or ole:
                    errors.append(f"Picture/image reference/OLE in {n}")
                if frames:
                    warnings.append(f"{n}: {frames} graphic frames need editability review")
                for ext in root.findall(f".//{{{A}}}xfrm/{{{A}}}ext"):
                    if int(ext.get("cx", "0")) <= 0 or int(ext.get("cy", "0")) <= 0:
                        errors.append(f"Zero/negative object extent: {n}")
                        break
                report["slides"].append({"part": n,
                    "native_shapes": len(root.findall(f".//{{{P}}}sp")) + len(root.findall(f".//{{{P}}}cxnSp")),
                    "groups": len(root.findall(f".//{{{P}}}grpSp")),
                    "text_boxes": len(root.findall(f".//{{{P}}}txBody")),
                    "pictures": pictures, "image_references": blips, "ole_objects": ole})
    except (OSError, zipfile.BadZipFile) as exc:
        errors.append(str(exc))
    report["passed"] = not errors
    report["visual_validation"] = "Not performed by this structural audit"
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--json", dest="json_path", type=Path)
    args = parser.parse_args()
    report = audit(args.pptx)
    data = json.dumps(report, ensure_ascii=False, indent=2)
    if args.json_path:
        args.json_path.parent.mkdir(parents=True, exist_ok=True)
        args.json_path.write_text(data + "\n", encoding="utf-8")
    # ASCII escaping keeps CLI output portable on older Windows consoles.
    print(json.dumps(report, ensure_ascii=True, indent=2))
    raise SystemExit(0 if report["passed"] else 1)


if __name__ == "__main__":
    main()
