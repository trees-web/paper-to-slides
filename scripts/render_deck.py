#!/usr/bin/env python3
"""Render a PPTX/PPT to PDF and per-page PNG previews for inspection.

Uses LibreOffice (soffice) for the PDF and poppler pdftoppm for PNG previews.
Records what succeeded and what did not in render_manifest.json.

Usage:
  python render_deck.py --deck deck.pptx --out workdir [--dpi 120] [--no-png]
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

SOFFICE_CANDIDATES = ["soffice", "libreoffice",
                      r"C:\Program Files\LibreOffice\program\soffice.exe",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                      "/usr/bin/soffice", "/usr/bin/libreoffice"]


def which_soffice():
    p = shutil.which("soffice") or shutil.which("libreoffice")
    if p:
        return p
    for c in SOFFICE_CANDIDATES:
        if os.path.exists(c):
            return c
    return None


def inspect_pptx(deck):
    """Structural checks independent of whether LibreOffice rendering succeeds."""
    report = {"pptx_slides": 0, "out_of_bounds": [], "notes_slides": 0, "parse_warning": None}
    try:
        with zipfile.ZipFile(deck) as z:
            pres = ET.fromstring(z.read("ppt/presentation.xml"))
            ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
            size = pres.find("p:sldSz", ns)
            if size is None:
                return report
            width, height = int(size.attrib["cx"]), int(size.attrib["cy"])
            ids = pres.findall(".//p:sldId", ns)
            report["pptx_slides"] = len(ids)
            report["notes_slides"] = len([n for n in z.namelist() if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)])
            for name in z.namelist():
                if not re.match(r"ppt/slides/slide\d+\.xml$", name):
                    continue
                root = ET.fromstring(z.read(name))
                for elem in root.iter():
                    if not elem.tag.endswith("}xfrm"):
                        continue
                    off = next((c for c in elem if c.tag.endswith("}off")), None)
                    ext = next((c for c in elem if c.tag.endswith("}ext")), None)
                    if off is None or ext is None:
                        continue
                    try:
                        x, y = int(off.attrib["x"]), int(off.attrib["y"])
                        cx, cy = int(ext.attrib["cx"]), int(ext.attrib["cy"])
                    except (KeyError, ValueError):
                        continue
                    # Ignore the empty group transform; flag real visible overflow only.
                    if cx == 0 and cy == 0:
                        continue
                    if x < -1000 or y < -1000 or x + cx > width + 1000 or y + cy > height + 1000:
                        report["out_of_bounds"].append({"part": name, "box": [x, y, cx, cy]})
    except Exception as e:
        report["parse_warning"] = str(e)
    return report


def pdf_pages(path):
    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo and os.path.exists(path):
        r = subprocess.run([pdfinfo, path], capture_output=True, text=True, errors="replace", timeout=60)
        m = re.search(r"^Pages:\s+(\d+)", r.stdout, re.M)
        if m:
            return int(m.group(1))
    return None


def blank_png_pages(out, pngs):
    """Conservative blank-page detector; skipped when Pillow is unavailable."""
    try:
        from PIL import Image, ImageStat
    except Exception:
        return []
    blank = []
    for rel in pngs:
        try:
            im = Image.open(os.path.join(out, rel)).convert("L")
            if ImageStat.Stat(im).stddev[0] < 1.0:
                blank.append(rel)
        except Exception:
            continue
    return blank


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=120)
    ap.add_argument("--no-png", action="store_true")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)

    manifest = {"deck": os.path.abspath(args.deck), "pdf": None, "pngs": [],
                "soffice": None, "status": "ok", "warnings": []}

    soffice = which_soffice()
    if not soffice:
        manifest["status"] = "failed"
        manifest["warnings"].append("LibreOffice (soffice) not found; cannot render PPTX")
        json.dump(manifest, open(os.path.join(args.out, "render_manifest.json"), "w", encoding="utf-8"),
                  ensure_ascii=False, indent=2)
        print(json.dumps(manifest, ensure_ascii=False))
        return 1

    manifest["soffice"] = soffice
    if os.name == "nt":
        # mkdtemp uses mode 0o700, which replaces inherited Windows ACLs.
        # Keep the workspace ACL so the sandboxed LibreOffice child can write.
        profile = str(Path(args.out).resolve() / ("lo-profile-" + uuid.uuid4().hex))
        os.mkdir(profile, mode=0o777)
    else:
        profile = tempfile.mkdtemp(prefix="lo-profile-")
    try:
        r = subprocess.run([soffice, "-env:UserInstallation=" + Path(profile).resolve().as_uri(),
                            "--headless", "--norestore", "--nofirststartwizard", "--convert-to", "pdf",
                            "--outdir", args.out, args.deck],
                           capture_output=True, text=True, errors="replace", timeout=600)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    pdf_path = os.path.join(args.out, os.path.splitext(os.path.basename(args.deck))[0] + ".pdf")
    if r.returncode == 0 and os.path.exists(pdf_path):
        manifest["pdf"] = os.path.basename(pdf_path)
    else:
        manifest["status"] = "partial"
        manifest["warnings"].append("soffice PDF export failed: %s" % (r.stderr or r.stdout).strip()[:400])

    if manifest["pdf"] and not args.no_png:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            png_dir = os.path.join(args.out, "previews")
            os.makedirs(png_dir, exist_ok=True)
            rr = subprocess.run([pdftoppm, "-png", "-r", str(args.dpi), pdf_path,
                                 os.path.join(png_dir, "preview")],
                                capture_output=True, text=True, errors="replace", timeout=600)
            if rr.returncode == 0:
                pngs = sorted(f for f in os.listdir(png_dir) if f.endswith(".png"))
                manifest["pngs"] = ["previews/" + f for f in pngs]
            else:
                manifest["warnings"].append("pdftoppm failed: %s" % rr.stderr.strip()[:200])
        else:
            manifest["warnings"].append("pdftoppm not found; no PNG previews")

    checks = inspect_pptx(args.deck)
    checks["pdf_pages"] = pdf_pages(pdf_path) if manifest["pdf"] else None
    checks["png_pages"] = len(manifest["pngs"])
    checks["blank_pages"] = blank_png_pages(args.out, manifest["pngs"])
    if checks["pptx_slides"] and checks["pdf_pages"] and checks["pptx_slides"] != checks["pdf_pages"]:
        manifest["status"] = "partial"
        manifest["warnings"].append("slide/PDF page mismatch: %d vs %d" % (checks["pptx_slides"], checks["pdf_pages"]))
    if checks["pptx_slides"] and manifest["pngs"] and checks["pptx_slides"] != checks["png_pages"]:
        manifest["status"] = "partial"
        manifest["warnings"].append("slide/PNG page mismatch: %d vs %d" % (checks["pptx_slides"], checks["png_pages"]))
    if checks["out_of_bounds"]:
        manifest["warnings"].append("%d shapes extend beyond the slide canvas" % len(checks["out_of_bounds"]))
    if checks["blank_pages"]:
        manifest["warnings"].append("blank rendered pages: %s" % ", ".join(checks["blank_pages"]))
    if checks["parse_warning"]:
        manifest["warnings"].append("PPTX structural check failed: %s" % checks["parse_warning"])
    manifest["checks"] = checks

    json.dump(manifest, open(os.path.join(args.out, "render_manifest.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    print(json.dumps(manifest, ensure_ascii=False))


if __name__ == "__main__":
    main()
