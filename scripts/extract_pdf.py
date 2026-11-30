#!/usr/bin/env python3
"""Extract text, per-page text, and figure/table/equation references from a PDF.

Pure standard library. Uses poppler's pdftotext / pdftoppm when available and falls
back to PyMuPDF / pypdf for text. Outputs a manifest.json describing what was found.

Usage:
  python extract_pdf.py --pdf paper.pdf --out workdir [--dpi 120] [--no-render]
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET


def run(cmd, **kw):
    kw.setdefault("capture_output", True)
    kw.setdefault("text", True)
    kw.setdefault("errors", "replace")
    return subprocess.run(cmd, **kw)


def page_texts(fulltext):
    """Split pdftotext output into per-page strings (form-feed separated)."""
    pages = fulltext.split("\f")
    if len(pages) > 1 and pages[-1].strip() == "":
        pages = pages[:-1]
    return pages


def detect_refs(pages):
    fig = re.compile(r'(?i)\b(fig(?:ure)?)\s*\.?\s*(\d+[a-z]?)')
    tab = re.compile(r'(?i)\b(table)\s*\.?\s*(\d+[a-z]?)')
    eqn = re.compile(r'(?i)\b(eq(?:uation)?)\s*\.?\s*\(?(\d+[a-z]?)\)?')
    figures, tables, equations = [], [], []
    for i, txt in enumerate(pages, 1):
        for m in fig.finditer(txt):
            figures.append({"id": "Fig. %s" % m.group(2), "kind": "figure",
                            "page": i, "caption_snippet": snippet(txt, m.start())})
        for m in tab.finditer(txt):
            tables.append({"id": "Table %s" % m.group(2), "kind": "table",
                           "page": i, "caption_snippet": snippet(txt, m.start())})
        for m in eqn.finditer(txt):
            equations.append({"id": "Eq. %s" % m.group(2), "kind": "equation",
                              "page": i, "caption_snippet": snippet(txt, m.start())})
    # de-duplicate by id, keep first occurrence
    def dedup(items):
        seen, out = set(), []
        for it in items:
            if it["id"] not in seen:
                seen.add(it["id"]); out.append(it)
        return out
    return dedup(figures), dedup(tables), dedup(equations)


def snippet(txt, pos):
    s = txt[max(0, pos - 60):pos + 160].replace("\n", " ").strip()
    return re.sub(r"\s+", " ", s)


def extract_embedded_images(pdf_path, out):
    """Best-effort extraction of embedded raster images per page via PyMuPDF.

    Returns (items, error). Each item records the saved PNG, its page and its
    bounding box so the caller can pair an image with a figure/table caption by
    page proximity. Vector figures (no embedded raster) fall back to the rendered
    page image.
    """
    try:
        import fitz
    except Exception:
        return [], "PyMuPDF unavailable"
    os.makedirs(os.path.join(out, "figures"), exist_ok=True)
    items = []
    try:
        doc = fitz.open(pdf_path)
        for pno in range(len(doc)):
            page = doc[pno]
            for info in page.get_image_info(xrefs=True):
                xref = info.get("xref")
                bbox = info.get("bbox")
                if not xref or not bbox:
                    continue
                try:
                    pix = fitz.Pixmap(doc, xref)
                    if pix.n - pix.alpha >= 4:
                        pix = fitz.Pixmap(fitz.csRGB, pix)
                    name = "figures/page%03d_xref%d.png" % (pno + 1, xref)
                    pix.save(os.path.join(out, name))
                    items.append({"image": name, "page": pno + 1,
                                  "bbox": [round(float(v), 1) for v in bbox],
                                  "xref": xref, "width": pix.width, "height": pix.height})
                except Exception:
                    continue
        doc.close()
    except Exception as e:
        return items, "PyMuPDF image extraction failed: %s" % e
    return items, None


def _xml_local(tag):
    return tag.rsplit("}", 1)[-1]


def _bbox_page_lines(html_path):
    """Read pdftotext -bbox-layout output into page/line text coordinates (PDF points)."""
    root = ET.parse(html_path).getroot()
    pages = []
    for page in root.iter():
        if _xml_local(page.tag) != "page":
            continue
        try:
            width, height = float(page.attrib["width"]), float(page.attrib["height"])
        except (KeyError, ValueError):
            continue
        lines = []
        for line in page.iter():
            if _xml_local(line.tag) != "line":
                continue
            words = [w for w in line.iter() if _xml_local(w.tag) == "word" and (w.text or "").strip()]
            if not words:
                continue
            try:
                box = (min(float(w.attrib["xMin"]) for w in words),
                       min(float(w.attrib["yMin"]) for w in words),
                       max(float(w.attrib["xMax"]) for w in words),
                       max(float(w.attrib["yMax"]) for w in words))
            except (KeyError, ValueError):
                continue
            lines.append({"text": " ".join((w.text or "") for w in words), "box": box})
        pages.append({"width": width, "height": height, "lines": lines})
    return pages


def _caption_matcher(ref):
    m = re.search(r"(\d+[a-z]?)", str(ref.get("id") or ""), re.I)
    if not m:
        return None
    prefix = "fig(?:ure)?" if ref.get("kind") == "figure" else "table"
    return re.compile(r"\b" + prefix + r"\s*\.?\s*" + re.escape(m.group(1)) + r"(?!\d)", re.I)


def _find_caption(page, ref):
    matcher = _caption_matcher(ref)
    if not matcher:
        return None
    best, best_score = None, -1
    for line in page["lines"]:
        if not matcher.search(line["text"]):
            continue
        text = line["text"].strip()
        score = (2 if matcher.match(text) else 0) + (1 if ":" in text else 0)
        if score > best_score:
            best, best_score = line, score
    return best


def _table_bottom(page, caption, default):
    """Stop at the first pronounced vertical gap after several table rows."""
    lines = sorted((x for x in page["lines"] if x["box"][1] >= caption["box"][1] - 2),
                   key=lambda x: x["box"][1])
    gaps = [max(0.0, lines[i]["box"][1] - lines[i - 1]["box"][3]) for i in range(1, len(lines))]
    positive = sorted(g for g in gaps if g > 0)
    median = positive[len(positive) // 2] if positive else 8.0
    threshold = max(18.0, 2.4 * median)
    for i in range(4, len(lines)):
        gap = lines[i]["box"][1] - lines[i - 1]["box"][3]
        if gap >= threshold:
            return min(default, lines[i - 1]["box"][3] + 0.015 * page["height"])
    return default


def _trim_white_border(path):
    """Trim near-white margins from a crop when Pillow is available."""
    try:
        from PIL import Image, ImageChops
        im = Image.open(path).convert("RGB")
        diff = ImageChops.difference(im, Image.new("RGB", im.size, "white")).convert("L")
        mask = diff.point(lambda p: 255 if p > 12 else 0)
        bbox = mask.getbbox()
        if not bbox:
            return False
        pad = 8
        box = (max(0, bbox[0] - pad), max(0, bbox[1] - pad),
               min(im.width, bbox[2] + pad), min(im.height, bbox[3] + pad))
        if (box[2] - box[0]) < im.width - 4 or (box[3] - box[1]) < im.height - 4:
            im.crop(box).save(path)
            return True
    except Exception:
        pass
    return False


def extract_caption_crops(pdf_path, out, figures, tables, dpi, pdftotext, pdftoppm):
    """Crop figure/table candidates using caption coordinates, including vector graphics.

    Figure captions are normally below the graphic and table captions above it. The
    crops are explicitly marked as candidates for visual inspection, never as verified
    figure identities. This path needs only poppler (no PyMuPDF/Pillow).
    """
    if not pdftotext or not pdftoppm or not (figures or tables):
        return [], None
    bbox_path = os.path.join(out, "bbox-layout.html")
    r = run([pdftotext, "-bbox-layout", pdf_path, bbox_path])
    if r.returncode != 0 or not os.path.exists(bbox_path):
        return [], "pdftotext -bbox-layout failed: %s" % r.stderr.strip()[:200]
    try:
        pages = _bbox_page_lines(bbox_path)
    except Exception as e:
        return [], "bbox parsing failed: %s" % e
    os.makedirs(os.path.join(out, "crops"), exist_ok=True)
    results = []
    for ref in list(figures) + list(tables):
        pno = ref.get("page")
        if not isinstance(pno, int) or not (1 <= pno <= len(pages)):
            continue
        page = pages[pno - 1]
        caption = _find_caption(page, ref)
        if not caption:
            continue
        W, H = page["width"], page["height"]
        x0, y0, x1, y1 = caption["box"]
        left, right = 0.035 * W, 0.965 * W
        # Respect an obvious single-column caption in a two-column paper.
        if x0 > 0.48 * W:
            left = 0.50 * W
        elif x1 < 0.52 * W:
            right = 0.50 * W
        if ref.get("kind") == "table":
            top = max(0.0, y0 - 0.025 * H)
            bottom = _table_bottom(page, caption, min(H, y1 + 0.56 * H))
        else:
            top, bottom = max(0.0, y0 - 0.60 * H), min(H, y1 + 0.015 * H)
        if bottom - top < 0.08 * H or right - left < 0.15 * W:
            continue
        safe_id = re.sub(r"[^A-Za-z0-9]+", "_", str(ref.get("id"))).strip("_")
        prefix = os.path.join(out, "crops", "%s_p%03d" % (safe_id, pno))
        scale = dpi / 72.0
        cmd = [pdftoppm, "-f", str(pno), "-l", str(pno), "-singlefile", "-png", "-r", str(dpi),
               "-x", str(int(left * scale)), "-y", str(int(top * scale)),
               "-W", str(int((right - left) * scale)), "-H", str(int((bottom - top) * scale)),
               pdf_path, prefix]
        rr = run(cmd)
        image = prefix + ".png"
        if rr.returncode == 0 and os.path.exists(image) and os.path.getsize(image) > 0:
            trimmed = _trim_white_border(image)
            results.append({"source_id": ref.get("id"), "kind": ref.get("kind"), "page": pno,
                            "image": "crops/" + os.path.basename(image),
                            "bbox_points": [round(left, 1), round(top, 1), round(right, 1), round(bottom, 1)],
                            "caption": caption["text"], "confidence": "candidate", "trimmed": trimmed})
    return results, None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=120)
    ap.add_argument("--no-render", action="store_true")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)
    pages_dir = os.path.join(args.out, "pages")
    images_dir = os.path.join(args.out, "page_images")
    os.makedirs(pages_dir, exist_ok=True)

    manifest = {"pdf": os.path.abspath(args.pdf), "page_count": None,
                "fulltext": None, "pages": [], "figures": [], "tables": [],
                "equations": [], "rendered_pages": [], "tool": None,
                "status": "ok", "warnings": []}

    pdftotext = shutil.which("pdftotext")
    pdftoppm = shutil.which("pdftoppm")
    fulltext = None

    if pdftotext:
        fulltext_path = os.path.join(args.out, "fulltext.txt")
        r = run([pdftotext, "-layout", args.pdf, fulltext_path])
        if r.returncode == 0:
            fulltext = open(fulltext_path, encoding="utf-8", errors="replace").read()
            manifest["fulltext"] = "fulltext.txt"
            manifest["tool"] = "pdftotext"
        else:
            manifest["warnings"].append("pdftotext failed: %s" % r.stderr.strip()[:300])

    if fulltext is None:
        # fallback: PyMuPDF / pypdf
        try:
            import fitz  # PyMuPDF
            doc = fitz.open(args.pdf)
            fulltext = "\f".join(page.get_text() for page in doc)
            manifest["tool"] = "pymupdf"
            manifest["warnings"].append("pdftotext unavailable; used PyMuPDF")
        except Exception:
            try:
                from pypdf import PdfReader
                fulltext = "\f".join((p.extract_text() or "") for p in PdfReader(args.pdf).pages)
                manifest["tool"] = "pypdf"
                manifest["warnings"].append("pdftotext unavailable; used pypdf")
            except Exception as e:
                fulltext = None
                manifest["status"] = "partial"
                manifest["warnings"].append("text extraction unavailable: %s" % e)

    if fulltext is not None:
        pages = page_texts(fulltext)
        manifest["page_count"] = len(pages)
        for i, txt in enumerate(pages, 1):
            pname = "page-%03d.txt" % i
            open(os.path.join(pages_dir, pname), "w", encoding="utf-8").write(txt)
            manifest["pages"].append("pages/" + pname)
        manifest["figures"], manifest["tables"], manifest["equations"] = detect_refs(pages)

    # render pages
    if pdftoppm and not args.no_render:
        os.makedirs(images_dir, exist_ok=True)
        prefix = os.path.join(images_dir, "page")
        r = run([pdftoppm, "-png", "-r", str(args.dpi), args.pdf, prefix])
        if r.returncode == 0:
            imgs = sorted(f for f in os.listdir(images_dir) if f.endswith(".png"))
            manifest["rendered_pages"] = ["page_images/" + f for f in imgs]
        else:
            manifest["warnings"].append("pdftoppm failed: %s" % r.stderr.strip()[:200])

    # embedded raster figures/tables (for page-level figure placement)
    fig_imgs, fig_err = extract_embedded_images(args.pdf, args.out)
    if fig_imgs:
        manifest["figure_images"] = fig_imgs
    if fig_err:
        manifest["warnings"].append(fig_err)

    crops, crop_err = extract_caption_crops(args.pdf, args.out, manifest["figures"], manifest["tables"],
                                            args.dpi, pdftotext, pdftoppm)
    if crops:
        manifest["figure_crops"] = crops
    if crop_err:
        manifest["warnings"].append(crop_err)

    json.dump(manifest, open(os.path.join(args.out, "manifest.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    print(json.dumps({"status": manifest["status"], "page_count": manifest["page_count"],
                      "figures": len(manifest["figures"]), "tables": len(manifest["tables"]),
                      "equations": len(manifest["equations"]), "rendered": len(manifest["rendered_pages"]),
                      "figure_images": len(manifest.get("figure_images", [])),
                      "figure_crops": len(manifest.get("figure_crops", [])),
                      "tool": manifest["tool"], "manifest": os.path.join(args.out, "manifest.json")},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
