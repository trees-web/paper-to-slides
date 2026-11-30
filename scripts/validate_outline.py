#!/usr/bin/env python3
"""Validate a page outline against the actually extracted paper and export evidence.

Checks page ranges, source labels, verbatim quote locality, numeric preservation,
slide density and non-repetitive speaker notes. Writes evidence_map.json, notes.md,
outline.json and quality_report.json into the output directory.

Usage:
  python validate_outline.py --outline work/outline.json --extract work/extract --out output [--strict]
"""
import argparse
import json
import os
import re
import shutil
import sys
import unicodedata

TYPES = {"title", "section", "content", "two_content", "image", "thanks", "outline"}
SOURCE_TYPES = {"figure", "table", "equation", "section", "paragraph", "data", "supplement"}


def norm(text):
    text = unicodedata.normalize("NFKC", str(text or "")).lower()
    return re.sub(r"[^\w%.\-]+", "", text, flags=re.UNICODE)


def numbers(text):
    return re.findall(r"(?<![\w.])[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?%?", str(text or ""))


def load_pages(extract):
    manifest_path = os.path.join(extract, "manifest.json")
    manifest = {}
    if os.path.exists(manifest_path):
        manifest = json.load(open(manifest_path, encoding="utf-8"))
    pages = {}
    for i, rel in enumerate(manifest.get("pages") or [], 1):
        path = os.path.join(extract, rel)
        if os.path.exists(path):
            pages[i] = open(path, encoding="utf-8", errors="replace").read()
    if not pages:
        pdir = os.path.join(extract, "pages")
        if os.path.isdir(pdir):
            for name in os.listdir(pdir):
                m = re.match(r"page-(\d+)\.txt$", name)
                if m:
                    pages[int(m.group(1))] = open(os.path.join(pdir, name), encoding="utf-8", errors="replace").read()
    return manifest, pages


def source_exists(ev, manifest):
    kind = ev.get("source_type")
    sid = str(ev.get("source_id") or "")
    if kind not in ("figure", "table", "equation"):
        return None
    key = {"figure": "figures", "table": "tables", "equation": "equations"}[kind]
    ids = {norm(x.get("id")) for x in manifest.get(key) or []}
    # Fig.3 / Figure 3 / Fig 3a variants compare after normalization.
    if norm(sid) in ids:
        return True
    m = re.search(r"(\d+[a-z]?)", sid, re.I)
    return any(m and norm(m.group(1)) in x for x in ids) if m else False


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--outline", required=True)
    ap.add_argument("--extract", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--strict", action="store_true", help="return exit code 2 when errors are present")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)
    outline = json.load(open(args.outline, encoding="utf-8"))
    manifest, pages = load_pages(args.extract)
    page_count = manifest.get("page_count") or (max(pages) if pages else None)
    errors, warnings = [], []
    evidence_rows, notes_parts = [], []
    ids = set()

    slides = outline.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append({"slide": None, "code": "no_slides", "message": "outline.slides must be a non-empty list"})
        slides = []
    limit = outline.get("slide_count_limit")
    if limit and len(slides) > limit:
        errors.append({"slide": None, "code": "page_limit", "message": "%d slides exceed limit %s" % (len(slides), limit)})

    for idx, slide in enumerate(slides, 1):
        sid = str(slide.get("id") or "s%02d" % idx)
        title = str(slide.get("title") or "").strip()
        stype = slide.get("type") or "content"
        if sid in ids:
            errors.append({"slide": sid, "code": "duplicate_id", "message": "duplicate slide id"})
        ids.add(sid)
        if not title:
            errors.append({"slide": sid, "code": "missing_title", "message": "empty title"})
        if stype not in TYPES:
            warnings.append({"slide": sid, "code": "unknown_type", "message": "unknown type %r; content layout used" % stype})
        bullets = slide.get("bullets") or []
        if len(bullets) > 7:
            errors.append({"slide": sid, "code": "too_dense", "message": "%d bullets; split the claim or move detail to notes" % len(bullets)})
        elif len(bullets) > 5:
            warnings.append({"slide": sid, "code": "dense", "message": "%d bullets; 3–5 recommended" % len(bullets)})
        for b in bullets:
            if len(str(b)) > 140:
                warnings.append({"slide": sid, "code": "long_bullet", "message": "bullet exceeds 140 characters"})

        ev = slide.get("evidence")
        needs_evidence = stype not in ("title", "section", "thanks")
        if not isinstance(ev, dict):
            if needs_evidence:
                errors.append({"slide": sid, "code": "missing_evidence", "message": "content page has no evidence object"})
            ev = {}
        else:
            if ev.get("source_type") not in SOURCE_TYPES:
                errors.append({"slide": sid, "code": "bad_source_type", "message": "invalid source_type"})
            if not ev.get("source_id"):
                errors.append({"slide": sid, "code": "missing_source_id", "message": "missing source_id"})
            page = ev.get("page")
            if not isinstance(page, int):
                if needs_evidence:
                    errors.append({"slide": sid, "code": "missing_page", "message": "evidence.page must be an integer"})
            elif page_count and not (1 <= page <= page_count):
                errors.append({"slide": sid, "code": "page_range", "message": "page %s outside 1..%s" % (page, page_count)})
            else:
                quote = str(ev.get("quote") or "").strip()
                if not quote and ev.get("source_type") in ("figure", "table", "equation", "data"):
                    warnings.append({"slide": sid, "code": "missing_quote", "message": "add a verbatim caption/value for auditability"})
                if quote and page in pages:
                    nq, np = norm(quote), norm(pages[page])
                    if nq not in np:
                        nums = numbers(quote)
                        missing_nums = [n for n in nums if norm(n) not in np]
                        errors.append({"slide": sid, "code": "quote_not_local", "message": "quote is not verbatim on cited page %s" % page})
                        if missing_nums:
                            errors.append({"slide": sid, "code": "numbers_not_local", "message": "numbers absent on cited page: %s" % ", ".join(missing_nums)})
                elif quote and not pages:
                    warnings.append({"slide": sid, "code": "quote_unchecked", "message": "no extracted page text available for quote check"})
            exists = source_exists(ev, manifest)
            if exists is False:
                warnings.append({"slide": sid, "code": "source_not_detected", "message": "%s not found in extraction manifest; verify the label visually" % ev.get("source_id")})

        image = slide.get("image")
        if image and not os.path.exists(image):
            errors.append({"slide": sid, "code": "missing_image", "message": "image path does not exist: %s" % image})
        notes = str(slide.get("notes") or "").strip()
        if not notes:
            warnings.append({"slide": sid, "code": "missing_notes", "message": "empty speaker notes"})
        elif norm(notes) in {norm(title), norm("\n".join(bullets))}:
            warnings.append({"slide": sid, "code": "repetitive_notes", "message": "notes repeat page text instead of adding transitions/evidence"})

        row = {"slide": sid, "page_type": stype, "title": title}
        row.update({k: ev.get(k) for k in ("source_type", "source_id", "section", "page", "quote", "confidence")})
        evidence_rows.append(row)
        evidence_note = "证据锚点：%s · p.%s · §%s" % (ev.get("source_id") or "—", ev.get("page") or "—", ev.get("section") or "—")
        quote = ev.get("quote")
        notes_parts.append("## %s %s\n\n%s\n\n%s%s\n" % (sid, title, notes or "（未提供备注）", evidence_note,
                                                          "\n逐字引文：" + str(quote) if quote else ""))

    status = "fail" if errors else "warn" if warnings else "pass"
    report = {"status": status, "ready": not errors, "slide_count": len(slides), "paper_pages": page_count,
              "errors": errors, "warnings": warnings,
              "metrics": {"slides_with_evidence": sum(1 for r in evidence_rows if r.get("source_id")),
                          "slides_with_page": sum(1 for r in evidence_rows if isinstance(r.get("page"), int)),
                          "slides_with_quote": sum(1 for r in evidence_rows if r.get("quote"))}}
    json.dump(evidence_rows, open(os.path.join(args.out, "evidence_map.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    json.dump(report, open(os.path.join(args.out, "quality_report.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    open(os.path.join(args.out, "notes.md"), "w", encoding="utf-8").write("# Speaker notes\n\n" + "\n".join(notes_parts))
    shutil.copyfile(args.outline, os.path.join(args.out, "outline.json"))
    print(json.dumps({"status": status, "ready": not errors, "slides": len(slides),
                      "errors": len(errors), "warnings": len(warnings),
                      "report": os.path.join(args.out, "quality_report.json")}, ensure_ascii=False))
    if args.strict and errors:
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
