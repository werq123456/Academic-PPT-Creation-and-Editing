#!/usr/bin/env python3
"""Compare actual native-exported decks page by page at the same display geometry."""

import argparse
from hashlib import sha256
import json
from pathlib import Path

import fitz
from PIL import Image, ImageChops


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def same_size(a, b):
    return a.width == b.width and a.height == b.height


def differences(before, after, dpi):
    reviews = []
    with fitz.open(str(before)) as original, fitz.open(str(after)) as edited:
        if not original.is_pdf or not edited.is_pdf or original.page_count != edited.page_count:
            raise ValueError("Re-export both decks as PDF with the same page count before comparison")
        for i, (a, b) in enumerate(zip(original, edited), start=1):
            if not same_size(a.rect, b.rect):
                raise ValueError(f"Slide {i} has different PDF page sizes")
            p, q = [page.get_pixmap(dpi=dpi, alpha=False, colorspace=fitz.csRGB) for page in (a,b)]
            if not same_size(p, q):
                raise ValueError(f"Slide {i} has different raster sizes")
            size = (p.width, p.height)
            img1, img2 = (Image.frombytes("RGB", size, px.samples) for px in (p,q))
            delta = ImageChops.difference(img1, img2)
            bounds = delta.getbbox()
            reviews.append({"slide": i, "size_px": list(size), "changed": bool(bounds),
                            "changed_box_px": list(bounds) if bounds else None})
    return reviews


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before_pdf", type=Path)
    parser.add_argument("after_pdf", type=Path)
    parser.add_argument("--dpi", type=int, default=120)
    parser.add_argument("--allow-page", action="append", type=int, default=[])
    parser.add_argument("--require-page", action="append", type=int, default=[])
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    try:
        files = [path.resolve() for path in (args.before_pdf, args.after_pdf, args.report)]
        if len(set(files)) != 3 or any(a.exists() and b.exists() and a.samefile(b)
                                       for i, a in enumerate(files) for b in files[i+1:]):
            raise ValueError("Comparands and report must be separate files")
        if not 72 <= args.dpi <= 240:
            raise ValueError("Choose 72–240 DPI for visual comparison")
        pages = differences(args.before_pdf, args.after_pdf, args.dpi)
        actual = {p["slide"] for p in pages if p["changed"]}
        allowed, requested = set(args.allow_page), set(args.require_page)
        invalid = (allowed | requested)-{p["slide"] for p in pages}
        if invalid:
            raise ValueError(f"Invalid requested page numbers: {sorted(invalid)}")
        extra = actual-allowed if allowed else set()
        missing = requested-actual
        result = {"before": str(args.before_pdf), "before_sha256": digest(args.before_pdf),
                  "after": str(args.after_pdf), "after_sha256": digest(args.after_pdf), "dpi": args.dpi,
                  "pages": pages, "changed_pages": sorted(actual), "allowed_pages": sorted(allowed),
                  "required_but_unchanged": sorted(missing), "outside_requested_scope": sorted(extra)}
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
        if extra or missing:
            raise ValueError(f"Page difference violated requested scope (unexpected {sorted(extra)}, missing {sorted(missing)})")
    except (ValueError, OSError, RuntimeError) as error:
        parser.exit(1, f"visual-diff: {error}\n")


if __name__ == "__main__":
    main()
