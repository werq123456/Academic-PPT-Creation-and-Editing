#!/usr/bin/env python3
"""Pixel-Level Page Diff & Visual Verification Tool for Before/After Deck PDFs.

Compares two native-exported PDFs page by page (or via an explicit --page-map when
slides were inserted/reordered), computes exact pixel deltas and bounding boxes,
enforces optional --allow-page / --require-page scope gates, and optionally writes
side-by-side Before | After | Highlighted-Diff PNG panels for visual inspection.
"""

from __future__ import annotations

import argparse
from hashlib import sha256
import json
from pathlib import Path
import sys

import fitz
from PIL import Image, ImageChops, ImageDraw


def digest(path: Path) -> str:
    return sha256(path.read_bytes()).hexdigest()


def same_size(a, b) -> bool:
    return abs(a.width - b.width) <= 1.5 and abs(a.height - b.height) <= 1.5


def parse_page_map(raw: str | None, n_before: int, n_after: int) -> list[tuple[int, int]]:
    if not raw:
        if n_before != n_after:
            raise ValueError(
                f"PDF page counts differ ({n_before} vs {n_after}); pass --page-map b1:a1,b2:a2 to compare aligned slides"
            )
        return [(i, i) for i in range(1, n_before + 1)]
    pairs: list[tuple[int, int]] = []
    for token in raw.split(","):
        token = token.strip()
        if not token:
            continue
        if ":" not in token:
            raise ValueError(f"Invalid --page-map pair {token!r}; expected BEFORE:AFTER")
        b_str, a_str = token.split(":", 1)
        b_idx, a_idx = int(b_str), int(a_str)
        if not (1 <= b_idx <= n_before and 1 <= a_idx <= n_after):
            raise ValueError(f"Page map pair {b_idx}:{a_idx} out of bounds ({n_before}, {n_after})")
        pairs.append((b_idx, a_idx))
    if not pairs:
        raise ValueError("--page-map produced no valid page pairs")
    return pairs


def save_diff_panel(img1: Image.Image, img2: Image.Image, delta: Image.Image,
                    bounds: tuple[int, int, int, int], before_idx: int, after_idx: int,
                    out_path: Path) -> None:
    """Save a crisp 3-panel visual diff: Before | After (red bbox) | Amplified Diff."""
    w, h = img1.size
    # Highlight changed region on a copy of 'After'
    after_marked = img2.copy()
    draw_a = ImageDraw.Draw(after_marked)
    pad = 4
    box = (max(0, bounds[0] - pad), max(0, bounds[1] - pad),
           min(w - 1, bounds[2] + pad), min(h - 1, bounds[3] + pad))
    draw_a.rectangle(box, outline=(220, 38, 38), width=4)

    # Create high-visibility red diff overlay on lightened grayscale base
    gray = img2.convert("L").convert("RGB")
    diff_vis = Image.blend(gray, Image.new("RGB", (w, h), (255, 255, 255)), 0.55)
    # Color any changed pixel bright crimson
    delta_l = delta.convert("L")
    mask = delta_l.point(lambda v: 255 if v > 4 else 0)
    crimson = Image.new("RGB", (w, h), (220, 38, 38))
    diff_vis.paste(crimson, (0, 0), mask)
    draw_d = ImageDraw.Draw(diff_vis)
    draw_d.rectangle(box, outline=(185, 28, 28), width=3)

    # Downscale each panel to reasonable width (~640 px) for legible side-by-side PNG
    target_w = min(640, w)
    target_h = int(round(h * (target_w / w)))
    panels = [
        (f"Before (Slide {before_idx})", img1.resize((target_w, target_h), Image.Resampling.LANCZOS)),
        (f"After (Slide {after_idx}) - Changed Box", after_marked.resize((target_w, target_h), Image.Resampling.LANCZOS)),
        ("Pixel Delta Overlay (Red = Changed)", diff_vis.resize((target_w, target_h), Image.Resampling.LANCZOS)),
    ]
    margin = 16
    header = 30
    canvas = Image.new("RGB", (target_w * 3 + margin * 4, target_h + header + margin * 2), (241, 245, 249))
    draw = ImageDraw.Draw(canvas)
    for idx, (label, panel) in enumerate(panels):
        x = margin + idx * (target_w + margin)
        draw.text((x, margin // 2), label, fill=(15, 23, 42))
        canvas.paste(panel, (x, header + margin // 2))
        draw.rectangle([x - 1, header + margin // 2 - 1, x + target_w, header + margin // 2 + target_h],
                       outline=(148, 163, 184), width=1)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(out_path))


def compare_pdfs(before: Path, after: Path, dpi: int, page_map_raw: str | None,
                 diff_dir: Path | None) -> list[dict]:
    reviews = []
    with fitz.open(str(before)) as orig, fitz.open(str(after)) as edited:
        if not orig.is_pdf or not edited.is_pdf:
            raise ValueError("Both inputs must be valid native-exported PDF files")
        pairs = parse_page_map(page_map_raw, orig.page_count, edited.page_count)
        for b_idx, a_idx in pairs:
            pa, pb = orig[b_idx - 1], edited[a_idx - 1]
            if not same_size(pa.rect, pb.rect):
                raise ValueError(
                    f"Slide pair {b_idx}->{a_idx} has different PDF page sizes "
                    f"({pa.rect.width:.1f}x{pa.rect.height:.1f} vs {pb.rect.width:.1f}x{pb.rect.height:.1f})"
                )
            px1 = pa.get_pixmap(dpi=dpi, alpha=False, colorspace=fitz.csRGB)
            px2 = pb.get_pixmap(dpi=dpi, alpha=False, colorspace=fitz.csRGB)
            if px1.width != px2.width or px1.height != px2.height:
                raise ValueError(f"Slide pair {b_idx}->{a_idx} has different raster sizes")
            size = (px1.width, px1.height)
            img1 = Image.frombytes("RGB", size, px1.samples)
            img2 = Image.frombytes("RGB", size, px2.samples)
            delta = ImageChops.difference(img1, img2)
            bounds = delta.getbbox()
            changed_pixels = 0
            changed_pct = 0.0
            diff_png = None
            if bounds:
                gray_d = delta.convert("L")
                hist = gray_d.histogram()
                changed_pixels = sum(hist[1:])
                changed_pct = round(100.0 * changed_pixels / max(1, size[0] * size[1]), 4)
                if diff_dir is not None:
                    diff_path = diff_dir / f"diff-slide-{a_idx:02d}.png"
                    save_diff_panel(img1, img2, delta, bounds, b_idx, a_idx, diff_path)
                    diff_png = str(diff_path)
            reviews.append({
                "slide": a_idx,
                "before_slide": b_idx,
                "after_slide": a_idx,
                "size_px": list(size),
                "changed": bool(bounds),
                "changed_pixels": changed_pixels,
                "changed_pct": changed_pct,
                "changed_box_px": list(bounds) if bounds else None,
                "diff_png": diff_png,
            })
    return reviews


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before_pdf", type=Path)
    parser.add_argument("after_pdf", type=Path)
    parser.add_argument("--dpi", type=int, default=120)
    parser.add_argument("--page-map", default=None, help="Optional comma-separated BEFORE:AFTER pairs, e.g. 1:1,2:3")
    parser.add_argument("--allow-page", action="append", type=int, default=[],
                        help="1-based after-slide number permitted to have pixel differences (repeatable).")
    parser.add_argument("--require-page", action="append", type=int, default=[],
                        help="1-based after-slide number required to show a visible pixel difference (repeatable).")
    parser.add_argument("--diff-dir", type=Path, default=None,
                        help="Optional directory to save side-by-side Before/After/Diff PNGs for changed pages.")
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()

    try:
        files = [p.resolve() for p in (args.before_pdf, args.after_pdf, args.report)]
        if len(set(files)) != 3 or any(
            a.exists() and b.exists() and a.samefile(b)
            for i, a in enumerate(files)
            for b in files[i + 1:]
        ):
            raise ValueError("before_pdf, after_pdf, and report must be distinct files")
        if not 72 <= args.dpi <= 240:
            raise ValueError("Choose 72-240 DPI for visual comparison")

        pages = compare_pdfs(args.before_pdf, args.after_pdf, args.dpi, args.page_map, args.diff_dir)
        valid_slides = {p["slide"] for p in pages}
        actual = {p["slide"] for p in pages if p["changed"]}
        allowed = set(args.allow_page)
        requested = set(args.require_page)
        invalid = (allowed | requested) - valid_slides
        if invalid:
            raise ValueError(f"Invalid requested slide numbers: {sorted(invalid)}")

        extra = actual - allowed if allowed else set()
        missing = requested - actual
        scope_ok = (not extra) and (not missing)
        result = {
            "before": str(args.before_pdf),
            "before_sha256": digest(args.before_pdf),
            "after": str(args.after_pdf),
            "after_sha256": digest(args.after_pdf),
            "dpi": args.dpi,
            "page_map": args.page_map,
            "verdict": "PASS" if scope_ok else "SCOPE_VIOLATION",
            "pages": pages,
            "changed_pages": sorted(actual),
            "unchanged_pages": sorted(valid_slides - actual),
            "allowed_pages": sorted(allowed),
            "required_but_unchanged": sorted(missing),
            "outside_requested_scope": sorted(extra),
        }
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(json.dumps({
            "verdict": result["verdict"],
            "changed_pages": result["changed_pages"],
            "unchanged_pages": result["unchanged_pages"],
            "outside_requested_scope": result["outside_requested_scope"],
            "required_but_unchanged": result["required_but_unchanged"],
            "report": str(args.report),
        }, ensure_ascii=False, indent=2))
        if not scope_ok:
            raise ValueError(
                f"Visual diff violated requested scope (unexpected={sorted(extra)}, missing={sorted(missing)})"
            )
        return 0
    except (ValueError, OSError, RuntimeError) as err:
        sys.stderr.write(f"visual_diff: {err}\n")
        return 1


if __name__ == "__main__":
    sys.exit(main())
