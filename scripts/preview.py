#!/usr/bin/env python3
"""Render the native PPTX and verify actual PDF pages, raster previews and editable objects."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
from zipfile import ZipFile

import fitz
from pptx import Presentation


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def libreoffice_export(soffice, pptx, pdf):
    with tempfile.TemporaryDirectory(prefix="ppt-proof-") as directory:
        work = Path(directory)
        run = subprocess.run([soffice, f"-env:UserInstallation={(work/'profile').as_uri()}",
                              "--headless", "--convert-to", "pdf:impress_pdf_Export",
                              "--outdir", str(work), str(pptx)],
                             capture_output=True, text=True, timeout=120)
        export = work/f"{pptx.stem}.pdf"
        if run.returncode or not export.is_file():
            raise ValueError((run.stderr or run.stdout).strip() or "LibreOffice produced no PDF")
        shutil.copyfile(export, pdf)


def powerpoint_export(pptx, pdf):
    import win32com.client

    application = win32com.client.Dispatch("PowerPoint.Application")
    prior = application.Presentations.Count
    deck = None
    try:
        # Read-only and without a presentation window. Export does not modify the input.
        deck = application.Presentations.Open(str(pptx), True, False, False)
        version = str(application.Version)
        deck.SaveAs(str(pdf), 32)
        return version
    finally:
        if deck is not None:
            deck.Close()
        if prior == 0 and application.Presentations.Count == 0:
            application.Quit()


def export(pptx, pdf, backend):
    failures = []
    if backend in {"auto", "libreoffice"}:
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if exe:
            try:
                libreoffice_export(exe, pptx, pdf)
                return "LibreOffice Impress", failures
            except (ValueError, OSError, subprocess.TimeoutExpired) as error:
                failures.append(f"LibreOffice: {error}")
        else:
            failures.append("LibreOffice executable unavailable")
    if backend in {"auto", "powerpoint"} and os.name == "nt":
        try:
            version = powerpoint_export(pptx, pdf)
            if pdf.is_file():
                return f"Microsoft PowerPoint {version}", failures
            failures.append("Microsoft PowerPoint produced no PDF")
        except Exception as error:
            failures.append(f"Microsoft PowerPoint: {error}")
    raise ValueError("No working native PPTX renderer. " + " | ".join(failures))


def phrase_check(page, phrases):
    normalized = [" ".join(page.get_text(sort=order).split()) for order in (False, True)]
    normalized.extend(" ".join(block[4].split()) for block in page.get_text("blocks") if block[6] == 0)
    return {phrase: any(" ".join(phrase.split()) in text for text in normalized) for phrase in phrases}


def native_objects(slide):
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return {"title": slide.shapes.title.text if slide.shapes.title else None,
            "layout": slide.slide_layout.name,
            "layout_part": str(slide.slide_layout.part.partname).lstrip("/"),
            "text_objects": sum(s.has_text_frame and bool(s.text.strip()) for s in slide.shapes),
            "native_charts": sum(s.has_chart for s in slide.shapes),
            "native_tables": sum(s.has_table for s in slide.shapes),
            "native_speaker_notes_present": bool(notes and notes.text.strip())}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("output_dir", type=Path)
    parser.add_argument("--backend", choices=["auto", "libreoffice", "powerpoint"], default="auto")
    parser.add_argument("--existing-pdf", type=Path, help="Use a real PDF already exported from this PPTX")
    parser.add_argument("--renderer", help="Renderer/version used for --existing-pdf")
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--expect", action="append", default=[], metavar="PAGE=TEXT")
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    try:
        if not 72 <= args.dpi <= 300:
            raise ValueError("Choose 72–300 DPI for slide review")
        if args.existing_pdf and not args.renderer:
            raise ValueError("Document the native renderer used for an existing PDF")
        src = args.pptx.resolve()
        output = args.output_dir.resolve()
        pdf = output/f"{src.stem}.pdf"
        report_path = args.report.resolve()
        protected = {src, pdf}
        if args.existing_pdf:
            protected.add(args.existing_pdf.resolve())
        if any(report_path == path or (report_path.exists() and path.exists() and report_path.samefile(path))
               for path in protected):
            raise ValueError("Keep the report path distinct from the deck and PDF")
        with ZipFile(src) as package:
            bad = package.testzip()
            if bad:
                raise ValueError(f"Damaged PPTX package entry: {bad}")
        prs = Presentation(str(src))
        png_paths = {output/f"slide-{index:02d}.png" for index in range(1, len(prs.slides)+1)}
        if report_path in png_paths:
            raise ValueError("Keep the report path distinct from the PNG previews")
        expected = {}
        for phrase in args.expect:
            index, value = phrase.split("=", 1)
            page = int(index)
            if not 1 <= page <= len(prs.slides) or not value.strip():
                raise ValueError(f"Invalid expected content {phrase!r}")
            expected.setdefault(page, []).append(value)
        output.mkdir(parents=True, exist_ok=True)
        if args.existing_pdf:
            if args.existing_pdf.resolve() != pdf:
                shutil.copyfile(args.existing_pdf, pdf)
            engine, failures = args.renderer, []
        else:
            with tempfile.TemporaryDirectory(prefix="slide-render-") as folder:
                fresh = Path(folder)/pdf.name
                engine, failures = export(src, fresh, args.backend)
                shutil.copyfile(fresh, pdf)
        reports, text_issues = [], []
        with fitz.open(str(pdf)) as doc:
            if not doc.is_pdf or len(doc) != len(prs.slides):
                raise ValueError(f"Native output has {len(doc)} PDF pages for {len(prs.slides)} PPTX slides")
            expected_points = [prs.slide_width/12700, prs.slide_height/12700]
            for index, (page, slide) in enumerate(zip(doc, prs.slides), start=1):
                size = [round(page.rect.width, 3), round(page.rect.height, 3)]
                same_size = all(abs(a-b) <= 1.5 for a, b in zip(size, expected_points))
                pixels = page.get_pixmap(dpi=args.dpi, alpha=False)
                if not page.get_contents() or len(set(pixels.samples)) < 2:
                    text_issues.append(f"page {index} appears blank")
                path = output/f"slide-{index:02d}.png"
                pixels.save(str(path))
                with fitz.open(str(path)) as check:
                    if check.page_count != 1:
                        raise ValueError(f"Could not reopen {path}")
                text_checks = phrase_check(page, expected.get(index, []))
                if not same_size:
                    text_issues.append(f"page {index} dimensions differ from the native canvas")
                if not all(text_checks.values()):
                    text_issues.append(f"page {index} expected PDF text missing: "+
                                       ", ".join(p for p in text_checks if not text_checks[p]))
                fonts = page.get_fonts()
                reports.append({"page": index, **native_objects(slide), "pdf_points": size,
                                "size_matches_native": same_size, "vector_paths": len(page.get_drawings()),
                                "pdf_fonts": sorted({font[3] for font in fonts}),
                                "embedded_fonts": sorted({f[3] for f in fonts if f[0] and doc.extract_font(f[0])[-1]}),
                                "text_checks": text_checks, "png": str(path),
                                "pixel_size": [pixels.width, pixels.height], "png_sha256": digest(path)})
        report = {"pptx": str(src), "pptx_sha256": digest(src), "pdf": str(pdf),
                  "pdf_sha256": digest(pdf), "renderer": engine, "renderer_fallbacks": failures,
                  "pages": len(reports), "dpi": args.dpi, "color": "RGB", "checks": reports, "issues": text_issues}
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
        if text_issues:
            raise ValueError(" | ".join(text_issues))
    except (ValueError, OSError, RuntimeError) as error:
        parser.exit(1, f"preview: {error}\n")


if __name__ == "__main__":
    main()
