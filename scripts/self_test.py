#!/usr/bin/env python3
"""Offline End-to-End Self-Test Suite for academic-presentation-creation-and-editing.

Tests all core workflows without external network calls or formal competition data:
  1. Universal intake (paper_intake.py inspect)
  2. Native 4-slide creation on real 16:9 POTX template + render & audit (build_deck.py + render_and_audit.py)
  3. Atomic source-table-linked precision OOXML revision syncing CSV -> chart cache + embedded XLSX +
     headline + table cell + speaker notes with byte-identical untouched ZIP parts (revise_deck.py)
  4. Pixel-level visual diff between before/after native PDFs verifying strict single-slide locality (visual_diff.py)
  5. Adversarial rejection (bad source_sha256, out-of-scope pixel change) + dynamic result.json contract check
     + Harbor text-only submission constraints check.
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
EXAMPLES = ROOT / "examples"


def run(cmd: list[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if expect_ok and proc.returncode != 0:
        raise RuntimeError(
            f"Command failed (rc={proc.returncode}): {' '.join(cmd)}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    if (not expect_ok) and proc.returncode == 0:
        raise RuntimeError(f"Expected failure but succeeded: {' '.join(cmd)}\nSTDOUT:\n{proc.stdout}")
    return proc


def check_package_constraints() -> dict:
    files = []
    bad_ext = {".pptx", ".potx", ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".zip", ".pyc", ".xlsx", ".docx"}
    total_bytes = 0
    for p in ROOT.rglob("*"):
        if ".git" in p.parts or "__pycache__" in p.parts:
            continue
        if p.is_symlink():
            raise RuntimeError(f"Symlink forbidden in submission: {p}")
        if p.is_file():
            if p.name.startswith("."):
                continue
            size = p.stat().st_size
            if size > 500 * 1024:
                raise RuntimeError(f"File exceeds 500 KB limit: {p} ({size} B)")
            if p.suffix.lower() in bad_ext:
                raise RuntimeError(f"Binary artifact forbidden in skill package: {p}")
            p.read_text(encoding="utf-8")
            total_bytes += size
            files.append(str(p.relative_to(ROOT)))
    if len(files) > 50:
        raise RuntimeError(f"Too many files ({len(files)} > 50)")
    if total_bytes > 2 * 1024 * 1024:
        raise RuntimeError(f"Total size exceeds 2 MB ({total_bytes} B)")
    for req in ("SKILL.md", "SUBMISSION.md", "GITHUB_URL.txt", "README.md"):
        if req not in files:
            raise RuntimeError(f"Missing required root file: {req}")
    return {"ok": True, "file_count": len(files), "total_bytes": total_bytes}


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--save-preview-dir", type=Path, default=None,
                    help="Optional directory to copy rendered contact sheets and visual diff PNGs for inspection.")
    args = ap.parse_args()

    summary: dict = {}
    with tempfile.TemporaryDirectory(prefix="ch7-selftest-") as tmp:
        work = Path(tmp)
        inp = work / "input"
        inp.mkdir()
        shutil.copy2(EXAMPLES / "paper_excerpt.md", inp / "paper_excerpt.md")
        shutil.copy2(EXAMPLES / "evaporation_before.csv", inp / "evaporation_before.csv")
        shutil.copy2(EXAMPLES / "evaporation_reviewed.csv", inp / "evaporation_reviewed.csv")

        # Create real 16:9 POTX template
        tpl_pptx = inp / "demo_template.pptx"
        tpl_potx = inp / "demo_template.potx"
        run([sys.executable, "-B", str(EXAMPLES / "make_demo_template.py"), str(tpl_pptx), "--potx", str(tpl_potx)])

        # 1. Universal intake
        intake_dir = work / "intake"
        run([sys.executable, "-B", str(SCRIPTS / "paper_intake.py"),
             "inspect", "--input-dir", str(inp), "--work-dir", str(intake_dir)])
        intake_rep = json.loads((intake_dir / "intake_report.json").read_text(encoding="utf-8"))
        assert len(intake_rep.get("source_hashes", {})) >= 4, "Expected hashes for paper, CSVs, and template"
        summary["1_intake"] = {
            "status": "PASS",
            "files_hashed": len(intake_rep["source_hashes"]),
            "templates_found": len(intake_rep.get("templates", [])),
        }

        # 2. Build initial 4-slide native deck + render & audit
        plan_obj = json.loads((EXAMPLES / "sample_slide_plan.json").read_text(encoding="utf-8"))
        plan_obj["template"] = str(tpl_potx)
        plan_path = work / "slide_plan.json"
        plan_path.write_text(json.dumps(plan_obj, indent=2), encoding="utf-8")

        before_pptx = work / "before_deck.pptx"
        ev_map = work / "slide_evidence_map.json"
        notes_md = work / "speaker_notes.md"
        run([sys.executable, "-B", str(SCRIPTS / "build_deck.py"),
             "build", str(plan_path), str(before_pptx),
             "--out-map", str(ev_map),
             "--out-notes", str(notes_md)])
        map_data = json.loads(ev_map.read_text(encoding="utf-8"))
        assert map_data["template_preserved_intact"] is True
        assert map_data["slides_total"] == 4

        before_preview = work / "before_preview"
        before_audit_path = work / "before_audit.json"
        run([sys.executable, "-B", str(SCRIPTS / "render_and_audit.py"),
             str(before_pptx), str(before_preview),
             "--map", str(ev_map),
             "--out-report", str(before_audit_path)])
        before_audit = json.loads(before_audit_path.read_text(encoding="utf-8"))
        assert before_audit["verdict"] == "PASS", f"Before render audit failed: {before_audit}"
        assert before_audit["batch_consistency"]["single_master_coverage_pct"] == 100.0
        summary["2_create_and_render"] = {
            "status": "PASS",
            "slides": map_data["slides_total"],
            "template_preserved_intact": map_data["template_preserved_intact"],
            "renderer": before_audit["renderer"],
            "verdict": before_audit["verdict"],
            "single_master_pct": before_audit["batch_consistency"]["single_master_coverage_pct"],
        }

        # 3. Inspect starting deck & apply atomic source-table-linked OOXML precision revision
        obj_report = work / "baseline_objects.json"
        run([sys.executable, "-B", str(SCRIPTS / "revise_deck.py"),
             "inspect", str(before_pptx), "--report", str(obj_report)])
        insp = json.loads(obj_report.read_text(encoding="utf-8"))
        assert insp["slide_count"] == 4

        slide3 = insp["slides"][2]
        title_id = next(s["shape_id"] for s in slide3["shapes"] if s.get("placeholder_idx") == 0)
        chart_id = next(s["shape_id"] for s in slide3["shapes"] if "chart_series" in s)
        table_id = next(s["shape_id"] for s in slide3["shapes"] if "table_cells" in s)
        sample_plan = json.loads((EXAMPLES / "sample_revision_plan.json").read_text(encoding="utf-8"))
        rev_plan_data = json.loads(json.dumps(sample_plan))
        rev_plan_data["source_sha256"] = insp["sha256"]
        targets = rev_plan_data["source_updates"][0]["targets"]
        assert targets[0]["shape_id"] == chart_id, f"Sample chart shape_id mismatch: {targets[0]['shape_id']} vs {chart_id}"
        assert targets[1]["shape_id"] == title_id, f"Sample title shape_id mismatch: {targets[1]['shape_id']} vs {title_id}"
        assert targets[2]["shape_id"] == table_id, f"Sample table shape_id mismatch: {targets[2]['shape_id']} vs {table_id}"

        rev_dir = work / "rev_plan_dir"
        rev_dir.mkdir()
        shutil.copy2(EXAMPLES / "evaporation_before.csv", rev_dir / "evaporation_before.csv")
        shutil.copy2(EXAMPLES / "evaporation_reviewed.csv", rev_dir / "evaporation_reviewed.csv")
        rev_plan_path = rev_dir / "revision_plan.json"
        rev_plan_path.write_text(json.dumps(rev_plan_data, indent=2), encoding="utf-8")

        after_pptx = work / "after_deck.pptx"
        rev_report_path = work / "revision_report.json"
        run([sys.executable, "-B", str(SCRIPTS / "revise_deck.py"),
             "apply", str(before_pptx), str(rev_plan_path), str(after_pptx),
             "--report", str(rev_report_path)])
        rev_rep = json.loads(rev_report_path.read_text(encoding="utf-8"))
        assert rev_rep["changed_slide_numbers"] == [3]
        assert all(op.get("verified_after_reopen") is True for op in rev_rep["operations"])
        assert len(rev_rep["changed_parts"]) == 4, f"Expected 4 changed parts (slide3, chart, xlsx, notes3), got {rev_rep['changed_parts']}"
        assert rev_rep["unchanged_parts"] > 20

        with ZipFile(before_pptx) as zb, ZipFile(after_pptx) as za:
            for untouched in ("ppt/slides/slide1.xml", "ppt/slides/slide2.xml", "ppt/slides/slide4.xml"):
                assert zb.read(untouched) == za.read(untouched), f"{untouched} was unexpectedly modified!"

        summary["3_atomic_source_revision"] = {
            "status": "PASS",
            "changed_slides": rev_rep["changed_slide_numbers"],
            "changed_parts": rev_rep["changed_parts"],
            "unchanged_parts": rev_rep["unchanged_parts"],
            "all_verified_after_reopen": True,
            "untouched_slides_byte_identical": True,
        }

        # 4. Render revised deck & run pixel-level visual diff
        after_preview = work / "after_preview"
        after_audit_path = work / "after_audit.json"
        run([sys.executable, "-B", str(SCRIPTS / "render_and_audit.py"),
             str(after_pptx), str(after_preview),
             "--out-report", str(after_audit_path)])
        after_audit = json.loads(after_audit_path.read_text(encoding="utf-8"))
        assert after_audit["verdict"] == "PASS", f"After render audit failed: {after_audit}"

        diff_dir = work / "visual_diffs"
        diff_report_path = work / "visual_diff.json"
        run([sys.executable, "-B", str(SCRIPTS / "visual_diff.py"),
             before_audit["pdf"], after_audit["pdf"],
             "--dpi", "120",
             "--allow-page", "3", "--require-page", "3",
             "--diff-dir", str(diff_dir),
             "--report", str(diff_report_path)])
        diff_rep = json.loads(diff_report_path.read_text(encoding="utf-8"))
        assert diff_rep["verdict"] == "PASS"
        assert diff_rep["changed_pages"] == [3]
        assert diff_rep["unchanged_pages"] == [1, 2, 4]
        assert (diff_dir / "diff-slide-03.png").is_file()
        summary["4_pixel_visual_diff"] = {
            "status": "PASS",
            "verdict": diff_rep["verdict"],
            "changed_pages": diff_rep["changed_pages"],
            "unchanged_pages": diff_rep["unchanged_pages"],
            "slide3_changed_pct": diff_rep["pages"][2]["changed_pct"],
            "diff_png_created": True,
        }

        # 5. Adversarial checks & dynamic result.json contract check
        bad_sha_plan = rev_dir / "bad_sha.json"
        bad_data = json.loads(json.dumps(rev_plan_data))
        bad_data["source_sha256"] = "0" * 64
        bad_sha_plan.write_text(json.dumps(bad_data), encoding="utf-8")
        run([sys.executable, "-B", str(SCRIPTS / "revise_deck.py"),
             "apply", str(before_pptx), str(bad_sha_plan), str(work / "never.pptx"),
             "--report", str(work / "never.json")], expect_ok=False)

        run([sys.executable, "-B", str(SCRIPTS / "visual_diff.py"),
             before_audit["pdf"], after_audit["pdf"],
             "--allow-page", "1",
             "--report", str(work / "bad_diff.json")], expect_ok=False)

        case_json = work / "case.json"
        case_json.write_text(json.dumps({
            "case_id": "synthetic-ch7-case",
            "output_contract": [
                "editable_deck", "rendered_pdf", "slide_previews",
                "slide_evidence_map", "revision_record", "page_diffs", "uncertainties"
            ],
        }), encoding="utf-8")
        res_json = work / "result.json"
        run([sys.executable, "-B", str(SCRIPTS / "build_result.py"),
             "--case-json", str(case_json),
             "--pptx", str(after_pptx),
             "--preview-dir", str(after_preview),
             "--evidence-map", str(ev_map),
             "--notes-md", str(notes_md),
             "--render-audit", str(after_audit_path),
             "--revision-report", str(rev_report_path),
             "--visual-diff-report", str(diff_report_path),
             "--intake-json", str(intake_dir / "intake_report.json"),
             "--plan-json", str(rev_plan_path),
             "--out", str(res_json)])
        res_data = json.loads(res_json.read_text(encoding="utf-8"))
        assert res_data["contract_check"]["all_verified"] is True
        assert res_data["case_id"] == "synthetic-ch7-case"
        assert res_data["visual_diff"]["changed_pages"] == [3]
        summary["5_adversarial_and_contract"] = {
            "status": "PASS",
            "bad_sha256_rejected": True,
            "out_of_scope_diff_rejected": True,
            "contract_all_verified": True,
        }

        if args.save_preview_dir:
            args.save_preview_dir.mkdir(parents=True, exist_ok=True)
            shutil.copy2(before_preview / "contact_sheet.png", args.save_preview_dir / "before_contact_sheet.png")
            shutil.copy2(after_preview / "contact_sheet.png", args.save_preview_dir / "after_contact_sheet.png")
            shutil.copy2(diff_dir / "diff-slide-03.png", args.save_preview_dir / "diff-slide-03.png")

    summary["package_constraints"] = check_package_constraints()
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
