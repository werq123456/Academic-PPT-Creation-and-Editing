#!/usr/bin/env python3
"""Dynamic Output Contract Assembler & Artifact Verifier for /app/output/result.json.

Reads /input/case.json to preserve exact case_id and honor every output_contract key,
merges verified editable PPTX, rendered PDF/PNG previews, page-level evidence map,
speaker notes script, precision revision report, pixel-level visual diff report,
template preservation proof, and honest uncertainties into /app/output/result.json.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def load_json(path_str: Optional[str]) -> Optional[Dict[str, Any]]:
    if not path_str:
        return None
    p = Path(path_str)
    if not p.is_file():
        return None
    return json.loads(p.read_text(encoding="utf-8-sig"))


def extract_contract_keys(output_contract: Any) -> List[str]:
    if isinstance(output_contract, list):
        return [str(k) for k in output_contract if isinstance(k, str)]
    if isinstance(output_contract, dict):
        if isinstance(output_contract.get("required"), list):
            return [str(k) for k in output_contract["required"]]
        if isinstance(output_contract.get("fields"), list):
            out = []
            for item in output_contract["fields"]:
                if isinstance(item, str):
                    out.append(item)
                elif isinstance(item, dict) and item.get("name"):
                    out.append(str(item["name"]))
            return out
        if isinstance(output_contract.get("properties"), dict):
            return [str(k) for k in output_contract["properties"].keys()]
        return [str(k) for k in output_contract.keys() if k not in ("description", "notes", "format", "type")]
    return []


def verify_files(paths: List[str]) -> Tuple[List[Dict[str, Any]], List[str]]:
    ok, missing = [], []
    seen = set()
    for raw in paths:
        if not raw or raw in seen:
            continue
        seen.add(raw)
        p = Path(raw)
        if p.is_file() and p.stat().st_size > 0:
            ok.append({
                "path": str(p),
                "filename": p.name,
                "format": p.suffix.lower().lstrip("."),
                "size_bytes": p.stat().st_size,
                "exists": True,
            })
        else:
            missing.append(raw)
    return ok, missing


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--case-json", default="/input/case.json")
    ap.add_argument("--case-id", default=None)
    ap.add_argument("--status", default="completed", choices=["completed", "partial", "blocked", "failed"])
    ap.add_argument("--summary", default="")
    ap.add_argument("--pptx", required=True, help="Primary editable .pptx deliverable path.")
    ap.add_argument("--pdf", default=None, help="Rendered native .pdf path.")
    ap.add_argument("--preview-dir", default=None, help="Directory containing slide-*.png and contact_sheet.png.")
    ap.add_argument("--evidence-map", default=None, help="Path to slide_evidence_map.json.")
    ap.add_argument("--notes-md", default=None, help="Path to standalone speaker_notes.md.")
    ap.add_argument("--render-audit", default=None, help="Path to render_audit.json.")
    ap.add_argument("--revision-report", default=None, help="Optional path to revise_deck.py revision_report.json.")
    ap.add_argument("--visual-diff-report", default=None, help="Optional path to visual_diff.py report JSON.")
    ap.add_argument("--intake-json", default=None, help="Optional intake_report.json (adds SHA-256 source hashes).")
    ap.add_argument("--plan-json", default=None, help="Optional slide_plan.json or revision_plan.json.")
    ap.add_argument("--uncertainty", action="append", default=[], help="Honest uncertainty or limitation note (repeatable).")
    ap.add_argument("--extra-fields", default=None, help="Optional JSON file with custom output_contract keys.")
    ap.add_argument("--strict-contract", action="store_true", help="Exit 1 if any custom output_contract key is unmatched.")
    ap.add_argument("--out", default="/app/output/result.json")
    args = ap.parse_args()

    case_data = load_json(args.case_json) or {}
    case_id = args.case_id or case_data.get("case_id") or case_data.get("id") or "unknown_case"

    map_data = load_json(args.evidence_map)
    audit_data = load_json(args.render_audit)
    rev_data = load_json(args.revision_report)
    diff_data = load_json(args.visual_diff_report)
    intake_data = load_json(args.intake_json)
    extra_data = load_json(args.extra_fields) or {}

    editable_paths = [args.pptx]
    if args.plan_json:
        editable_paths.append(args.plan_json)
    if args.notes_md:
        editable_paths.append(args.notes_md)
    editable_ok, editable_missing = verify_files(editable_paths)

    export_paths: List[str] = []
    if args.pdf:
        export_paths.append(args.pdf)
    elif audit_data and audit_data.get("pdf"):
        export_paths.append(str(audit_data["pdf"]))
    slide_pngs: List[str] = []
    contact_sheet: Optional[str] = None
    if args.preview_dir and Path(args.preview_dir).is_dir():
        pdir = Path(args.preview_dir)
        slide_pngs = [str(p) for p in sorted(pdir.glob("slide-*.png"))]
        cs = pdir / "contact_sheet.png"
        if cs.is_file():
            contact_sheet = str(cs)
    elif audit_data:
        slide_pngs = [c["png"] for c in audit_data.get("checks", []) if c.get("png")]
        if isinstance(audit_data.get("contact_sheet"), dict):
            contact_sheet = audit_data["contact_sheet"].get("path")
    export_paths.extend(slide_pngs)
    if contact_sheet:
        export_paths.append(contact_sheet)
    if diff_data:
        for pg in diff_data.get("pages", []):
            if pg.get("diff_png"):
                export_paths.append(pg["diff_png"])
    exports_ok, exports_missing = verify_files(export_paths)

    uncertainties: List[Any] = list(args.uncertainty)
    if map_data:
        for sl in map_data.get("slides", []):
            if sl.get("uncertainty"):
                uncertainties.append({"slide": sl["page"], "id": sl["id"], "note": sl["uncertainty"]})
        for w in map_data.get("warnings", []):
            uncertainties.append({"source": "build_deck", "note": w})
    if audit_data:
        for w in audit_data.get("warnings", []):
            uncertainties.append({"source": "render_audit", "note": w})
        for e in audit_data.get("errors", []):
            uncertainties.append({"source": "render_audit_error", "note": e})
    if diff_data and diff_data.get("verdict") != "PASS":
        uncertainties.append({"source": "visual_diff", "note": f"Visual diff status: {diff_data.get('verdict')}"})
    if editable_missing or exports_missing:
        uncertainties.append({
            "source": "artifact_check",
            "note": f"Missing artifacts: editable={editable_missing}, exports={exports_missing}",
        })

    eff_status = args.status
    if (editable_missing or exports_missing) and eff_status == "completed":
        eff_status = "partial"

    change_records: List[Dict[str, Any]] = []
    if map_data:
        if map_data.get("removed_original_slides"):
            change_records.append({"action": "removed_slides", "original_slides": map_data["removed_original_slides"]})
        for sl in map_data.get("slides", []):
            if sl.get("edits") or sl.get("original_slide_number") is None:
                change_records.append({
                    "page": sl["page"],
                    "id": sl["id"],
                    "original_slide_number": sl.get("original_slide_number"),
                    "edits": sl.get("edits", []),
                    "added_elements": [e["id"] for e in sl.get("elements", [])],
                })
    if rev_data:
        change_records.append({
            "action": "ooxml_scoped_revision",
            "source_sha256": rev_data.get("source_sha256"),
            "deck_sha256": rev_data.get("deck_sha256"),
            "changed_slide_numbers": rev_data.get("changed_slide_numbers", []),
            "changed_parts": rev_data.get("changed_parts", []),
            "unchanged_parts": rev_data.get("unchanged_parts"),
            "source_updates": rev_data.get("source_updates", []),
            "operations": rev_data.get("operations", []),
            "verification": rev_data.get("verification"),
        })

    slides_total = (
        map_data.get("slides_total") if map_data
        else (audit_data.get("pages") if audit_data else None)
    )
    result: Dict[str, Any] = {
        "case_id": case_id,
        "status": eff_status,
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "summary": args.summary or f"Academic presentation deliverable for {case_id} ({slides_total or '?'} slides, editable PPTX + rendered PDF/PNG).",
        "editable_deck": args.pptx,
        "editable_sources": editable_ok,
        "exports": exports_ok,
        "rendered_pdf": args.pdf or (audit_data.get("pdf") if audit_data else None),
        "slide_previews": slide_pngs,
        "contact_sheet": contact_sheet,
        "speaker_notes_file": args.notes_md,
        "evidence_map_file": args.evidence_map,
        "render_audit_file": args.render_audit,
        "revision_report_file": args.revision_report,
        "visual_diff_report_file": args.visual_diff_report,
        "source_hashes": intake_data.get("source_hashes", {}) if intake_data else {},
        "sources": map_data.get("sources", []) if map_data else [],
        "presentation_summary": {
            "mode": "revision" if rev_data and not map_data else (map_data.get("mode") if map_data else None),
            "audience": map_data.get("audience") if map_data else None,
            "slides_total": slides_total,
            "timing": map_data.get("timing") if map_data else None,
            "template_preserved_intact": map_data.get("template_preserved_intact") if map_data else (True if rev_data else None),
            "template_xml_parts_verified": map_data.get("template_xml_parts_verified") if map_data else None,
            "untouched_original_slides_verified": map_data.get("untouched_original_slides_verified") if map_data else [],
        },
        "slide_evidence_map": [
            {
                "page": sl["page"],
                "id": sl["id"],
                "role": sl.get("role"),
                "title": sl.get("title"),
                "claim": sl.get("claim"),
                "seconds": sl.get("seconds"),
                "evidence_locators": sl.get("evidence_locators", []),
                "uncertainty": sl.get("uncertainty"),
            }
            for sl in (map_data.get("slides", []) if map_data else [])
        ],
        "render_and_version_record": {
            "renderer": audit_data.get("renderer") if audit_data else None,
            "verdict": audit_data.get("verdict") if audit_data else None,
            "dpi": audit_data.get("dpi") if audit_data else None,
            "pptx_sha256": (
                rev_data.get("deck_sha256") if rev_data
                else (map_data.get("pptx_sha256") if map_data else (audit_data.get("pptx_sha256") if audit_data else None))
            ),
            "baseline_pptx_sha256": rev_data.get("source_sha256") if rev_data else None,
            "pdf_sha256": audit_data.get("pdf_sha256") if audit_data else None,
            "batch_consistency": audit_data.get("batch_consistency") if audit_data else None,
        },
        "visual_diff": {
            "verdict": diff_data.get("verdict"),
            "before_sha256": diff_data.get("before_sha256"),
            "after_sha256": diff_data.get("after_sha256"),
            "changed_pages": diff_data.get("changed_pages", []),
            "unchanged_pages": diff_data.get("unchanged_pages", []),
            "outside_requested_scope": diff_data.get("outside_requested_scope", []),
            "required_but_unchanged": diff_data.get("required_but_unchanged", []),
        } if diff_data else None,
        "change_records": change_records,
        "uncertainties": uncertainties,
    }

    for k, v in extra_data.items():
        result[k] = v

    contract_keys = extract_contract_keys(case_data.get("output_contract"))
    alias_map = {
        "pptx": result["editable_deck"],
        "deck": result["editable_deck"],
        "deck_path": result["editable_deck"],
        "output_pptx": result["editable_deck"],
        "presentation": result["editable_deck"],
        "editable_file": result["editable_deck"],
        "editable_files": [e["path"] for e in editable_ok],
        "pdf": result["rendered_pdf"],
        "output_pdf": result["rendered_pdf"],
        "export_files": [e["path"] for e in exports_ok],
        "rendered_previews": slide_pngs,
        "preview_images": slide_pngs,
        "slide_images": slide_pngs,
        "previews": slide_pngs,
        "notes": result["speaker_notes_file"],
        "speaker_notes": result["speaker_notes_file"],
        "speaker_script": result["speaker_notes_file"],
        "evidence_map": result["slide_evidence_map"],
        "evidence": result["slide_evidence_map"],
        "page_evidence": result["slide_evidence_map"],
        "provenance": result["slide_evidence_map"],
        "change_record": change_records,
        "revision_record": change_records,
        "revision_summary": change_records,
        "changes": change_records,
        "change_log": change_records,
        "changelog": change_records,
        "edits": change_records,
        "render_report": result["render_and_version_record"],
        "audit_report": result["render_and_version_record"],
        "version_record": result["render_and_version_record"],
        "template_check": result["presentation_summary"],
        "page_diffs": result["visual_diff"],
        "diff_report": result["visual_diff"],
        "uncertainty": uncertainties,
        "limitations": uncertainties,
    }
    missing_keys = []
    for ck in contract_keys:
        if ck not in result:
            if ck in alias_map:
                result[ck] = alias_map[ck]
            else:
                missing_keys.append(ck)

    result["contract_check"] = {
        "declared_contract_keys": contract_keys,
        "missing_contract_keys": missing_keys,
        "missing_artifacts": editable_missing + exports_missing,
        "all_verified": (not missing_keys) and (not editable_missing) and (not exports_missing),
    }

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({
        "status": eff_status,
        "case_id": case_id,
        "out": str(out_path),
        "contract_check": result["contract_check"],
    }, ensure_ascii=False, indent=2))
    if editable_missing:
        return 1
    if args.strict_contract and (missing_keys or exports_missing):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
