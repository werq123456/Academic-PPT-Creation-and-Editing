#!/usr/bin/env python3
"""Build or narrowly edit native PowerPoint slides from an evidence-led slide plan."""

import argparse
from hashlib import sha256
from io import BytesIO
import json
import math
from pathlib import Path
import re
import sys
from zipfile import ZipFile

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

VERSION = "1.0.0"
ID = re.compile(r"[A-Za-z_][A-Za-z0-9_.-]*\Z")
TEMPLATE_PART = re.compile(r"ppt/(slideMasters|slideLayouts|theme)/.*\.(xml|rels)\Z")
CONTENT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
POTX = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def require(ok, message):
    if not ok:
        raise ValueError(message)


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def indexed(items, label):
    result = {}
    for item in items:
        ident = item["id"]
        require(isinstance(ident, str) and ID.fullmatch(ident), f"{label}: invalid ID {ident!r}")
        require(ident not in result, f"{label}: duplicate ID {ident}")
        result[ident] = item
    return result


def refs(item, sources, label):
    ids = item.get("evidence", [])
    require(isinstance(ids, list) and all(key in sources for key in ids), f"{label}: unknown evidence ID")
    require(ids or item.get("uncertainty"), f"{label}: supply evidence or an uncertainty explanation")
    return ids


def numbers(values):
    return all(type(n) in (float, int) and math.isfinite(n) for n in values)


def inches(value):
    return round(value/914400, 4)


def geometry(shape):
    values = [getattr(shape, key) for key in ("left", "top", "width", "height")]
    return [inches(value) if value is not None else None for value in values]


def package_parts(path, pattern):
    with ZipFile(path) as archive:
        return {name: sha256(etree.tostring(etree.fromstring(archive.read(name)), method="c14n")).hexdigest()
                for name in archive.namelist() if pattern.fullmatch(name)}


def load_powerpoint(path):
    if path is None:
        return Presentation()
    require(path.suffix.lower() in {".pptx", ".potx"}, "This helper accepts PPTX and POTX")
    if path.suffix.lower() == ".pptx":
        return Presentation(str(path))
    # POTX uses the same native parts and relationships as PPTX.
    buffer = BytesIO()
    with ZipFile(path) as source, ZipFile(buffer, "w") as target:
        content = etree.fromstring(source.read("[Content_Types].xml"))
        main = [part for part in content.findall(f"{CONTENT_NS}Override")
                if part.get("ContentType") == POTX]
        require(len(main) == 1, "Missing editable PowerPoint template package entry")
        main[0].set("ContentType", PPTX)
        for name in source.namelist():
            target.writestr(name, etree.tostring(content) if name == "[Content_Types].xml" else source.read(name))
    buffer.seek(0)
    return Presentation(buffer)


def placeholder(shape):
    return {"idx": shape.placeholder_format.idx, "type": str(shape.placeholder_format.type),
            "name": shape.name, "box_inches": geometry(shape)}


def layouts(prs):
    return [{"master": mi, "index": li, "name": layout.name,
             "part": str(layout.part.partname).lstrip("/"),
             "master_part": str(master.part.partname).lstrip("/"),
             "placeholders": [placeholder(p) for p in layout.placeholders]}
            for mi, master in enumerate(prs.slide_masters)
            for li, layout in enumerate(master.slide_layouts)]


def all_shapes(shapes):
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from all_shapes(shape.shapes)


def inspect_shape(shape):
    entry = {"id": shape.shape_id, "name": shape.name, "kind": str(shape.shape_type),
             "placeholder_idx": shape.placeholder_format.idx if shape.is_placeholder else None,
             "box_inches": geometry(shape), "text": shape.text if shape.has_text_frame else None}
    if shape.has_table:
        table = shape.table
        entry["cells"] = [[table.cell(r,c).text for c in range(len(table.columns))]
                          for r in range(len(table.rows))]
    if shape.has_chart:
        native = shape.chart
        try:
            entry["chart_series"] = [{"name": item.name, "values": list(item.values)}
                                     for item in native.series]
            if native.plots and hasattr(native.plots[0], "categories"):
                entry["chart_first_plot_categories"] = [v.label for v in native.plots[0].categories]
        except (AttributeError, ValueError, NotImplementedError) as error:
            entry["chart_inspection_warning"] = str(error)
    return entry


def read_slide(slide):
    note_frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return {"slide_id": slide.slide_id, "slide_part": str(slide.part.partname).lstrip("/"),
            "layout": slide.slide_layout.name,
            "layout_part": str(slide.slide_layout.part.partname).lstrip("/"),
            "notes": note_frame.text if note_frame is not None else None,
            "shapes": [inspect_shape(shape) for shape in all_shapes(slide.shapes)]}


def inspect(path):
    prs = load_powerpoint(path)
    return {"input": str(path), "sha256": digest(path), "slide_inches": [inches(prs.slide_width),
            inches(prs.slide_height)], "layouts": layouts(prs),
            "slides": [read_slide(slide) for slide in prs.slides]}


def maybe_layout(prs, target):
    require(target is not None, "Choose an actual layout from deck.py inspect")
    if type(target) is int:
        require(0 <= target < len(prs.slide_masters[0].slide_layouts), "Invalid layout index")
        return prs.slide_masters[0].slide_layouts[target]
    if isinstance(target, str):
        target = {"name": target}
    master = target.get("master", 0)
    require(type(master) is int and 0 <= master < len(prs.slide_masters), "Invalid master index")
    candidates = prs.slide_masters[master].slide_layouts
    if "index" in target:
        li = target["index"]
        require(type(li) is int and 0 <= li < len(candidates), "Invalid layout index")
        chosen = candidates[li]
        require("name" not in target or target["name"] == chosen.name, "Layout index and name disagree")
        return chosen
    matches = [layout for layout in candidates if layout.name == target["name"]]
    require(len(matches) == 1, f"Layout name must identify exactly one layout: {target['name']}")
    return matches[0]


def discard_template_slides(prs):
    # python-pptx does not expose removal. Keep every master/layout intact.
    identifiers = prs.slides._sldIdLst
    for slide_id in list(identifiers):
        identifiers.remove(slide_id)
        prs.part.drop_rel(slide_id.rId)


def slot(slide, index):
    require(type(index) is int, "Placeholder index must be an integer from inspect")
    matches = [shape for shape in slide.placeholders if shape.placeholder_format.idx == index]
    require(len(matches) == 1, f"Placeholder idx {index} missing or ambiguous on the actual layout")
    return matches[0]


def warn_density(paragraph, box, warning, label, size):
    if not paragraph:
        return
    widths = [sum(1 if ord(c) > 0x2E80 else 0.53 for c in line) * size
              for line in paragraph.split("\n")]
    expected_lines = sum(max(1, math.ceil(line/max((box[2]-0.2)*72, 1))) for line in widths)
    if expected_lines*size*1.22 > max((box[3]-0.12)*72, 1):
        warning.append(f"{label}: estimate suggests crowding; inspect the actual rendered slide")


def write_paragraphs(shape, records, warnings, label, fallback_pt=20):
    require(shape.has_text_frame, f"{label}: expected an editable text placeholder")
    frame = shape.text_frame
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.clear()
    first = frame.paragraphs[0]
    box = geometry(shape)
    numbered_text = []
    for i, data in enumerate(records):
        paragraph = first if i == 0 else frame.add_paragraph()
        paragraph.level = data.get("level", 0)
        if data.get("font_pt") is not None:
            require(numbers([data["font_pt"]]) and data["font_pt"] > 0, f"{label}: invalid font size")
            paragraph.font.size = Pt(data["font_pt"])
            if data["font_pt"] < 12:
                warnings.append(f"{label}: explicit font below 12 pt; verify projected readability")
        paragraph.text = str(data["text"])
        numbered_text.append(paragraph.text)
    estimate_size = max((row.get("font_pt", fallback_pt) for row in records), default=fallback_pt)
    warn_density("\n".join(numbered_text), box, warnings, label, estimate_size)


def replacement(slide, item):
    shapes = [shape for shape in all_shapes(slide.shapes) if shape.shape_id == item["shape_id"]]
    require(len(shapes) == 1 and shapes[0].has_text_frame, "Target shape ID must identify one editable text object")
    target = shapes[0]
    old, new = item["before"], item["after"]
    require(isinstance(old, str) and old and isinstance(new, str) and old != new,
            "The edit must specify a nonempty old text segment and a real replacement")
    runs = [run for p in target.text_frame.paragraphs for run in p.runs if old in run.text]
    require(len(runs) == 1 and runs[0].text.count(old) == 1,
            "Expected one matching native text run in the specified shape")
    runs[0].text = runs[0].text.replace(old, new, 1)
    return {"shape_id": target.shape_id, "before": old, "after": new}


def placement(slide, element, prs):
    require(("placeholder" in element) != ("box_inches" in element), f"{element['id']}: choose one placement")
    if "placeholder" in element:
        shape = slot(slide, element["placeholder"])
        require(not shape.has_text_frame or not shape.text.strip(),
                f"{element['id']}: requested placeholder already contains visible text")
        result = geometry(shape)
    else:
        result = element["box_inches"]
    require(isinstance(result, (list, tuple)) and len(result) == 4 and numbers(result),
            f"{element['id']}: box must be [left, top, width, height] inches")
    x, y, w, h = result
    require(min(x, y) >= 0 and min(w, h) > 0 and x+w <= inches(prs.slide_width)+0.001
            and y+h <= inches(prs.slide_height)+0.001,
            f"{element['id']}: box lies outside the slide canvas")
    return tuple(map(Inches, result))


def chart(slide, box, item, sources):
    types = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
             "line": XL_CHART_TYPE.LINE_MARKERS}
    chart_type = types.get(item["chart_type"])
    require(chart_type is not None, f"{item['id']}: unknown native chart type")
    categories = item["categories"]
    require(categories and len(set(categories)) == len(categories), f"{item['id']}: duplicate or missing categories")
    format_code = item.get("number_format", "General")
    require(isinstance(format_code, str) and format_code.strip(), f"{item['id']}: invalid number format")
    data = CategoryChartData(number_format=format_code)
    data.categories = categories
    for s in item["series"]:
        refs(s, sources, f"{item['id']}/{s['label']}")
        require(len(s["values"]) == len(categories) and numbers(s["values"]),
                f"{item['id']}/{s['label']}: every category needs a finite source value")
        data.add_series(s["label"], s["values"])
    require(item["series"], f"{item['id']}: missing chart series")
    require(isinstance(item["units"], str) and item["units"].strip(), f"{item['id']}: missing units")
    frame = slide.shapes.add_chart(chart_type, *box, data)
    native = frame.chart
    native.has_legend = len(item["series"]) > 1
    if native.has_legend:
        native.legend.position = XL_LEGEND_POSITION.BOTTOM
    native.value_axis.has_title = True
    native.value_axis.axis_title.text_frame.text = item["units"]
    plotted = [n for s in item["series"] for n in s["values"]]
    if item["chart_type"] in {"column", "bar"} and min(plotted) >= 0:
        native.value_axis.minimum_scale = 0
    axis = item.get("axis", {})
    if "minimum" in axis:
        require(numbers([axis["minimum"]]) and axis["minimum"] <= min(plotted),
                f"{item['id']}: axis minimum would clip the data")
        native.value_axis.minimum_scale = axis["minimum"]
    if "maximum" in axis:
        require(numbers([axis["maximum"]]) and axis["maximum"] >= max(plotted)
                and (native.value_axis.minimum_scale is None or axis["maximum"] > native.value_axis.minimum_scale),
                f"{item['id']}: axis maximum would clip the data")
        native.value_axis.maximum_scale = axis["maximum"]
    if "major_unit" in axis:
        require(numbers([axis["major_unit"]]) and axis["major_unit"] > 0,
                f"{item['id']}: axis major unit must be positive")
        native.value_axis.major_unit = axis["major_unit"]
    if item.get("data_labels"):
        native.plots[0].has_data_labels = True
        native.plots[0].data_labels.show_value = True
        if "number_format" in item:
            native.plots[0].data_labels.number_format = format_code
            native.plots[0].data_labels.number_format_is_linked = False
        if item["chart_type"] in {"column", "bar"}:
            placement = {"outside_end": XL_LABEL_POSITION.OUTSIDE_END, "inside_end": XL_LABEL_POSITION.INSIDE_END}
            position = item.get("label_position", "outside_end")
            require(position in placement, f"{item['id']}: invalid data label position")
            native.plots[0].data_labels.position = placement[position]
        if "label_color" in item:
            require(re.fullmatch(r"[0-9A-Fa-f]{6}", item["label_color"]), "Expected a six-digit RGB label color")
            native.plots[0].data_labels.font.color.rgb = RGBColor.from_string(item["label_color"])
    return frame


def add_element(slide, item, prs, plan_path, sources, warnings):
    key = item["id"]
    source_ids = refs(item, sources, key)
    bounds = placement(slide, item, prs)
    meta = {"id": key, "kind": item["kind"], "evidence": source_ids}
    if item["kind"] == "image":
        path = (plan_path.parent/item["file"]).resolve()
        with Image.open(path) as picture:
            iw, ih = picture.size
        x, y, w, h = bounds
        scale = min(w/iw, h/ih)
        px, py = int(iw*scale), int(ih*scale)
        shape = slide.shapes.add_picture(str(path), x+(w-px)//2, y+(h-py)//2, width=px, height=py)
        meta.update({"file": str(path), "sha256": digest(path), "image_px": [iw, ih],
                     "caption": item.get("caption"), "figure": item.get("figure")})
    elif item["kind"] == "chart":
        shape = chart(slide, bounds, item, sources)
        meta.update({k: item[k] for k in ("chart_type", "categories", "series", "units")})
        meta["number_format"] = item.get("number_format")
        meta["axis"] = item.get("axis")
    elif item["kind"] == "table":
        rows = item["rows"]
        require(rows and rows[0] and all(len(row) == len(rows[0]) for row in rows), f"{key}: ragged table")
        shape = slide.shapes.add_table(len(rows), len(rows[0]), *bounds)
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                shape.table.cell(i, j).text = str(val)
        meta["rows"] = rows
    elif item["kind"] == "text":
        shape = slide.shapes.add_textbox(*bounds)
        write_paragraphs(shape, [{"text": item["text"], "font_pt": item.get("font_pt", 18)}],
                         warnings, key)
        meta["text"] = item["text"]
    else:
        raise ValueError(f"{key}: unsupported element kind {item['kind']}")
    shape.name = key
    return {**meta, "shape_id": shape.shape_id, "box_inches": geometry(shape)}


def place_notes(slide, item, sources, used):
    notes = item["notes"]
    if isinstance(notes, str):
        notes = {"guide": notes}
    require(isinstance(notes.get("guide"), str) and notes["guide"].strip(), "Provide a speaker guide")
    frame = slide.notes_slide.notes_text_frame
    require(frame is not None, "This template has no native notes text placeholder")
    extra = [notes[k].strip() for k in ("transition", "questions") if notes.get(k)]
    locator = [f"{sources[key]['file']} · {sources[key]['locator']}" for key in used]
    frame.text = "\n\n".join([notes["guide"].strip(), *extra, "Evidence\n"+"\n".join(locator)])
    return notes


def write_slide(prs, slide, item, sources, plan_path, warnings, may_rewrite_title):
    key = item["id"]
    evidence = refs(item, sources, key)
    used = list(evidence)
    title = item.get("title")
    if title:
        require(may_rewrite_title, f"{key}: use a targeted text edit to change an existing slide title")
        title_shape = slot(slide, item["title_placeholder"]) if "title_placeholder" in item else slide.shapes.title
        require(title_shape is not None, f"{key}: actual layout lacks a title placeholder")
        write_paragraphs(title_shape, [{"text": title}], warnings, key+" title", 30)
    filled = {title_shape.placeholder_format.idx} if title else set()
    authored = []
    for field in item.get("placeholders", []):
        idx = field["idx"]
        require(idx not in filled, f"{key}: repeated placeholder {idx}")
        require(may_rewrite_title or field.get("replace_existing") is True,
                f"{key}: explicitly authorize replacement of existing placeholder {idx} in the plan")
        shape = slot(slide, idx)
        for row in field["paragraphs"]:
            used.extend(refs(row, sources, f"{key} placeholder {idx}"))
        write_paragraphs(shape, field["paragraphs"], warnings, key+f" placeholder {idx}")
        filled.add(idx)
        authored.append({**field, "shape_id": shape.shape_id})
    edits = []
    for edit in item.get("edits", []):
        used.extend(refs(edit, sources, f"{key} edited shape"))
        edits.append({**replacement(slide, edit), "evidence": edit.get("evidence", [])})
    elements = []
    for element in indexed(item.get("elements", []), "elements").values():
        if "placeholder" in element:
            idx = element["placeholder"]
            require(idx not in filled, f"{key}: repeated placeholder {idx}")
            filled.add(idx)
        placed = add_element(slide, element, prs, plan_path, sources, warnings)
        if element["kind"] == "chart":
            for series in element["series"]:
                used.extend(series.get("evidence", []))
        used.extend(placed["evidence"])
        elements.append(placed)
    used = list(dict.fromkeys(used))
    notes = place_notes(slide, item, sources, used) if "notes" in item else None
    if may_rewrite_title:
        require(notes is not None, f"{key}: generated slide needs speaker notes")
    outlined = read_slide(slide)
    return {"id": key, "slide_id": slide.slide_id, "slide_part": outlined["slide_part"],
            "layout": outlined["layout"], "layout_part": outlined["layout_part"], "role": item.get("role"),
            "claim": item.get("claim", title), "title": slide.shapes.title.text if slide.shapes.title else title,
            "seconds": item.get("seconds"), "evidence": used, "notes": notes, "placeholders": authored,
            "elements": elements, "edits": edits, "uncertainty": item.get("uncertainty")}


def compose(plan, plan_path, target):
    mode = plan.get("mode", "new")
    require(mode in {"new", "edit"}, "Expected new or edit mode")
    template = (plan_path.parent/plan["template"]).resolve() if "template" in plan else None
    base = (plan_path.parent/plan["starting_deck"]).resolve() if mode == "edit" else template
    require(base is None or base != target.resolve(), "Save to a separate file")
    require(mode != "edit" or base.suffix.lower() == ".pptx", "Edit mode needs the original PPTX")
    require(template is None or template != target.resolve(), "Keep the template source intact")
    template_parts = package_parts(base, TEMPLATE_PART) if base else {}
    if mode == "edit" and template and base != template:
        expected = package_parts(template, TEMPLATE_PART)
        require(expected and all(template_parts.get(name) == checksum for name, checksum in expected.items()),
                "The starting deck does not contain the supplied master/layout/theme unchanged; apply the template natively first")
    prs = load_powerpoint(base)
    original_slides = {i+1: slide for i, slide in enumerate(prs.slides)}
    if mode == "new":
        discard_template_slides(prs)
    sources = indexed(plan["sources"], "sources")
    require(sources, "At least one precise source is required")
    for key, source in sources.items():
        for field in ("file", "locator"):
            require(isinstance(source.get(field), str) and source[field].strip(),
                    f"{key}: missing source {field}")
    items = indexed(plan["slides"], "slides")
    require(items, "No slides in the plan")
    warnings, report, updated, times = [], [], set(), []
    for item in items.values():
        position = item.get("slide")
        creating = position is None
        if creating:
            slide = prs.slides.add_slide(maybe_layout(prs, item.get("layout")))
            position = len(prs.slides)
        else:
            require(mode == "edit" and type(position) is int and position in original_slides and position not in updated,
                    f"{item['id']}: starting slide number is unavailable or repeated")
            slide = original_slides[position]
            if "layout" in item:
                expected = maybe_layout(prs, item["layout"])
                require(slide.slide_layout.part is expected.part, f"{item['id']}: starting slide layout differs")
        updated.add(position)
        if "seconds" in item:
            require(numbers([item["seconds"]]) and item["seconds"] > 0, f"{item['id']}: invalid timing")
            times.append(item["seconds"])
        record = write_slide(prs, slide, item, sources, plan_path, warnings, creating)
        report.append({"page": position, **record})
    if "slide_count" in plan:
        require(len(prs.slides) == plan["slide_count"], "Output does not match the required slide count")
    if "max_slides" in plan:
        require(len(prs.slides) <= plan["max_slides"], "Slide limit exceeded")
    if "max_seconds" in plan:
        require(sum(times) <= plan["max_seconds"], "Speaker timing exceeds the allowed duration")
        if len(times) != len(prs.slides):
            warnings.append("Timing is incomplete for one or more slides")
    target.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(target))
    preserved = package_parts(target, TEMPLATE_PART)
    require(all(preserved.get(p) == h for p, h in template_parts.items()),
            "A supplied master, layout or theme part changed during save")
    reopened = Presentation(str(target))
    require(len(reopened.slides) == len(prs.slides), "Deck round-trip changed the page count")
    untouched = []
    if mode == "edit":
        slide_parts = re.compile(r"ppt/slides/slide\d+\.xml\Z")
        before, after = package_parts(base, slide_parts), package_parts(target, slide_parts)
        for i, slide in original_slides.items():
            if i in updated:
                continue
            name = str(slide.part.partname).lstrip("/")
            require(before.get(name) == after.get(name), f"Untargeted slide {i} changed during editing")
            untouched.append(i)
    return {"generator": f"deck.py {VERSION}", "input_id": plan.get("input_id"), "mode": mode,
            "audience": plan.get("audience"), "template": str(template) if template else None,
            "template_or_starting_source": str(base) if base else None, "input_sha256": digest(base) if base else None,
            "verified_template_xml_parts": len(template_parts), "unchanged_original_slide_numbers": untouched,
            "pptx": str(target), "pptx_sha256": digest(target), "slides_total": len(prs.slides),
            "slide_inches": [inches(prs.slide_width), inches(prs.slide_height)], "timed_slides": len(times),
            "planned_seconds": sum(times), "max_seconds": plan.get("max_seconds"),
            "timing_complete": len(times) == len(prs.slides),
            "sources": list(sources.values()), "slide_map": sorted(report, key=lambda row: row["page"]),
            "warnings": warnings}


def protect_inputs(plan, plan_path, outputs):
    referenced = [plan[key] for key in ("template", "starting_deck") if key in plan]
    referenced.extend(e["file"] for slide in plan.get("slides", [])
                      for e in slide.get("elements", []) if e.get("kind") == "image")
    referenced.extend(source["file"] for source in plan.get("sources", [])
                      if isinstance(source.get("file"), str) and "://" not in source["file"])
    for file in referenced:
        try:
            source = (plan_path.parent/file).resolve()
        except (OSError, ValueError):
            continue  # Evidence locators can be citations rather than filesystem paths.
        for output in outputs:
            alias = source.exists() and output.exists() and source.samefile(output)
            require(source != output.resolve() and not alias,
                    f"Output would overwrite a source file: {source}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    audit = sub.add_parser("inspect")
    audit.add_argument("input", type=Path)
    build = sub.add_parser("build")
    build.add_argument("input", type=Path)
    build.add_argument("pptx", type=Path)
    for command in (audit, build):
        command.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    paths = [args.input, args.report] + ([args.pptx] if args.command == "build" else [])
    if len({path.resolve() for path in paths}) != len(paths):
        parser.error("Use separate input, report and output paths")
    try:
        if args.command == "inspect":
            result = inspect(args.input)
        else:
            require(args.pptx.suffix.lower() == ".pptx", "The output extension must be .pptx")
            plan = json.loads(args.input.read_text(encoding="utf-8-sig"))
            protect_inputs(plan, args.input, [args.pptx, args.report])
            result = compose(plan, args.input, args.pptx)
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
        for warning in result.get("warnings", []):
            print(f"warning: {warning}", file=sys.stderr)
    except (ValueError, KeyError, TypeError, IndexError, AttributeError, OSError, etree.Error) as error:
        parser.exit(1, f"deck: {error}\n")


if __name__ == "__main__":
    main()
