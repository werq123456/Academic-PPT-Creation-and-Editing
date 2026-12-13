#!/usr/bin/env python3
"""Precision OOXML Revision Engine for Native Academic PPTX Decks.

Performs scoped, byte-identical zip-level edits to native PPTX objects (text runs,
table cells, speaker notes, and native chart cache + embedded XLSX workbook cells),
with optional atomic source-table binding (CSV/TSV before/after snapshots) and
post-save reopen verification. Every untouched package part remains byte-identical.
"""

from __future__ import annotations

import argparse
from copy import copy
import csv
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from io import BytesIO, StringIO
import json
from pathlib import Path
import posixpath
import re
import sys
import tempfile
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
CONTENT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
POTX = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
SLIDE_PART = re.compile(r"ppt/slides/[^/]+\.xml\Z")
CHART_PART = re.compile(r"ppt/charts/[^/]+\.xml\Z")
RANGE = re.compile(r"(.+)!\$?([A-Z]+)\$?([1-9][0-9]*)(?::\$?([A-Z]+)\$?([1-9][0-9]*))?\Z")
NUMERIC_CELL = re.compile(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\Z", flags=re.ASCII)


def need(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def xml(data: bytes):
    return etree.fromstring(data, parser=etree.XMLParser(no_network=True, resolve_entities=False))


def nodes(element, expression: str, **variables):
    return element.xpath(expression, namespaces=NS, **variables)


def one(items, label: str):
    need(len(items) == 1, f"{label}: expected one match, found {len(items)}")
    return items[0]


def attr(ns: str, name: str) -> str:
    return f"{{{NS[ns]}}}{name}"


def sha(path: Path) -> str:
    return sha256(path.read_bytes()).hexdigest()


def inches(value) -> float | None:
    return round(value / 914400, 4) if value is not None else None


def load_powerpoint(path: Path) -> Presentation:
    need(path.suffix.lower() in {".pptx", ".potx"}, "Input must be .pptx or .potx")
    if path.suffix.lower() == ".pptx":
        return Presentation(str(path))
    buf = BytesIO()
    with ZipFile(path) as src, ZipFile(buf, "w") as dst:
        ct = etree.fromstring(src.read("[Content_Types].xml"))
        for ov in ct.findall(f"{CONTENT_NS}Override"):
            if ov.get("ContentType") == POTX:
                ov.set("ContentType", PPTX)
        for name in src.namelist():
            dst.writestr(name, etree.tostring(ct) if name == "[Content_Types].xml" else src.read(name))
    buf.seek(0)
    return Presentation(buf)


def all_shapes(shapes):
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from all_shapes(shape.shapes)


def inspect_shape(shape) -> dict:
    entry = {
        "shape_id": shape.shape_id,
        "name": shape.name,
        "kind": str(shape.shape_type),
        "placeholder_idx": shape.placeholder_format.idx if shape.is_placeholder else None,
        "box_inches": [inches(getattr(shape, k, None)) for k in ("left", "top", "width", "height")],
        "text": shape.text if shape.has_text_frame else None,
    }
    if shape.has_table:
        tbl = shape.table
        entry["table_cells"] = [
            [tbl.cell(r, c).text for c in range(len(tbl.columns))]
            for r in range(len(tbl.rows))
        ]
    if shape.has_chart:
        native = shape.chart
        try:
            cats = []
            if native.plots and hasattr(native.plots[0], "categories"):
                cats = [v.label for v in native.plots[0].categories]
            entry["chart_categories"] = cats
            series_list = []
            for s_idx, item in enumerate(native.series, start=1):
                vals = list(item.values)
                pts = []
                for p_idx, val in enumerate(vals, start=1):
                    pts.append({
                        "point": p_idx,
                        "category": cats[p_idx - 1] if p_idx - 1 < len(cats) else None,
                        "value": val,
                    })
                series_list.append({"series": s_idx, "name": item.name, "values": vals, "points": pts})
            entry["chart_series"] = series_list
        except (AttributeError, ValueError, NotImplementedError) as err:
            entry["chart_inspection_warning"] = str(err)
    return entry


def inspect_deck(path: Path) -> dict:
    prs = load_powerpoint(path)
    layouts = []
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            layouts.append({
                "master": mi,
                "index": li,
                "name": layout.name,
                "part": str(layout.part.partname).lstrip("/"),
                "placeholders": [
                    {
                        "idx": p.placeholder_format.idx,
                        "type": str(p.placeholder_format.type),
                        "name": p.name,
                        "box_inches": [inches(getattr(p, k, None)) for k in ("left", "top", "width", "height")],
                    }
                    for p in layout.placeholders
                ],
            })
    slides = []
    for idx, slide in enumerate(prs.slides, start=1):
        note_frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        slides.append({
            "slide": idx,
            "slide_id": slide.slide_id,
            "slide_part": str(slide.part.partname).lstrip("/"),
            "layout": slide.slide_layout.name,
            "layout_part": str(slide.slide_layout.part.partname).lstrip("/"),
            "notes": note_frame.text if note_frame is not None else None,
            "shapes": [inspect_shape(sh) for sh in all_shapes(slide.shapes)],
        })
    return {
        "input": str(path),
        "sha256": sha(path),
        "slide_inches": [inches(prs.slide_width), inches(prs.slide_height)],
        "slide_count": len(slides),
        "layouts": layouts,
        "slides": slides,
    }


def rel_path(part: str) -> str:
    directory, filename = posixpath.split(part)
    return posixpath.join(directory, "_rels", filename + ".rels")


def target_name(part: str, reference) -> str:
    need(reference.get("TargetMode") != "External", "External Office relationships cannot be edited in place")
    target = reference.get("Target")
    need(bool(target), f"Empty relationship target in {part}")
    normalized = posixpath.normpath(posixpath.join(posixpath.dirname(part), target)).lstrip("/")
    need(normalized != ".." and not normalized.startswith("../"), "Invalid Office package relationship")
    return normalized


class Package:
    def __init__(self, source: ZipFile):
        self.source = source
        names = source.namelist()
        self.name_set = set(names)
        need(len(self.name_set) == len(names), "ZIP contains duplicate part names")
        self.loaded: dict[str, etree._Element] = {}
        self.dirty: set[str] = set()

    def part(self, name: str):
        if name not in self.loaded:
            self.loaded[name] = xml(self.source.read(name))
        return self.loaded[name]

    def related(self, part: str, rid: str | None = None, kind: str | None = None) -> str:
        rels = nodes(self.part(rel_path(part)), "./rel:Relationship")
        match = [
            rel for rel in rels
            if (rid is None or rel.get("Id") == rid)
            and (kind is None or rel.get("Type", "").endswith("/" + kind))
        ]
        return target_name(part, one(match, f"{part} relationship ({rid or kind})"))

    def incoming(self, parts: list[str], kind: str, target: str) -> list[str]:
        matches = []
        for part in parts:
            relationships = rel_path(part)
            if relationships not in self.name_set:
                continue
            for rel in nodes(self.part(relationships), "./rel:Relationship"):
                if rel.get("Type", "").endswith("/" + kind) and rel.get("TargetMode") != "External":
                    if target_name(part, rel) == target:
                        matches.append(part)
        return matches

    def slides(self) -> list[str]:
        name = "ppt/presentation.xml"
        return [
            self.related(name, entry.get(attr("r", "id")), "slide")
            for entry in nodes(self.part(name), "./p:sldIdLst/p:sldId")
        ]

    def write(self, destination: Path, blobs: dict[str, bytes]) -> list[str]:
        changed = {
            key: etree.tostring(self.loaded[key], encoding="UTF-8", xml_declaration=True, standalone=True)
            for key in self.dirty
        }
        changed.update(blobs)
        with ZipFile(destination, "w") as out:
            for member in self.source.infolist():
                out.writestr(
                    copy(member),
                    changed[member.filename] if member.filename in changed else self.source.read(member.filename),
                )
        with ZipFile(destination) as output:
            need(output.testzip() is None and set(output.namelist()) == self.name_set, "PPTX package verification failed")
            delta = {name for name in self.name_set if output.read(name) != self.source.read(name)}
            need(delta == set(changed), f"Unexpected part scope: {sorted(delta)}")
        return sorted(delta)


def select_shape(root, shape_id):
    key = str(shape_id)
    candidates = nodes(
        root,
        ".//*[p:nvSpPr/p:cNvPr[@id=$key] or p:nvGraphicFramePr/p:cNvPr[@id=$key] "
        "or p:nvPicPr/p:cNvPr[@id=$key] or p:nvCxnSpPr/p:cNvPr[@id=$key]]",
        key=key,
    )
    return one(candidates, f"Native shape id {shape_id}")


def paragraphs_for(shape, operation: dict):
    if "cell" not in operation:
        return nodes(shape, "./p:txBody/a:p")
    row, col = operation["cell"]
    need(type(row) is int and type(col) is int and row > 0 and col > 0, "Table cell indices are 1-based integers")
    return nodes(shape, ".//a:tbl/a:tr[$row]/a:tc[$col]/a:txBody/a:p", row=row, col=col)


def run_groups(paragraph):
    found = []
    for child in paragraph:
        if child.tag != attr("a", "r"):
            if found:
                yield found
                found = []
            continue
        found.extend(nodes(child, "./a:t"))
    if found:
        yield found


def match_runs(paragraphs, value: str, match_mode: str = "substring"):
    """Find exactly one unambiguous match across run groups.

    match_mode:
      - 'exact': full run-group text must equal value
      - 'substring': exact substring match inside a run group
      - 'auto': try exact match first; if 0 exact matches, require exactly 1 substring match
    """
    exact_matches = []
    sub_matches = []
    for paragraph in paragraphs:
        for group in run_groups(paragraph):
            text = "".join(run.text or "" for run in group)
            if text == value:
                exact_matches.append((group, 0, len(text)))
            for m in re.finditer(f"(?={re.escape(value)})", text):
                sub_matches.append((group, m.start(), m.start() + len(value)))
    if match_mode == "exact":
        return one(exact_matches, f"Editable full text segment {value!r}"), "exact"
    if match_mode == "substring":
        return one(sub_matches, f"Editable text {value!r}"), "substring"
    if len(exact_matches) == 1:
        return exact_matches[0], "exact"
    return one(sub_matches, f"Editable text {value!r}"), "substring"


def change_text(paragraphs, old: str, new: str, match_mode: str = "substring"):
    need(isinstance(old, str) and bool(old) and isinstance(new, str) and old != new,
         "Text edits need a nonempty old string and a distinct replacement")
    need(all(ch not in old + new for ch in "\n\r"), "Target individual paragraphs when an edit spans line breaks")
    (runs, start, stop), used_mode = match_runs(paragraphs, old, match_mode)
    position = 0
    changed_count = 0
    inserted = False
    for node in runs:
        value = node.text or ""
        end = position + len(value)
        if end > start and position < stop:
            lo, hi = max(0, start - position), min(len(value), stop - position)
            node.text = value[:lo] + (new if not inserted else "") + value[hi:]
            inserted = True
            changed_count += 1
        position = end
    need(inserted, "No native run was changed")
    return changed_count, used_mode


def as_decimal(value) -> Decimal:
    need(isinstance(value, (int, float, str)) and not isinstance(value, bool), "Chart value must be numeric")
    try:
        answer = Decimal(str(value))
    except InvalidOperation as err:
        raise ValueError(f"Chart value {value!r} must be a valid decimal") from err
    need(answer.is_finite(), "Chart value must be finite")
    return answer


def col_no(text: str) -> int:
    column = 0
    for symbol in text:
        column = 26 * column + ord(symbol) - ord("A") + 1
    return column


def col_id(value: int) -> str:
    result = ""
    while value:
        value, remainder = divmod(value - 1, 26)
        result = chr(65 + remainder) + result
    return result


def linked_cell(formula: str, zero_based: int) -> tuple[str, str]:
    match = RANGE.fullmatch(formula)
    need(match is not None, f"Chart workbook formula must name a simple sheet and 1D range: {formula!r}")
    sheet, c1, r1, c2, r2 = match.groups()
    sheet = sheet[1:-1].replace("''", "'") if sheet.startswith("'") and sheet.endswith("'") else sheet
    need("[" not in sheet, "External workbook formulas require a native editor")
    x1, x2 = col_no(c1), col_no(c2 or c1)
    y1, y2 = int(r1), int(r2 or r1)
    need(x2 >= x1 and y2 >= y1 and (x1 == x2 or y1 == y2), "Chart formula range must be one-dimensional")
    limit = max(x2 - x1, y2 - y1)
    need(0 <= zero_based <= limit, "Chart point is outside the embedded workbook range")
    x = x1 + zero_based if x1 != x2 else x1
    y = y1 + zero_based if y1 != y2 else y1
    return sheet, f"{col_id(x)}{y}"


def workbook_numeric_cell(root, address: str):
    cell = one(nodes(root, ".//s:sheetData/s:row/s:c[@r=$address]", address=address), f"Workbook cell {address}")
    need(cell.get("t", "n") == "n" and not nodes(cell, "./s:f"), f"Workbook {address} is a formula or nonnumeric cell")
    return one(nodes(cell, "./s:v"), f"Workbook value {address}")


def edit_workbook(original: bytes, sheet: str, address: str, old: Decimal, new_text: str) -> tuple[bytes, str]:
    result = BytesIO()
    with ZipFile(BytesIO(original)) as archive, ZipFile(result, "w") as out:
        workbook = Package(archive)
        book = "xl/workbook.xml"
        entry = one(
            nodes(workbook.part(book), "./s:sheets/s:sheet[@name=$sheet]", sheet=sheet),
            f"Embedded worksheet {sheet!r}",
        )
        part = workbook.related(book, entry.get(attr("r", "id")), "worksheet")
        root = workbook.part(part)
        value = workbook_numeric_cell(root, address)
        need(as_decimal(value.text) == old, f"Embedded worksheet {sheet}!{address} has {value.text!r}, expected {old}")
        value.text = new_text
        for member in archive.infolist():
            body = (
                etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                if member.filename == part
                else archive.read(member.filename)
            )
            out.writestr(copy(member), body)
    return result.getvalue(), part


def norm_ws(s: str | None) -> str:
    return " ".join((s or "").split())


def chart_point(root, series_number: int, point_number: int, category: str | None = None):
    series = nodes(root, "./c:chart/c:plotArea/*/c:ser")
    need(
        type(series_number) is int and 1 <= series_number <= len(series)
        and type(point_number) is int and point_number > 0,
        f"Invalid 1-based chart series ({series_number}) or point ({point_number})",
    )
    selected = series[series_number - 1]
    values = one(nodes(selected, "./c:val/c:numRef | ./c:yVal/c:numRef"), "Editable cached value range")
    i = str(point_number - 1)
    matched_cat = None
    if category is not None:
        known = nodes(
            selected,
            "./c:cat/c:strRef/c:strCache/c:pt[@idx=$i]/c:v | "
            "./c:cat/c:strLit/c:pt[@idx=$i]/c:v | ./c:cat/c:numRef/c:numCache/c:pt[@idx=$i]/c:v | "
            "./c:cat/c:numLit/c:pt[@idx=$i]/c:v | ./c:xVal/c:numRef/c:numCache/c:pt[@idx=$i]/c:v",
            i=i,
        )
        label = one(known, "Chart category at the selected point").text or ""
        need(
            label == category or norm_ws(label) == norm_ws(category),
            f"Chart category is {label!r}, expected {category!r}",
        )
        matched_cat = label
    cache = one(nodes(values, "./c:numCache/c:pt[@idx=$i]/c:v", i=i), "Native chart cache value")
    return selected, values, cache, matched_cat


def change_chart(package: Package, slide_part: str, selected, op: dict, revisions: dict[str, bytes]) -> dict:
    chart_rel = one(nodes(selected, ".//c:chart"), "Chart reference").get(attr("r", "id"))
    chart_part = package.related(slide_part, chart_rel, "chart")
    owners = package.incoming([n for n in package.name_set if SLIDE_PART.fullmatch(n)], "chart", chart_part)
    need(owners == [slide_part], "The chart is shared across slides; decouple before in-place editing")
    root = package.part(chart_part)
    series_number, point_number = op["series"], op["point"]
    selected_series, values, cache, matched_cat = chart_point(root, series_number, point_number, op.get("category"))
    formula = one(nodes(values, "./c:f"), "Native chart workbook formula").text
    old, new = as_decimal(op["before"]), as_decimal(op["after"])
    need(old != new and as_decimal(cache.text) == old,
         f"Chart cache value {cache.text!r} disagrees with expected {op['before']!r} or is a no-op")
    axis_ids = set(nodes(selected_series.getparent(), "./c:axId/@val"))
    value_axes = [
        node for node in nodes(root, "./c:chart/c:plotArea/c:valAx")
        if any(key in axis_ids for key in nodes(node, "./c:axId/@val"))
    ]
    if len(value_axes) == 1:
        limits = value_axes[0]
        low = nodes(limits, "./c:scaling/c:min/@val")
        high = nodes(limits, "./c:scaling/c:max/@val")
        need(
            (not low or new >= as_decimal(low[0])) and (not high or new <= as_decimal(high[0])),
            f"Corrected value {new} falls outside fixed axis [{low or 'auto'}, {high or 'auto'}]; rebuild or adjust axis",
        )
    new_text = str(op["after"])
    sheet, cell = linked_cell(formula, point_number - 1)
    workbook_ref = one(nodes(root, "./c:externalData"), "Embedded chart data relationship")
    workbook = package.related(chart_part, workbook_ref.get(attr("r", "id")), "package")
    own = package.incoming([n for n in package.name_set if CHART_PART.fullmatch(n)], "package", workbook)
    need(own == [chart_part], "Chart workbook is shared; make a private copy before editing")
    original = revisions[workbook] if workbook in revisions else package.source.read(workbook)
    revisions[workbook], workbook_page = edit_workbook(original, sheet, cell, old, new_text)
    cache.text = new_text
    package.dirty.add(chart_part)
    res = {
        "parts": [chart_part, workbook],
        "series": series_number,
        "point": point_number,
        "sheet": sheet,
        "cell": cell,
        "worksheet_part": workbook_page,
        "before": str(op["before"]),
        "after": new_text,
    }
    if matched_cat is not None:
        res["matched_category"] = matched_cat
    return res


def source_cell(path: Path, key_column: str, key: str, column: str, outputs: list[Path]) -> dict:
    need(path.suffix.lower() in {".csv", ".tsv"}, f"{path.name}: supply a UTF-8 CSV or TSV source table")
    for out in outputs:
        need(
            path != out.resolve() and not (out.exists() and path.exists() and path.samefile(out)),
            f"Output would overwrite source table {path}",
        )
    raw = path.read_bytes()
    table = csv.DictReader(
        StringIO(raw.decode("utf-8-sig"), newline=""),
        delimiter="\t" if path.suffix.lower() == ".tsv" else ",",
    )
    headers = table.fieldnames or []
    need(
        len(headers) == len(set(headers)) and key_column in headers and column in headers,
        f"{path.name}: expected unique headers including {key_column!r} and {column!r}",
    )
    row = one([line for line in table if line[key_column] == key], f"{path.name}, key {key_column}={key!r}")
    value = (row[column] or "").strip()
    need(bool(NUMERIC_CELL.fullmatch(value)), f"{path.name}, {key_column}={key!r}, {column}: expected numeric cell, got {value!r}")
    as_decimal(value)
    return {"file": str(path), "sha256": sha256(raw).hexdigest(), "value": value}


def revision_operations(specification: dict, directory: Path, outputs: list[Path]):
    direct = specification.get("operations", [])
    updates = specification.get("source_updates", [])
    need(isinstance(direct, list) and isinstance(updates, list), "operations and source_updates must be arrays")
    plan: list[tuple[dict, int | None]] = [(op, None) for op in direct]
    sources: list[dict] = []

    for number, item in enumerate(updates, start=1):
        targets = item.get("targets")
        need(isinstance(targets, list) and bool(targets), f"Source update {number}: provide at least one PowerPoint target")
        if "before_table" in item and "after_table" in item:
            selector = [item[name] for name in ("key_column", "key", "value_column")]
            need(all(isinstance(v, str) and v.strip() for v in selector), f"Source update {number}: invalid table selector")
            before_info, after_info = (
                source_cell((directory / item[name]).resolve(), *selector, outputs)
                for name in ("before_table", "after_table")
            )
            old, new = before_info["value"], after_info["value"]
            need(as_decimal(old) != as_decimal(new), f"Source update {number}: before and after source cells are equal ({old})")
            key_column, key, column = selector
            locator = item.get("source_locator", f"{Path(after_info['file']).name}, {key_column}={key}, column {column}")
            source_entry = {
                "number": number,
                "mode": "table_diff",
                "key_column": key_column,
                "key": key,
                "value_column": column,
                "source_locator": locator,
                "before": before_info,
                "after": after_info,
                "target_count": len(targets),
            }
            default_cat = key
        else:
            need("before_value" in item and "after_value" in item and item.get("source_locator"),
                 f"Source update {number}: supply (before_table + after_table + selectors) OR (before_value + after_value + source_locator)")
            old, new = str(item["before_value"]).strip(), str(item["after_value"]).strip()
            need(as_decimal(old) != as_decimal(new), f"Source update {number}: before_value and after_value are equal")
            locator = str(item["source_locator"]).strip()
            default_cat = item.get("category") or item.get("key")
            source_entry = {
                "number": number,
                "mode": "verified_value",
                "source_locator": locator,
                "before_value": old,
                "after_value": new,
                "target_count": len(targets),
            }

        for target in targets:
            need(not (set(target) & {"before", "after", "source_locator"}),
                 "Source-linked targets derive before, after, and source_locator from the source_updates entry")
            op = {**target, "source_locator": locator}
            if op["op"] == "chart_value":
                op.update(before=old, after=new, category=target.get("category", default_cat))
                need(isinstance(op["category"], str) and bool(op["category"]), "Specify chart category for chart_value target")
            else:
                need(op["op"] in {"text", "table_text", "notes_text"}, f"Unsupported source-linked target op {op['op']!r}")
                template = op.pop("text_template")
                need(isinstance(template, str) and template.count("{value}") == 1,
                     "Source-linked text target needs text_template with exactly one {value} placeholder")
                op.update(before=template.replace("{value}", old), after=template.replace("{value}", new))
                op.setdefault("match_mode", "auto")
            plan.append((op, number))
        sources.append(source_entry)

    need(bool(plan), "Revision plan must contain at least one entry in operations or source_updates")
    return plan, sources


def notes_paragraphs(package: Package, slide_part: str):
    part = package.related(slide_part, kind="notesSlide")
    body = one(nodes(package.part(part), ".//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='body']]"), "Editable notes body")
    return part, paragraphs_for(body, {})


def append_note_source(paragraphs, text: str) -> None:
    if any("".join(run.text or "" for run in group) == text for p in paragraphs for group in run_groups(p)):
        return
    paragraph = etree.SubElement(paragraphs[-1].getparent(), attr("a", "p"))
    run = etree.SubElement(paragraph, attr("a", "r"))
    etree.SubElement(run, attr("a", "t")).text = text


def verify_bound_edits(path: Path, slides: list[str], plan: list[tuple[dict, int | None]], reports: list[dict]) -> None:
    with ZipFile(path) as archive:
        package = Package(archive)
        for (op, source_number), record in zip(plan, reports):
            if source_number is None:
                continue
            slide = slides[op["slide"] - 1]
            if op["op"] == "chart_value":
                chart, workbook = record["parts"]
                _, _, cache, _ = chart_point(package.part(chart), op["series"], op["point"], op["category"])
                with ZipFile(BytesIO(archive.read(workbook))) as sheet:
                    val = workbook_numeric_cell(xml(sheet.read(record["worksheet_part"])), record["cell"])
                need(
                    as_decimal(cache.text) == as_decimal(val.text) == as_decimal(op["after"]),
                    "Reopened chart cache and embedded workbook disagree with revised source value",
                )
            else:
                used_mode = record.get("match_mode", "exact")
                if op["op"] == "notes_text":
                    _, paragraphs = notes_paragraphs(package, slide)
                    match_runs(paragraphs, record["note_source"], match_mode="exact")
                else:
                    paragraphs = paragraphs_for(select_shape(package.part(slide), op["shape_id"]), op)
                match_runs(paragraphs, op["after"], match_mode=used_mode)
            record["verified_after_reopen"] = True


def build_revision(source: Path, specification: dict, destination: Path,
                   plan_directory: Path | None = None, report_path: Path | None = None) -> dict:
    outputs = [destination] + ([report_path] if report_path else [])
    plan, source_updates = revision_operations(specification, plan_directory or Path.cwd(), outputs)
    baseline_hash = sha(source)
    if "source_sha256" in specification:
        need(specification["source_sha256"] == baseline_hash,
             f"Starting deck SHA-256 ({baseline_hash[:12]}...) does not match stated source_sha256")
    destination.parent.mkdir(parents=True, exist_ok=True)
    reports: list[dict] = []
    binary: dict[str, bytes] = {}
    with ZipFile(source) as archive, tempfile.TemporaryDirectory(dir=destination.parent) as folder:
        package = Package(archive)
        slides = package.slides()
        for order, (op, source_number) in enumerate(plan, start=1):
            index = op["slide"]
            need(type(index) is int and 1 <= index <= len(slides), f"Slide number {index} out of range 1..{len(slides)}")
            locator = op["source_locator"]
            need(isinstance(locator, str) and bool(locator.strip()), f"Operation {order} needs a non-empty source_locator")
            slide_part = slides[index - 1]
            action = op["op"]
            record: dict = {"op": action, "slide": index, "source_locator": locator}
            if source_number is not None:
                record["source_update"] = source_number
            if action in {"text", "table_text", "chart_value"}:
                root = package.part(slide_part)
                shape = select_shape(root, op["shape_id"])
                record["shape_id"] = op["shape_id"]
                if action == "chart_value":
                    record.update(change_chart(package, slide_part, shape, op, binary))
                    if "category" in op:
                        record["category"] = op["category"]
                else:
                    need(("cell" in op) == (action == "table_text"), "Only table_text uses a [row, col] cell selector")
                    mode = op.get("match_mode", "auto" if source_number is not None else "substring")
                    count, used_mode = change_text(paragraphs_for(shape, op), op["before"], op["after"], match_mode=mode)
                    package.dirty.add(slide_part)
                    record.update(
                        parts=[slide_part],
                        before=op["before"],
                        after=op["after"],
                        changed_runs=count,
                        match_mode=used_mode,
                    )
                    if "cell" in op:
                        record["cell"] = op["cell"]
            elif action == "notes_text":
                notes_part, paragraphs = notes_paragraphs(package, slide_part)
                mode = op.get("match_mode", "auto" if source_number is not None else "substring")
                count, used_mode = change_text(paragraphs, op["before"], op["after"], match_mode=mode)
                package.dirty.add(notes_part)
                record.update(
                    parts=[notes_part],
                    before=op["before"],
                    after=op["after"],
                    changed_runs=count,
                    match_mode=used_mode,
                )
                if source_number is not None:
                    record["note_source"] = f"Revised value source: {locator}"
                    append_note_source(paragraphs, record["note_source"])
            else:
                raise ValueError(f"Unsupported native revision op {action!r}")
            reports.append(record)

        changed_slides = sorted({r["slide"] for r in reports})
        working = Path(folder) / "revised.pptx"
        changes = package.write(working, binary)
        loaded = Presentation(str(working))
        need(len(loaded.slides) == len(slides), "Native slide count unexpectedly changed during scoped revision")
        if source_updates:
            verify_bound_edits(working, slides, plan, reports)
        working.replace(destination)

    return {
        "source": str(source),
        "source_sha256": baseline_hash,
        "deck": str(destination),
        "deck_sha256": sha(destination),
        "changed_slide_numbers": changed_slides,
        "changed_parts": changes,
        "unchanged_parts": len(package.name_set) - len(changes),
        "total_parts": len(package.name_set),
        "operations": reports,
        "source_updates": source_updates,
        "verification": "Every PPTX package part outside the scoped edit set is byte-identical; all source-bound edits verified after reopen.",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    inv = sub.add_parser("inspect", help="Inspect native slide numbers, shape IDs, tables, charts, and notes.")
    inv.add_argument("source", type=Path)
    inv.add_argument("--report", required=True, type=Path)

    rev = sub.add_parser("apply", help="Apply a scoped OOXML revision plan with byte-identical untouched parts.")
    rev.add_argument("source", type=Path)
    rev.add_argument("plan", type=Path)
    rev.add_argument("destination", type=Path)
    rev.add_argument("--report", required=True, type=Path)
    args = parser.parse_args()

    files = [p.resolve() for p in vars(args).values() if isinstance(p, Path)]
    if len(files) != len(set(files)) or any(
        a.exists() and b.exists() and a.samefile(b)
        for i, a in enumerate(files)
        for b in files[i + 1:]
    ):
        parser.error("Keep source, plan, destination, and report paths distinct")

    try:
        if args.command == "inspect":
            result = inspect_deck(args.source)
        else:
            need(
                args.source.suffix.lower() == args.destination.suffix.lower() == ".pptx",
                "Scoped native revision requires .pptx input and .pptx output",
            )
            spec = json.loads(args.plan.read_text(encoding="utf-8-sig"))
            result = build_revision(args.source, spec, args.destination, args.plan.resolve().parent, args.report)
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        summary = {
            "command": args.command,
            "report": str(args.report),
            "slides": result.get("slide_count"),
            "changed_slides": result.get("changed_slide_numbers"),
            "changed_parts": len(result["changed_parts"]) if "changed_parts" in result else None,
            "unchanged_parts": result.get("unchanged_parts"),
        }
        print(json.dumps({k: v for k, v in summary.items() if v is not None}, ensure_ascii=False, indent=2))
        return 0
    except (ValueError, KeyError, TypeError, OSError, csv.Error, BadZipFile, etree.Error, AttributeError) as err:
        sys.stderr.write(f"revise_deck: {err}\n")
        return 1


if __name__ == "__main__":
    sys.exit(main())
