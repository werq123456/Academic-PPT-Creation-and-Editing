#!/usr/bin/env python3
"""Revise a real PPTX at native object scope and audit the resulting package."""

import argparse
from copy import copy
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import posixpath
import re
import tempfile
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation

from deck import inspect

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
SLIDE_PART = re.compile(r"ppt/slides/[^/]+\.xml\Z")
CHART_PART = re.compile(r"ppt/charts/[^/]+\.xml\Z")
RANGE = re.compile(r"(.+)!\$?([A-Z]+)\$?([1-9][0-9]*)(?::\$?([A-Z]+)\$?([1-9][0-9]*))?\Z")


def need(condition, message):
    if not condition:
        raise ValueError(message)


def xml(data):
    return etree.fromstring(data, parser=etree.XMLParser(no_network=True, resolve_entities=False))


def nodes(element, expression, **variables):
    return element.xpath(expression, namespaces=NS, **variables)


def one(items, label):
    need(len(items) == 1, f"{label}: expected one match, found {len(items)}")
    return items[0]


def attr(ns, name):
    return f"{{{NS[ns]}}}{name}"


def sha(path):
    return sha256(path.read_bytes()).hexdigest()


def rel_path(part):
    directory, file = posixpath.split(part)
    return posixpath.join(directory, "_rels", file+".rels")


def target_name(part, reference):
    need(reference.get("TargetMode") != "External", "External Office relationships cannot be edited in place")
    target = reference.get("Target")
    need(target, f"Empty relationship target in {part}")
    normalized = posixpath.normpath(posixpath.join(posixpath.dirname(part), target)).lstrip("/")
    need(normalized != ".." and not normalized.startswith("../"), "Invalid Office package relationship")
    return normalized


class Package:
    def __init__(self, source):
        self.source = source
        self.name_set = set(source.namelist())
        need(len(self.name_set) == len(source.namelist()), "ZIP contains duplicate part names")
        self.loaded = {}
        self.dirty = set()

    def part(self, name):
        if name not in self.loaded:
            self.loaded[name] = xml(self.source.read(name))
        return self.loaded[name]

    def related(self, part, rid=None, kind=None):
        rels = nodes(self.part(rel_path(part)), "./rel:Relationship")
        match = [rel for rel in rels if (rid is None or rel.get("Id") == rid)
                 and (kind is None or rel.get("Type", "").endswith("/"+kind))]
        return target_name(part, one(match, f"{part} relationship ({rid or kind})"))

    def incoming(self, parts, kind, target):
        matches = []
        for part in parts:
            relationships = rel_path(part)
            if relationships not in self.name_set:
                continue
            for rel in nodes(self.part(relationships), "./rel:Relationship"):
                if rel.get("Type", "").endswith("/"+kind) and rel.get("TargetMode") != "External":
                    if target_name(part, rel) == target:
                        matches.append(part)
        return matches

    def slides(self):
        name = "ppt/presentation.xml"
        return [self.related(name, entry.get(attr("r", "id")), "slide")
                for entry in nodes(self.part(name), "./p:sldIdLst/p:sldId")]

    def write(self, destination, blobs):
        changed = {key: etree.tostring(self.loaded[key], encoding="UTF-8", xml_declaration=True,
                                      standalone=True) for key in self.dirty}
        changed.update(blobs)
        with ZipFile(destination, "w") as out:
            for member in self.source.infolist():
                out.writestr(copy(member), changed[member.filename] if member.filename in changed
                             else self.source.read(member.filename))
        with ZipFile(destination) as output:
            need(output.testzip() is None and set(output.namelist()) == self.name_set, "PPTX package verification failed")
            delta = {name for name in self.name_set if output.read(name) != self.source.read(name)}
            need(delta == set(changed), f"Unexpected part scope: {sorted(delta)}")
        return sorted(delta)


def select_shape(root, shape_id):
    key = str(shape_id)
    candidates = nodes(root, ".//*[p:nvSpPr/p:cNvPr[@id=$key] or p:nvGraphicFramePr/p:cNvPr[@id=$key] "
                            "or p:nvPicPr/p:cNvPr[@id=$key] or p:nvCxnSpPr/p:cNvPr[@id=$key]]", key=key)
    return one(candidates, f"Native shape id {shape_id}")


def paragraphs_for(shape, operation):
    if "cell" not in operation:
        return nodes(shape, "./p:txBody/a:p")
    row, col = operation["cell"]
    need(type(row) is int and type(col) is int and row > 0 and col > 0,
         "Table cell indices start at one")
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


def change_text(paragraphs, old, new):
    need(isinstance(old, str) and old and isinstance(new, str) and old != new,
         "Text edits need a nonempty old string and a real replacement")
    need(all(ch not in old+new for ch in "\n\r"), "Target individual paragraphs when the edit spans line breaks")
    matches = []
    for paragraph in paragraphs:
        for group in run_groups(paragraph):
            whole = "".join(run.text or "" for run in group)
            for match in re.finditer(f"(?={re.escape(old)})", whole):
                matches.append((group, match.start(), match.start()+len(old)))
    runs, start, stop = one(matches, f"Editable old text {old!r}")
    position = 0
    ids = 0
    inserted = False
    for node in runs:
        value = node.text or ""
        end = position+len(value)
        if end > start and position < stop:
            lo, hi = max(0, start-position), min(len(value), stop-position)
            node.text = value[:lo]+(new if not inserted else "")+value[hi:]
            inserted = True
            ids += 1
        position = end
    need(inserted, "No native run was changed")
    return ids


def as_decimal(value):
    need(isinstance(value, (int, float, str)) and not isinstance(value, bool), "Chart value must be numeric")
    try:
        answer = Decimal(str(value))
    except InvalidOperation as error:
        raise ValueError("Chart value must be a decimal") from error
    need(answer.is_finite(), "Chart value must be finite")
    return answer


def col_no(text):
    column = 0
    for symbol in text:
        column = 26*column+ord(symbol)-ord("A")+1
    return column


def col_id(value):
    result = ""
    while value:
        value, remainder = divmod(value-1, 26)
        result = chr(65+remainder)+result
    return result


def linked_cell(formula, zero_based):
    match = RANGE.fullmatch(formula)
    need(match is not None, "Chart workbook formula must name a simple sheet and one-dimensional range")
    sheet, c1, r1, c2, r2 = match.groups()
    sheet = sheet[1:-1].replace("''","'") if sheet.startswith("'") and sheet.endswith("'") else sheet
    need("[" not in sheet, "External workbook formulas require a native editor")
    x1, x2 = col_no(c1), col_no(c2 or c1)
    y1, y2 = int(r1), int(r2 or r1)
    need(x2 >= x1 and y2 >= y1 and (x1 == x2 or y1 == y2), "Chart formula range must be one-dimensional")
    limit = max(x2-x1, y2-y1)
    need(0 <= zero_based <= limit, "Chart point is outside the embedded workbook range")
    x = x1+zero_based if x1 != x2 else x1
    y = y1+zero_based if y1 != y2 else y1
    return sheet, f"{col_id(x)}{y}"


def edit_workbook(original, sheet, address, old, new):
    result = BytesIO()
    with ZipFile(BytesIO(original)) as archive, ZipFile(result, "w") as out:
        workbook = Package(archive)
        book = "xl/workbook.xml"
        entry = one(nodes(workbook.part(book), "./s:sheets/s:sheet[@name=$sheet]", sheet=sheet),
                    f"Embedded worksheet {sheet!r}")
        part = workbook.related(book, entry.get(attr("r", "id")), "worksheet")
        root = workbook.part(part)
        cell = one(nodes(root, ".//s:sheetData/s:row/s:c[@r=$address]", address=address), f"Workbook cell {address}")
        need(cell.get("t", "n") == "n" and not nodes(cell, "./s:f"), f"Workbook {address} is a formula or nonnumeric cell")
        value = one(nodes(cell, "./s:v"), f"Workbook value {address}")
        need(as_decimal(value.text) == old, "Embedded worksheet disagrees with the expected original numeric value")
        value.text = new
        for member in archive.infolist():
            body = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True) \
                if member.filename == part else archive.read(member.filename)
            out.writestr(copy(member), body)
    return result.getvalue(), part


def change_chart(package, slide_part, selected, op, revisions):
    chart_rel = one(nodes(selected, ".//c:chart"), "Chart reference").get(attr("r", "id"))
    chart_part = package.related(slide_part, chart_rel, "chart")
    owners = package.incoming([n for n in package.name_set if SLIDE_PART.fullmatch(n)], "chart", chart_part)
    need(owners == [slide_part], "The chart is shared; target a private chart in the native editor first")
    root = package.part(chart_part)
    series = nodes(root, "./c:chart/c:plotArea/*/c:ser")
    series_number, point_number = op["series"], op["point"]
    need(type(series_number) is int and 1 <= series_number <= len(series) and
         type(point_number) is int and point_number > 0, "Invalid one-based chart series or point")
    selected_series = series[series_number-1]
    values = one(nodes(selected_series, "./c:val/c:numRef | ./c:yVal/c:numRef"), "Editable cached value range")
    index = point_number-1
    cache = one(nodes(values, "./c:numCache/c:pt[@idx=$index]/c:v", index=str(index)), "Native chart cache value")
    formula = one(nodes(values, "./c:f"), "Native chart workbook formula").text
    old, new = as_decimal(op["before"]), as_decimal(op["after"])
    need(old != new and as_decimal(cache.text) == old, "Chart old value mismatch or a no-op")
    axis_ids = set(nodes(selected_series.getparent(), "./c:axId/@val"))
    value_axes = [node for node in nodes(root, "./c:chart/c:plotArea/c:valAx")
                  if any(key in axis_ids for key in nodes(node, "./c:axId/@val"))]
    if len(value_axes) == 1:
        limits = value_axes[0]
        low = nodes(limits, "./c:scaling/c:min/@val")
        high = nodes(limits, "./c:scaling/c:max/@val")
        need((not low or new >= as_decimal(low[0])) and (not high or new <= as_decimal(high[0])),
             "Corrected chart value falls outside the fixed axis; revise and verify the scale natively")
    new_text = str(op["after"])
    sheet, cell = linked_cell(formula, index)
    workbook_ref = one(nodes(root, "./c:externalData"), "Embedded chart data relationship")
    workbook = package.related(chart_part, workbook_ref.get(attr("r", "id")), "package")
    own = package.incoming([n for n in package.name_set if CHART_PART.fullmatch(n)], "package", workbook)
    need(own == [chart_part], "Chart workbook is shared; make a native private copy before editing")
    original = revisions[workbook] if workbook in revisions else package.source.read(workbook)
    revisions[workbook], workbook_page = edit_workbook(original, sheet, cell, old, new_text)
    cache.text = new_text
    package.dirty.add(chart_part)
    return {"parts": [chart_part, workbook], "series": series_number, "point": point_number,
            "sheet": sheet, "cell": cell, "worksheet_part": workbook_page,
            "before": str(op["before"]), "after": new_text}


def build_revision(source, specification, destination):
    plan = specification["operations"]
    need(isinstance(plan, list) and plan, "The revision plan must contain operations")
    baseline_hash = sha(source)
    if "source_sha256" in specification:
        need(specification["source_sha256"] == baseline_hash, "Starting deck does not match the stated version")
    destination.parent.mkdir(parents=True, exist_ok=True)
    reports, binary = [], {}
    with ZipFile(source) as archive, tempfile.TemporaryDirectory(dir=destination.parent) as folder:
        package = Package(archive)
        slides = package.slides()
        for order, op in enumerate(plan, start=1):
            index = op["slide"]
            need(type(index) is int and 1 <= index <= len(slides), "Slide number out of range")
            locator = op["source_locator"]
            need(isinstance(locator, str) and locator.strip(), f"Operation {order} needs an exact source locator")
            slide_part = slides[index-1]
            action = op["op"]
            record = {"op": action, "slide": index, "source_locator": locator}
            if action in {"text", "table_text", "chart_value"}:
                root = package.part(slide_part)
                shape = select_shape(root, op["shape_id"])
                record["shape_id"] = op["shape_id"]
                if action == "chart_value":
                    record.update(change_chart(package, slide_part, shape, op, binary))
                else:
                    need(("cell" in op) == (action == "table_text"), "Only table edits use a cell selector")
                    count = change_text(paragraphs_for(shape, op), op["before"], op["after"])
                    package.dirty.add(slide_part)
                    record.update(parts=[slide_part], before=op["before"], after=op["after"], changed_runs=count)
                    if "cell" in op:
                        record["cell"] = op["cell"]
            elif action == "notes_text":
                notes_part = package.related(slide_part, kind="notesSlide")
                note = package.part(notes_part)
                body = one(nodes(note, ".//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='body']]"), "Editable notes body")
                count = change_text(paragraphs_for(body, {}), op["before"], op["after"])
                package.dirty.add(notes_part)
                record.update(parts=[notes_part], before=op["before"], after=op["after"], changed_runs=count)
            else:
                raise ValueError(f"Unsupported native revision operation {action!r}")
            reports.append(record)
        changed_slides = sorted({record["slide"] for record in reports})
        working = Path(folder)/"revised.pptx"
        changes = package.write(working, binary)
        loaded = Presentation(str(working))
        need(len(loaded.slides) == len(slides), "Native slide count changed")
        working.replace(destination)
    return {"source": str(source), "source_sha256": baseline_hash, "deck": str(destination),
            "deck_sha256": sha(destination), "changed_slide_numbers": changed_slides, "changed_parts": changes,
            "unchanged_parts": len(package.name_set)-len(changes), "operations": reports,
            "verification": "Every package part outside the requested edit set is byte-identical."}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    inventory = sub.add_parser("inspect")
    inventory.add_argument("source", type=Path)
    revise = sub.add_parser("apply")
    revise.add_argument("source", type=Path)
    revise.add_argument("plan", type=Path)
    revise.add_argument("destination", type=Path)
    for control in (inventory, revise):
        control.add_argument("--report", required=True, type=Path)
    args = parser.parse_args()
    files = [path.resolve() for path in vars(args).values() if isinstance(path, Path)]
    if len(files) != len(set(files)) or any(a.exists() and b.exists() and a.samefile(b)
                                            for i, a in enumerate(files) for b in files[i+1:]):
        parser.error("Keep the source, plan, output, and report separate")
    try:
        if args.command == "inspect":
            result = inspect(args.source)
        else:
            need(args.source.suffix.lower() == args.destination.suffix.lower() == ".pptx",
                 "Native revision requires .pptx input and output")
            result = build_revision(args.source, json.loads(args.plan.read_text(encoding="utf-8-sig")), args.destination)
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(result, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
    except (ValueError, KeyError, TypeError, OSError, BadZipFile, etree.Error, AttributeError) as error:
        parser.exit(1, f"revision: {error}\n")


if __name__ == "__main__":
    main()
