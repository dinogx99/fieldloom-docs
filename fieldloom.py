"""Map flat records or labeled PDF text into a Word template."""
import argparse
import sys
import csv
import json
import re
from pathlib import Path

from docx import Document
from pypdf import PdfReader

from report import save, table

TAG = re.compile(r"\[\[([a-zA-Z][\w.-]*)\]\]")


def paragraphs(container):
    yield from container.paragraphs
    for grid in container.tables:
        seen = set()
        for row in grid.rows:
            for cell in row.cells:
                if cell._tc not in seen:
                    seen.add(cell._tc)
                    yield from paragraphs(cell)


def parts(doc):
    yield from paragraphs(doc)
    for section in doc.sections:
        for attr in ("header", "footer", "first_page_header", "first_page_footer",
                     "even_page_header", "even_page_footer"):
            area = getattr(section, attr)
            if not area.is_linked_to_previous:
                yield from paragraphs(area)


def fill(paragraph, values):
    # Word may split a marker across differently styled runs. Edit right to left
    # so earlier offsets stay valid. New text inherits the first run's style.
    runs = paragraph.runs
    spans = []
    text = ""
    for run in runs:
        spans.append((len(text), len(text) + len(run.text), run))
        text += run.text
    for match in reversed(list(TAG.finditer(text))):
        for start, end, run in spans:
            if not run.text or end <= match.start() or start >= match.end():
                continue
            if run._r.xpath("./w:drawing | ./w:object | ./w:pict"):
                raise ValueError("Move the placeholder into a text-only run")
            prefix = run.text[:max(0, match.start() - start)]
            suffix = run.text[max(0, match.end() - start):]
            replacement = values[match[1]] if start <= match.start() else ""
            run.text = prefix + replacement + suffix


def records(path):
    if path.suffix.lower() == ".pdf":
        data = {}
        for page in PdfReader(path).pages:
            for line in (page.extract_text() or "").splitlines():
                label, sep, value = line.partition(":")
                if sep and label.strip():
                    key = label.strip()
                    if key in data and data[key] != value.strip():
                        raise ValueError(f"Ambiguous PDF label {key!r}")
                    data[key] = value.strip()
        if not data:
            raise ValueError("No labeled text found. Scans require OCR first.")
        return [data]
    with path.open(encoding="utf-8-sig", newline="") as stream:
        if path.suffix.lower() == ".json":
            data = json.load(stream)
            return data if isinstance(data, list) else [data]
        if path.suffix.lower() != ".csv":
            raise ValueError("Expected CSV, JSON or PDF")
        reader = csv.DictReader(stream)
        if not reader.fieldnames or len(set(reader.fieldnames)) != len(reader.fieldnames):
            raise ValueError("Missing or duplicate column names")
        return list(reader)


def merge(template, source, output, mapping=None, preview=False):
    mapping = mapping or {}
    fields = sorted({tag for para in parts(Document(template))
                     for tag in TAG.findall("".join(run.text for run in para.runs))})
    if not fields or not isinstance(mapping, dict) or set(mapping) - set(fields):
        raise ValueError("Check template markers and mapping keys")
    rows = records(source)
    if not rows:
        raise ValueError("No records")
    plan = []
    for row in rows:
        if not isinstance(row, dict) or None in row or any(
                isinstance(v, (list, dict)) for v in row.values()):
            raise ValueError("Expected flat records")
        values = {}
        for key in fields:
            col = mapping.get(key, key)
            if not isinstance(col, str):
                raise ValueError("Mapped column names must be strings")
            value = row.get(col)
            values[key] = "" if value is None else str(value).strip()
        plan.append(values)

    output.mkdir(parents=True, exist_ok=False)
    report = []
    for number, values in enumerate(plan, 1):
        missing = [key for key in fields if not values[key]]
        status = "Ready"
        if missing:
            status = "Skipped, missing " + ", ".join(missing)
        elif not preview:
            doc = Document(template)
            for para in parts(doc):
                fill(para, values)
            status = f"letter-{number:04}.docx"
            doc.save(output / status)
        report.append([number, status, *values.values()])
    summary = f"{len(rows)} records · {len(fields)} fields · " + ("Preview" if preview else "Merge")
    save(output, "Fieldloom Docs", summary, table(["Row", "Result", *fields], report))
    return report


def demo(folder):
    from reportlab.pdfgen.canvas import Canvas

    folder.mkdir(parents=True)
    doc = Document()
    doc.add_heading("Workshop admission", 0)
    p = doc.add_paragraph("Welcome, ")
    p.add_run("[[gu").bold = True
    p.add_run("est]]!")
    doc.add_table(rows=1, cols=2).rows[0].cells[0].text = "Session"
    doc.tables[0].cell(0, 1).text = "[[class]]"
    doc.sections[0].footer.paragraphs[0].text = "Seat [[seat]]"
    template = folder / "pass.docx"
    doc.save(template)
    data = folder / "guests.csv"
    data.write_text("guest,class,seat\nRowan,Paper folding,A1\nRemy,Bookbinding,\n", encoding="utf8")
    merge(template, data, folder / "batch")
    source = folder / "booking.pdf"
    canvas = Canvas(str(source))
    for i, line in enumerate(["Visitor: Jules", "Workshop: Letterpress", "Chair: B3"]):
        canvas.drawString(64, 720 - i * 30, line)
    canvas.save()
    mapping = {"guest": "Visitor", "class": "Workshop", "seat": "Chair"}
    (folder / "map.json").write_text(json.dumps(mapping, indent=2), encoding="utf8")
    merge(template, source, folder / "single", mapping)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    subs = parser.add_subparsers(dest="command", required=True)
    subs.add_parser("demo").add_argument("folder", type=Path)
    run = subs.add_parser("merge")
    for key in ("template", "source", "output"):
        run.add_argument(key, type=Path)
    run.add_argument("--map", type=Path)
    run.add_argument("--preview", action="store_true")
    args = parser.parse_args()
    if args.command == "demo":
        demo(args.folder)
        print(args.folder / "batch/index.html", args.folder / "single/index.html")
    else:
        mapping = json.loads(args.map.read_text(encoding="utf8")) if args.map else {}
        for row in merge(args.template, args.source, args.output, mapping, args.preview):
            print(row[0], row[1])
        print(args.output / "index.html")


if __name__ == "__main__":
    sys.stdout.reconfigure(errors="backslashreplace")
    main()
