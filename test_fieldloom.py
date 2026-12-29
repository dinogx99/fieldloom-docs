import json

import pytest
from docx import Document

from fieldloom import demo, fill, merge, records


def test_demo(tmp_path):
    root = tmp_path / "run"
    demo(root)
    doc = Document(root / "single/letter-0001.docx")
    assert doc.paragraphs[1].text == "Welcome, Jules!"
    assert doc.paragraphs[1].runs[1].bold
    assert doc.tables[0].cell(0, 1).text == "Letterpress"
    assert doc.sections[0].footer.paragraphs[0].text == "Seat B3"
    assert not (root / "batch/letter-0002.docx").exists()


def test_repeated_and_adjacent():
    p = Document().add_paragraph("[[x]][[x]] [[y")
    p.add_run("]] end")
    fill(p, {"x": "اب", "y": "Blue"})
    assert p.text == "اباب Blue end"


def test_preview(tmp_path):
    template = tmp_path / "t.docx"
    doc = Document()
    doc.add_paragraph("[[id]] [[note]]")
    doc.save(template)
    src = tmp_path / "source.json"
    src.write_text(json.dumps({"id": 0, "note": "<b>"}))
    out = tmp_path / "proof"
    assert merge(template, src, out, preview=True)[0][1] == "Ready"
    assert not list(out.glob("*.docx"))
    assert "&lt;b&gt;" in (out / "index.html").read_text(encoding="utf8")
    with pytest.raises(FileExistsError):
        merge(template, src, out)


def test_reject_bad_headers(tmp_path):
    src = tmp_path / "bad.csv"
    src.write_text("x,x\n1,2\n")
    with pytest.raises(ValueError):
        records(src)


def test_pdf_conflict(tmp_path):
    from reportlab.pdfgen.canvas import Canvas
    pdf = tmp_path / "test.pdf"
    c = Canvas(str(pdf))
    c.drawString(40, 700, "Place: Park")
    c.drawString(40, 650, "Place: Pier")
    c.save()
    with pytest.raises(ValueError, match="Ambiguous"):
        records(pdf)
