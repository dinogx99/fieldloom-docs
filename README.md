# Fieldloom Docs

Generate Word documents from CSV rows, JSON records or a PDF with labeled fields. Preview each record and catch missing values before exporting.

![Workshop pass merge showing one completed record and one missing seat](preview.png)

## Try the workshop demo

Use Python 3.11 or newer in a fresh virtual environment. From this directory run

~~~sh
python -m pip install -r requirements.txt
python fieldloom.py demo demo
~~~

Open **demo/batch/index.html**. Rowan gets a workshop pass. Remy's row is skipped because it lacks a seat. Open **demo/single/letter-0001.docx** to see a second pass built from the fictional booking PDF.

## Design a template

Type **[[guest]]**, **[[class]]** and **[[seat]]** into a Word document. Markers can appear in paragraphs, tables, headers and footers. Use a letter first, followed by letters, digits, dots, underscores or hyphens. A marker can span multiple runs within a paragraph. Its replacement takes the style of the first run.

Use a UTF-8 CSV with matching headers or a flat JSON object or array.

~~~json
[
  {"guest": "Jules", "class": "Letterpress", "seat": "B3"},
  {"guest": "Rowan", "class": "Paper folding", "seat": "A1"}
]
~~~

Save the array as guests.json, then preview and export into separate new folders.

~~~sh
python fieldloom.py merge demo/pass.docx guests.json proof --preview
python fieldloom.py merge demo/pass.docx guests.json output
~~~

## Use a different set of labels

A text PDF with one **Label: value** per line produces one record. A mapping translates template names to source labels. For example, **{"guest":"Visitor","class":"Workshop","seat":"Chair"}** connects the demo template and booking.

~~~sh
python fieldloom.py merge demo/pass.docx demo/booking.pdf tickets --map demo/map.json
~~~

All markers are required. Missing values skip a record. Conflicting PDF labels stop the import. The report includes field values, so treat it with the same care as the source.

## Boundaries and checks

Use trusted documents. Scans need OCR first. The parser does not reconstruct columns, wrapped labels, text boxes or embedded objects. Check formatting and pagination in Word. Pick an unused output folder for each run.

Install pytest and run **python -m pytest -q** for tests covering split markers, tables, footers, validation and previews.
