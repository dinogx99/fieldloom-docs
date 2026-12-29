# <img src="assets/readme/icon.svg" width="36" alt="Fieldloom Docs icon"> Fieldloom Docs

Fill Word templates from CSV, JSON or labeled PDF text. Preview the values before writing a document for each complete record.

<picture>
  <source media="(prefers-reduced-motion: reduce)" srcset="assets/readme/hero.svg">
  <img src="assets/readme/hero.gif" width="100%" alt="The Visitor field fills a guest marker on a workshop pass.">
</picture>

A booking can call a field **Visitor** while the Word pass uses `[[guest]]`. A short mapping connects them. If a required value is missing, the report identifies the field and skips that record.

## Try the workshop demo

Use Python 3.11 or newer in a fresh virtual environment. From this directory run

~~~sh
python -m pip install -r requirements.txt
python fieldloom.py demo demo
~~~

Open **demo/batch/index.html**. Rowan gets a workshop pass. Remy's row is skipped because it lacks a seat. Open **demo/single/letter-0001.docx** to see a second pass built from the fictional booking PDF.

![Workshop pass merge showing one completed record and one missing seat](preview.png)

## Choose an input

| Source | One pass per | Example |
| --- | --- | --- |
| CSV | Data row | Guest list |
| JSON | Flat object | Registration export |
| PDF | File with labeled text | Individual booking |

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

<details>
<summary>Check the examples locally</summary>

Install pytest and run **python -m pytest -q** for tests covering split markers, tables, footers, validation and previews.

</details>

[Static banner](assets/readme/hero.svg)
