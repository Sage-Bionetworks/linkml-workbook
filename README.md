# linkml-workbook

Turn a [LinkML](https://linkml.io) data model into an Excel workbook that people can fill in
offline, without knowing the model, and convert what they send back to data that fits it.

Inspired by LinkML's gen-excel.

The tool has two commands:

- `gen-workbook` reads a LinkML model and writes the workbook.
- `workbook-convert` reads a filled-in workbook, checks it against the model, and writes YAML or
  JSON.

## Installing

Both commands need [uv](https://docs.astral.sh/uv/getting-started/installation/). Open a terminal in
the root of your LinkML project and run:

```bash
uv add --dev "linkml-workbook @ git+https://github.com/Sage-Bionetworks/linkml-workbook@v0.1.0"
```

## Generating a workbook

```bash
uv run gen-workbook model.yaml --class Sample --output samples.xlsx
```

Repeat `--class` for several classes. Without it, every class that is not abstract or a mixin gets
a worksheet. The workbook has:

- **A field guide**, the first worksheet, with each field's description and whether it is required.
- **A worksheet per class**, with one column per slot. Headings are the slots' titles, and those of
  required fields are in color.
- **A dropdown for each enum**, showing the titles of its values. Excel rejects other values, unless
  the slot is multivalued. The lists are on a hidden worksheet named `_enums`.

A slot or value without a title shows its name. If a title could mean more than one slot of a class,
or more than one value of an enum, the command stops, because the workbook could not be converted
back.

Excel does not check pasted values, and the workbook does not check numbers, dates or patterns.
`workbook-convert` finds those problems.

## Converting a filled-in workbook

```bash
uv run workbook-convert model.yaml returned.xlsx --class Sample --output samples.yaml
```

The output is a list with one instance per filled-in row, as JSON if its name ends in `.json` and
YAML otherwise. Titles become the model's names again, whatever their capitalization. In a
multivalued slot, values are split on `|`, or on the model's
[`list_delimiter`](https://linkml.io/linkml/data/csvs.html).

Every row is checked against the model. Problems are listed by row number, and nothing is written
unless there are none or `--no-validate` is given:

```
row 4: 'RNA sequencing' is not an allowed value in /assay
row 5: 'study_name' is a required property in /
Error: 2 problem(s) found, so nothing was written.
```

## Arranging a workbook yourself

To put text above a table or name the worksheets, build the workbook in Python and change it with
[openpyxl](https://openpyxl.readthedocs.io) before saving:

```python
from linkml_runtime.utils.schemaview import SchemaView
from linkml_workbook import build_workbook

workbook = build_workbook(
    SchemaView("model.yaml"), {"Sample": "Manifest"}, header_row=4, guide_title="Dictionary"
)
workbook["Manifest"]["A1"] = "Fill in one row per sample."
workbook.save("samples.xlsx")
```

Then tell `workbook-convert` where the table is, with `--sheet Manifest --header-row 4`.

## Developing

```bash
uv sync
uv run ruff check
uv run pytest
```
