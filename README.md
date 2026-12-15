# linkml-workbook

Turn a [LinkML](https://linkml.io) data model into an Excel workbook that people can fill in
offline, and convert what they send back to data that fits the model.

Inspired by LinkML's gen-excel.

## Installing

With [uv](https://docs.astral.sh/uv/getting-started/installation/) installed, open a terminal in the
root of your LinkML project and run:

```bash
uv add --dev "linkml-workbook @ git+https://github.com/Sage-Bionetworks/linkml-workbook@v0.1.0"
```

## Making a workbook

```bash
uv run gen-workbook model.yaml --class Sample --output samples.xlsx
```

The workbook has a sheet to fill in, with dropdowns for enums and colored headings on required
fields, and a guide that describes each field. Leave out `--class` to get a sheet for every class.

## Converting a filled-in workbook

```bash
uv run workbook-convert model.yaml returned.xlsx --class Sample --output samples.yaml
```

This checks every row against the model and writes YAML, or JSON if the output name ends in `.json`.
If there are problems, it lists them by row and writes nothing:

```
row 4: 'RNA sequencing' is not an allowed value in /assay
row 5: 'study_name' is a required property in /
Error: 2 problem(s) found, so nothing was written.
```

Convert every workbook you get back, because Excel catches only some mistakes. It doesn't check
pasted values, for example.

Run either command with `--help` for its other options.
