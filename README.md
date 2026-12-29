# linkml-workbook

Turn a [LinkML](https://linkml.io) data model into an Excel workbook that people can fill in
offline, and convert what they send back to data that fits the model.

Inspired by LinkML's gen-excel.

>[!WARNING]
>This tool is **still in early development** at Sage Bionetworks. Bug reports and questions are welcome in the [issue tracker](https://github.com/Sage-Bionetworks/linkml-workbook/issues).

## Setup

Install [uv](https://docs.astral.sh/uv/getting-started/installation/), then get a copy of this
repository:

```bash
git clone https://github.com/Sage-Bionetworks/linkml-workbook.git
cd linkml-workbook
```

Run the commands below from that folder, with the path to your model. The project the model comes
from doesn't need any changes.

## Making a workbook

```bash
uv run gen-workbook /path/to/model.yaml --class Sample --output samples.xlsx
```

The workbook has a sheet to fill in, with dropdowns for enums and colored headings on required
fields, and a guide that describes each field. Leave out `--class` to get a sheet for every class.

If someone types a value that isn't in a dropdown, Excel warns them but lets them keep it. Add
`--strict` to make Excel reject it instead.

## Converting a filled-in workbook

```bash
uv run workbook-convert /path/to/model.yaml returned.xlsx --class Sample --output samples.yaml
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
