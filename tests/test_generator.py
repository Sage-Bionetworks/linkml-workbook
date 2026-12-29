"""Tests for generating workbooks."""

import pytest
from click.testing import CliRunner
from linkml_runtime.utils.schemaview import SchemaView
from openpyxl import load_workbook
from openpyxl.workbook.defined_name import DefinedName

from linkml_workbook import build_workbook
from linkml_workbook.generator import cli


def _generate(schema_path, tmp_path, *args):
    """Run gen-workbook and return the workbook it writes."""
    output = tmp_path / "new folder" / "out.xlsx"
    result = CliRunner().invoke(cli, [schema_path, "-o", str(output), *args])
    assert result.exit_code == 0, result.output
    return load_workbook(output)


def _dropdowns(workbook, title, header_row=1):
    """Return the (values, what Excel does about others) of each dropdown, by heading."""
    sheet = workbook[title]
    found = {}
    for validation in sheet.data_validations.dataValidation:
        letter = str(validation.sqref).split(":")[0].rstrip("0123456789")
        assert str(validation.sqref) == f"{letter}{header_row + 1}:{letter}1048576"
        ((source, cells),) = DefinedName("_", attr_text=validation.formula1).destinations
        values = [cell.value for (cell,) in workbook[source][cells]]
        found[sheet[f"{letter}{header_row}"].value] = (
            values,
            validation.errorStyle if validation.showErrorMessage else None,
        )
    return found


def test_sheets(schema_path, tmp_path):
    """The guide comes first, then each class that has instances, and the lists are hidden."""
    workbook = _generate(schema_path, tmp_path)
    assert workbook.sheetnames == ["Field guide", "Sample", "Donor", "_enums"]
    assert workbook.active.title == "Field guide"
    assert [s.title for s in workbook if s.sheet_state == "hidden"] == ["_enums"]
    assert _generate(schema_path, tmp_path, "-C", "Donor").sheetnames[1:-1] == ["Donor"]


def test_headings(schema_path, tmp_path):
    """Headings are titles, or names where there is none, and only required ones have a color."""
    sheet = _generate(schema_path, tmp_path)["Sample"]
    headings = [cell.value for cell in sheet[1]]
    assert headings[:4] == ["Sample ID", "Species", "Cell Count", "ratio"]
    assert [cell.value for cell in sheet[1] if cell.fill.fill_type] == ["Sample ID"]
    for cell in sheet[1]:
        assert sheet.column_dimensions[cell.column_letter].width > len(cell.value)


@pytest.mark.parametrize(("args", "reaction"), [([], "warning"), (["--strict"], "stop")])
def test_dropdowns(schema_path, tmp_path, args, reaction):
    """Each enum column offers every title and objects to others unless it can hold several."""
    values = ["Danio rerio", "Homo sapiens", 'Other, such as "unknown"', "untitled"]
    workbook = _generate(schema_path, tmp_path, *args)
    assert _dropdowns(workbook, "Sample") == {
        "Species": (values, reaction),
        "Hosts": (values, None),
    }
    assert _dropdowns(workbook, "Donor") == {"species": (values, reaction)}


def test_long_enum(write_model, model, tmp_path):
    """A list is not cut off at the 255 characters Excel allows inside a dropdown."""
    values = [f"value {number}" for number in range(300)]
    model["enums"]["Species"]["permissible_values"] = dict.fromkeys(values)
    workbook = _generate(write_model(model), tmp_path, "-C", "Donor")
    assert _dropdowns(workbook, "Donor")["species"][0] == values


def test_enum_without_values(write_model, model, tmp_path):
    """An enum whose values are not in the model gets no dropdown."""
    del model["enums"]["Species"]["permissible_values"]
    assert _dropdowns(_generate(write_model(model), tmp_path), "Sample") == {}


def test_model_without_enums(write_model, model, tmp_path):
    """There is no list worksheet if nothing needs it."""
    model["classes"] = {"Note": {"attributes": {"text": {}}}}
    assert _generate(write_model(model), tmp_path).sheetnames == ["Field guide", "Note"]


def test_guide(schema_path, tmp_path):
    """The guide gives each field's description in full and how to enter several values."""
    guide = _generate(schema_path, tmp_path, "-C", "Sample")["Field guide"]
    rows = [row for row in guide.iter_rows(values_only=True) if any(row)]
    assert rows[:6] == [
        ("Required fields have a heading in this color.", None, None),
        ("Sample", None, None),
        ("One row per sample.", None, None),
        ("Field", "Required", "Description"),
        ("Sample ID", "Yes", "x" * 400),
        ("Species", "No", None),
    ]
    assert ("Tags", "No", "Separate several values with |") in rows
    colored = [cell.value for (cell,) in guide.iter_rows(max_col=1) if cell.fill.fill_type]
    assert colored == ["Required fields have a heading in this color.", "Sample ID"]


def test_identifier_is_required(schema_path, tmp_path):
    """An identifier is required whether or not the model says so."""
    sheet = _generate(schema_path, tmp_path)["Donor"]
    assert [cell.value for cell in sheet[1] if cell.fill.fill_type] == ["id"]


def test_layout(schema_path):
    """A caller can name the worksheets and leave room above the headings."""
    workbook = build_workbook(
        SchemaView(schema_path), {"Sample": "Manifest"}, header_row=6, guide_title="Dictionary"
    )
    assert workbook.sheetnames == ["Dictionary", "Manifest", "_enums"]
    assert workbook["Manifest"]["A6"].value == "Sample ID"
    assert all(cell.value is None for row in workbook["Manifest"]["A1:H5"] for cell in row)
    assert set(_dropdowns(workbook, "Manifest", header_row=6)) == {"Species", "Hosts"}


@pytest.mark.parametrize("title", ["donor", "dictionary", "_Enums"])
def test_repeated_sheet_titles(schema_path, title):
    """Excel would rename one of two worksheets whose titles differ only in capitalization."""
    sheets = {"Sample": title, "Donor": "Donor"}
    with pytest.raises(ValueError, match="must differ in more than capitalization"):
        build_workbook(SchemaView(schema_path), sheets, guide_title="Dictionary")


@pytest.mark.parametrize(
    ("titles", "ambiguous"),
    [
        ({"mouse": "Mouse", "mus_musculus": "Mouse"}, "Mouse"),
        ({"mouse": "Mouse", "rat": "mouse"}, "mouse"),  # the title of one is the name of another
    ],
)
def test_ambiguous_titles(write_model, model, tmp_path, titles, ambiguous):
    """A title that could mean either of two values could not be converted back."""
    values = {name: {"title": title} for name, title in titles.items()}
    model["enums"]["Species"]["permissible_values"] = values
    output = tmp_path / "out.xlsx"
    result = CliRunner().invoke(cli, [write_model(model), "-o", str(output)])
    assert result.exit_code == 1
    assert f"'Species' has titles that could mean more than one entry: {ambiguous}" in result.output
    assert not output.exists()


@pytest.mark.parametrize(
    ("class_names", "message"),
    [(["Nope"], "has no class named Nope"), ([], "has no classes to make a worksheet for")],
)
def test_no_class_to_generate(write_model, model, tmp_path, class_names, message):
    """There has to be something to fill in."""
    model["classes"] = {"Thing": {"abstract": True}}
    args = [arg for name in class_names for arg in ("-C", name)]
    result = CliRunner().invoke(cli, [write_model(model), "-o", str(tmp_path / "out.xlsx"), *args])
    assert result.exit_code == 1
    assert message in result.output
