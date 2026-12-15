"""Tests for converting filled-in workbooks."""

import datetime
import json
from pathlib import Path
from typing import Any

import pytest
import yaml
from click.testing import CliRunner
from linkml_runtime.utils.schemaview import SchemaView
from openpyxl import load_workbook

from linkml_workbook import build_workbook, read_rows
from linkml_workbook.converter import cli
from linkml_workbook.labels import sheet_title


def _fill_in(
    schema_path: str, rows: dict[int, dict[str, Any]], title: str = "Sample", header_row: int = 1
) -> str:
    """Generate a workbook, fill in cells by row number and heading, and return its path."""
    workbook = build_workbook(SchemaView(schema_path), {"Sample": title}, header_row=header_row)
    sheet = workbook[title]
    headings = [cell.value for cell in sheet[header_row]]
    for number, row in rows.items():
        for heading, value in row.items():
            if heading not in headings:
                headings.append(heading)
                sheet.cell(row=header_row, column=len(headings), value=heading)
            sheet.cell(row=number, column=headings.index(heading) + 1, value=value)
    path = Path(schema_path).with_name("filled.xlsx")
    workbook.save(path)
    return str(path)


def _read(schema_path: str, workbook: str) -> list[tuple[int, dict[str, Any]]]:
    """Read the Sample worksheet."""
    return list(read_rows(workbook, SchemaView(schema_path), "Sample"))


@pytest.mark.parametrize(
    ("heading", "cell", "key", "value"),
    [
        ("Sample ID", 7, "sample_id", "7"),
        ("Sample ID", " a ", "sample_id", "a"),
        ("Species", "Danio rerio", "species", "danio_rerio"),
        ("Species", "HOMO sapiens ", "species", "homo_sapiens"),
        ("Species", "danio_rerio", "species", "danio_rerio"),
        ("Species", 1, "species", "1"),
        ("Species", "Martian", "species", "Martian"),
        ("Cell Count", "12", "count", 12),
        ("Cell Count", 12.0, "count", 12),
        ("Cell Count", "~12", "count", "~12"),
        ("ratio", "0.5", "ratio", 0.5),
        ("Collected On", datetime.datetime(2027, 3, 1), "collected", "2027-03-01"),
        (
            "Collected On",
            datetime.datetime(2027, 3, 1, 9, 30),
            "collected",
            "2027-03-01T09:30:00",
        ),
        ("frozen", False, "frozen", False),
        ("Tags", "one, with a comma | two", "tags", ["one, with a comma", "two"]),
        ("Tags", "[one|two]", "tags", ["one", "two"]),
        ("Tags", 5, "tags", ["5"]),
        ("Hosts", "Danio rerio|Homo sapiens", "hosts", ["danio_rerio", "homo_sapiens"]),
        ("My notes", "hello", "My notes", "hello"),
    ],
)
def test_cells(schema_path, heading, cell, key, value):
    """A cell becomes what its slot calls for, or is kept as it is for validation to report."""
    assert _read(schema_path, _fill_in(schema_path, {2: {heading: cell}})) == [(2, {key: value})]


def test_headings_may_be_names(schema_path):
    """The model's own names are understood too, in any capitalization."""
    workbook = _fill_in(schema_path, {2: {"Sample ID": "a", "Cell Count": 3}})
    book = load_workbook(workbook)
    book["Sample"]["A1"], book["Sample"]["C1"] = "sample id", " COUNT"
    book.save(workbook)
    assert _read(schema_path, workbook) == [(2, {"sample_id": "a", "count": 3})]


def test_list_delimiter(write_model, model):
    """The model's own list delimiter is used, and the guide says so."""
    schema_path = write_model(model | {"annotations": {"list_delimiter": ";"}})
    workbook = _fill_in(schema_path, {2: {"Tags": "a|b; c"}})
    assert _read(schema_path, workbook) == [(2, {"tags": ["a|b", "c"]})]
    guide = load_workbook(workbook)["Field guide"].iter_rows(values_only=True)
    assert ("Tags", "No", "Separate several values with ;") in guide


def test_blank_rows(schema_path):
    """Blank rows are skipped, and row numbers are the worksheet's."""
    rows = {2: {"Sample ID": "a"}, 3: {"Sample ID": "  "}, 5: {"Sample ID": "b"}}
    workbook = _fill_in(schema_path, rows)
    assert _read(schema_path, workbook) == [(2, {"sample_id": "a"}), (5, {"sample_id": "b"})]


def test_value_without_a_heading(schema_path):
    """Content beside the table is kept for validation to report."""
    workbook = _fill_in(schema_path, {2: {"Sample ID": "a"}})
    book = load_workbook(workbook)
    book["Sample"]["K2"] = "stray"
    book.save(workbook)
    assert _read(schema_path, workbook) == [(2, {"sample_id": "a", "column K": "stray"})]


def test_repeated_column(schema_path):
    """Two columns for one slot would overwrite each other."""
    workbook = _fill_in(schema_path, {2: {"Sample ID": "a", "sample ID": "b"}})
    with pytest.raises(ValueError, match="more than one column for: sample_id"):
        _read(schema_path, workbook)


@pytest.mark.parametrize(("suffix", "parse"), [(".yaml", yaml.safe_load), (".json", json.loads)])
def test_output(schema_path, tmp_path, suffix, parse):
    """The rows are written as a list, in the format the output's name asks for."""
    workbook = _fill_in(
        schema_path, {2: {"Sample ID": "a", "Species": "Danio rerio"}, 3: {"Sample ID": "µ"}}
    )
    output = tmp_path / f"out{suffix}"
    result = CliRunner().invoke(cli, [schema_path, workbook, "-C", "Sample", "-o", str(output)])
    assert result.exit_code == 0, result.output
    expected = [{"sample_id": "a", "species": "danio_rerio"}, {"sample_id": "µ"}]
    assert parse(output.read_text(encoding="utf-8")) == expected


def test_problems(schema_path, tmp_path):
    """Problems are listed by worksheet row and block the output unless validation is off."""
    workbook = _fill_in(
        schema_path,
        {
            2: {"Sample ID": "a"},
            4: {"Sample ID": "b", "Species": "Martian"},
            5: {"Cell Count": 0, "My notes": "hello"},
        },
    )
    output = tmp_path / "out.yaml"
    args = [schema_path, workbook, "-C", "Sample", "-o", str(output)]
    result = CliRunner().invoke(cli, args)
    assert result.exit_code == 1
    assert sorted(result.output.splitlines()) == [
        "Error: 4 problem(s) found, so nothing was written.",
        "row 4: 'Martian' is not an allowed value in /species",
        "row 5: 'sample_id' is a required property in /",
        "row 5: 0 is less than the minimum of 1 in /count",
        "row 5: Additional properties are not allowed ('My notes' was unexpected) in /",
    ]
    assert not output.exists()

    result = CliRunner().invoke(cli, [*args, "--no-validate"])
    assert result.exit_code == 0, result.output
    assert len(yaml.safe_load(output.read_text())) == 3


def test_layout(schema_path):
    """The table can be on a worksheet of another name, below other text."""
    workbook = _fill_in(schema_path, {7: {"Sample ID": "a"}}, title="Manifest", header_row=6)
    args = [schema_path, workbook, "-C", "Sample", "--sheet", "Manifest", "--header-row", "6"]
    result = CliRunner().invoke(cli, args)
    assert result.exit_code == 0, result.output
    assert yaml.safe_load(result.output) == [{"sample_id": "a"}]


def test_long_class_name(write_model, model):
    """A class whose name is too long for a worksheet title is found again."""
    name = "ASampleClassWithAnExtremelyLongName"
    model["classes"][name] = model["classes"].pop("Sample")
    schema_path = write_model(model)
    workbook = build_workbook(SchemaView(schema_path), {name: sheet_title(name)})
    workbook[sheet_title(name)]["A2"] = "a"
    path = Path(schema_path).with_name("filled.xlsx")
    workbook.save(path)
    assert list(read_rows(path, SchemaView(schema_path), name)) == [(2, {"sample_id": "a"})]


@pytest.mark.parametrize(
    ("class_name", "title", "message"),
    [
        ("Sample", "Sample", "has no filled-in rows for Sample"),
        ("Sample", "Renamed", "has no worksheet named 'Sample'. It has: Field guide, Renamed"),
        ("Nope", "Sample", "has no class named Nope"),
    ],
)
def test_nothing_to_read(schema_path, class_name, title, message):
    """Having nothing to convert is an error rather than an empty result."""
    workbook = _fill_in(schema_path, {}, title=title)
    result = CliRunner().invoke(cli, [schema_path, workbook, "-C", class_name])
    assert result.exit_code == 1
    assert message in result.output
