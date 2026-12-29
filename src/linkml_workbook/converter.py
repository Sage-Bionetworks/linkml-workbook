"""Convert a filled-in workbook back to data that uses the model's own names."""

import copy
import datetime
import json
import re
import warnings
from collections.abc import Iterator
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

import click
import yaml
from linkml.validator import Validator
from linkml.validator.loaders.passthrough_loader import PassthroughLoader
from linkml.validator.plugins import JsonschemaValidationPlugin
from linkml.validator.report import ValidationResult
from linkml_runtime.linkml_model import SchemaDefinition
from linkml_runtime.utils.formatutils import camelcase, underscore
from linkml_runtime.utils.list_utils import get_list_config
from linkml_runtime.utils.schemaview import SchemaView
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

from linkml_workbook.labels import LabelIndex, sheet_title

NUMERIC_TYPES = {"integer", "float", "double", "decimal"}


def _parse_number(text: str) -> int | float | str:
    """Return the number a text spells, or the text itself.

    >>> _parse_number("12"), _parse_number("0.5"), _parse_number("~50")
    (12, 0.5, '~50')
    """
    if re.fullmatch(r"[+-]?\d+", text):
        return int(text)
    if re.fullmatch(r"[+-]?(\d+\.\d*|\.\d+|\d+)([eE][+-]?\d+)?", text):
        return float(text)
    return text


class _CellConverter:
    """Converts headings and cells of one class's worksheet to what the model calls for."""

    def __init__(self, schema: SchemaView, class_name: str) -> None:
        self._slots = {
            slot.alias or underscore(slot.name): slot
            for slot in schema.class_induced_slots(class_name)
        }
        self._lists = get_list_config(schema)
        self._headings = LabelIndex((slot.name, slot.title) for slot in self._slots.values())
        self._keys = {slot.name: key for key, slot in self._slots.items()}
        enums, types = schema.all_enums(), schema.all_types()
        self._values = {
            key: LabelIndex(
                (text, value.title) for text, value in enums[slot.range].permissible_values.items()
            )
            for key, slot in self._slots.items()
            if slot.range in enums
        }
        self._numeric = {
            key
            for key, slot in self._slots.items()
            if slot.range in types and NUMERIC_TYPES & set(schema.type_ancestors(slot.range))
        }

    def key(self, heading: str) -> str:
        """Return the key of the slot a heading stands for, or the heading if it is unknown."""
        name = self._headings[heading]
        return self._keys.get(name, name)

    def convert(self, key: str, value: Any) -> Any:
        """Return the content of a cell, as a list if its slot is multivalued."""
        if key not in self._slots:
            return str(value)
        if not self._slots[key].multivalued:
            return self._convert_one(key, value)
        if not isinstance(value, str):
            return [self._convert_one(key, value)]
        start, end = self._lists.list_markers
        if value.startswith(start) and value.endswith(end):
            value = value.removeprefix(start).removesuffix(end)
        items = value.split(self._lists.inner_delimiter)
        if self._lists.strip_whitespace:
            items = [item.strip() for item in items]
        return [self._convert_one(key, item) for item in items if item]

    def _convert_one(self, key: str, value: Any) -> Any:
        """Return one value in the type and by the name its slot calls for."""
        slot_range = self._slots[key].range
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        if isinstance(value, datetime.datetime):
            # Excel keeps every date as a date and time
            is_date = value.time() == datetime.time() and slot_range != "datetime"
            return value.date().isoformat() if is_date else value.isoformat()
        if key in self._values:
            return self._values[key][str(value)]
        if key in self._numeric:
            return _parse_number(value) if isinstance(value, str) else value
        if isinstance(value, bool) and slot_range == "boolean":
            return value
        return str(value)


def read_rows(
    workbook: str | Path,
    schema: SchemaView,
    class_name: str,
    *,
    sheet: str | None = None,
    header_row: int = 1,
) -> Iterator[tuple[int, dict[str, Any]]]:
    """Yield the row number and the instance of each filled-in row.

    Nothing in the table is dropped: a column that is not in the model, or that has no heading, is
    kept under a key that closed validation reports.

    :param workbook: Path of the filled-in workbook.
    :param schema: The model the workbook was generated from.
    :param class_name: Class whose worksheet is read.
    :param sheet: Title of the worksheet, if it is not the one ``gen-workbook`` gives the class.
    :param header_row: Number of the row that holds the headings.
    """
    title = sheet or sheet_title(class_name, schema.all_classes())
    with warnings.catch_warnings():
        # openpyxl cannot keep the form in which Excel saves dropdowns, which reading does not need
        warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
        try:
            book = load_workbook(workbook, data_only=True)
        except (InvalidFileException, BadZipFile, KeyError) as e:
            # a password turns an .xlsx file into another format, and other zip files lack its parts
            raise ValueError(
                f"{workbook} could not be read. Open it in Excel and save it as an .xlsx workbook "
                "without a password."
            ) from e
    if title not in book.sheetnames:
        raise ValueError(
            f"{workbook} has no worksheet named '{title}'. It has: {', '.join(book.sheetnames)}"
        )
    converter = _CellConverter(schema, class_name)
    rows = book[title].iter_rows(min_row=header_row, values_only=True)
    keys = [
        f"column {get_column_letter(number)}" if heading is None else converter.key(str(heading))
        for number, heading in enumerate(next(rows, ()), start=1)
    ]
    repeated = sorted({key for key in keys if keys.count(key) > 1})
    if repeated:
        raise ValueError(f"'{title}' has more than one column for: {', '.join(repeated)}")

    for number, row in enumerate(rows, start=header_row + 1):
        values = [value.strip() if isinstance(value, str) else value for value in row]
        instance = {
            key: converter.convert(key, value)
            for key, value in zip(keys, values, strict=True)
            if value not in (None, "")
        }
        if instance:
            yield number, instance


def _validation_target(schema: SchemaView, class_name: str) -> tuple[SchemaDefinition, str]:
    """Return a model and the name in it of the class to validate against.

    LinkML's validator merges classes whose names are the same in CamelCase, such as "my class" and
    "MyClass", so such a class is validated under another name.
    """
    names = [camelcase(name) for name in schema.all_classes()]
    if names.count(camelcase(class_name)) == 1:
        return schema.schema, class_name
    model = copy.deepcopy(schema.schema)
    target = copy.deepcopy(schema.get_class(class_name))
    target.name = f"{class_name} worksheet row"
    model.classes[target.name] = target
    return model, target.name


def _describe(result: ValidationResult) -> str:
    """Return the message of a validation result, without an enum's whole list of values."""
    error = result.source
    if error.validator == "enum":
        path = "/".join(map(str, error.absolute_path))
        return f"{error.instance!r} is not an allowed value in /{path}"
    return result.message


@click.command()
@click.argument("schema", type=click.Path(exists=True, dir_okay=False))
@click.argument("workbook", type=click.Path(exists=True, dir_okay=False))
@click.option("--class", "-C", "class_name", required=True, help="Class whose worksheet is read")
@click.option("--sheet", help="Title of the worksheet, if gen-workbook did not name it")
@click.option(
    "--header-row",
    type=click.IntRange(min=1),
    default=1,
    show_default=True,
    help="Number of the row that holds the headings",
)
@click.option(
    "--output",
    "-o",
    type=click.Path(dir_okay=False, path_type=Path),
    help="File to write, as JSON if it ends in .json and YAML otherwise. Default: YAML to "
    "standard output",
)
@click.option(
    "--validate/--no-validate",
    default=True,
    show_default=True,
    help="Report rows that do not fit the model, and write nothing if there are any",
)
@click.version_option(package_name="linkml-workbook")
def cli(
    schema: str,
    workbook: str,
    class_name: str,
    sheet: str | None,
    header_row: int,
    output: Path | None,
    validate: bool,
) -> None:
    """Convert a filled-in WORKBOOK to a list of instances of a class in a LinkML SCHEMA."""
    view = SchemaView(schema)
    if class_name not in view.all_classes():
        raise click.ClickException(f"{schema} has no class named {class_name}.")
    try:
        rows = list(read_rows(workbook, view, class_name, sheet=sheet, header_row=header_row))
    except ValueError as e:
        raise click.ClickException(str(e)) from e
    if not rows:
        raise click.ClickException(f"{workbook} has no filled-in rows for {class_name}.")
    instances = [instance for _, instance in rows]

    if validate:
        model, target = _validation_target(view, class_name)
        validator = Validator(model, [JsonschemaValidationPlugin(closed=True)])
        loader = PassthroughLoader(iter(instances))
        results = list(validator.iter_results_from_source(loader, target))
        for result in results:
            click.echo(f"row {rows[result.instance_index][0]}: {_describe(result)}", err=True)
        if results:
            raise click.ClickException(f"{len(results)} problem(s) found, so nothing was written.")

    if output and output.suffix == ".json":
        text = json.dumps(instances, indent=2, ensure_ascii=False) + "\n"
    else:
        text = yaml.safe_dump(instances, sort_keys=False, allow_unicode=True)
    if output:
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(text, encoding="utf-8")
        click.echo(f"Wrote {len(instances)} row(s) to {output}", err=True)
    else:
        click.echo(text, nl=False)
