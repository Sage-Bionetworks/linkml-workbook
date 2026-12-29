"""Generate an Excel workbook that people can fill in without knowing the model."""

from collections.abc import Mapping
from pathlib import Path

import click
from linkml_runtime.linkml_model import SlotDefinition
from linkml_runtime.utils.list_utils import get_list_config
from linkml_runtime.utils.schemaview import SchemaView
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from linkml_workbook.labels import GUIDE_TITLE, LISTS_TITLE, label_of, labels_of, sheet_title

REQUIRED_FILL = PatternFill("solid", fgColor="FFE699")
BOLD = Font(name="Calibri", size=11, bold=True)
HEADING = Font(name="Calibri", size=14, bold=True)
WRAPPED = Alignment(wrap_text=True, vertical="top")
LAST_ROW = 1048576


def is_required(slot: SlotDefinition) -> bool:
    """Return whether every instance needs a value for a slot."""
    return bool(slot.required or slot.identifier or slot.key)


def build_workbook(
    schema: SchemaView,
    sheets: Mapping[str, str],
    *,
    header_row: int = 1,
    guide_title: str = GUIDE_TITLE,
    strict: bool = False,
) -> Workbook:
    """Return a workbook with a field guide and one worksheet to fill in per class.

    :param schema: The model.
    :param sheets: The title of the worksheet for each class, by class name.
    :param header_row: Number of the row that holds the headings. Rows above it are left empty.
    :param guide_title: Title of the worksheet that describes the fields.
    :param strict: Whether a dropdown rejects a value that is not on its list, rather than warning.
    """
    titles = [guide_title, LISTS_TITLE, *sheets.values()]
    if len({title.casefold() for title in titles}) < len(titles):
        raise ValueError(
            f"Worksheet titles must differ in more than capitalization: {', '.join(titles)}"
        )
    workbook = Workbook()
    workbook.remove(workbook.active)
    columns: dict[str, list[tuple[Worksheet, str, SlotDefinition]]] = {}
    for class_name, title in sheets.items():
        slots = schema.class_induced_slots(class_name)
        sheet = workbook.create_sheet(title)
        _add_headings(sheet, labels_of(class_name, slots), slots, header_row)
        for number, slot in enumerate(slots, start=1):
            if slot.range in schema.all_enums():
                cells = (sheet, get_column_letter(number), slot)
                columns.setdefault(slot.range, []).append(cells)
    _add_dropdowns(workbook, schema, columns, header_row, strict)
    _add_guide(workbook, schema, sheets, guide_title)
    return workbook


def _add_headings(
    sheet: Worksheet, labels: list[str], slots: list[SlotDefinition], header_row: int
) -> None:
    """Write the headings, in color where the field is required, and fit the columns to them."""
    for number, (label, slot) in enumerate(zip(labels, slots, strict=True), start=1):
        cell = sheet.cell(row=header_row, column=number, value=label)
        sheet.column_dimensions[cell.column_letter].width = max(18, len(label) + 4)
        if is_required(slot):
            cell.fill = REQUIRED_FILL
    if header_row == 1:
        sheet.freeze_panes = "A2"


def _add_dropdowns(
    workbook: Workbook,
    schema: SchemaView,
    columns: Mapping[str, list[tuple[Worksheet, str, SlotDefinition]]],
    header_row: int,
    strict: bool,
) -> None:
    """Add a dropdown to each enum column, reading its values from a hidden worksheet.

    Excel can also hold the values in the dropdown itself, but only up to 255 characters in all and
    without commas or quotes.

    :param columns: The (worksheet, column letter, slot) of each column, by enum name.
    """
    if not columns:
        return
    lists = workbook.create_sheet(LISTS_TITLE)
    lists.sheet_state = "hidden"
    for number, (enum_name, targets) in enumerate(columns.items(), start=1):
        labels = labels_of(enum_name, schema.get_enum(enum_name).permissible_values.values())
        if not labels:  # an enum defined by a query, whose values are not in the model
            continue
        for row, text in enumerate([enum_name, *labels], start=1):
            lists.cell(row=row, column=number, value=text)
        letter = get_column_letter(number)
        source = f"{quote_sheetname(lists.title)}!${letter}$2:${letter}${len(labels) + 1}"
        for sheet, target_letter, slot in targets:
            # Excel checks a cell as a whole, so it would object to several values in one
            validation = DataValidation(
                type="list",
                formula1=source,
                allow_blank=True,
                errorStyle="stop" if strict else "warning",
                showErrorMessage=not slot.multivalued,
            )
            validation.add(f"{target_letter}{header_row + 1}:{target_letter}{LAST_ROW}")
            sheet.add_data_validation(validation)


def _add_guide(
    workbook: Workbook, schema: SchemaView, sheets: Mapping[str, str], title: str
) -> None:
    """Open the workbook with a worksheet that describes each field."""
    guide = workbook.create_sheet(title, 0)
    workbook.active = 0
    for letter, width in (("A", 44), ("B", 12), ("C", 100)):
        guide.column_dimensions[letter].width = width
    delimiter = get_list_config(schema).inner_delimiter

    guide.append(["Required fields have a heading in this color."])
    guide["A1"].fill = REQUIRED_FILL
    for class_name, worksheet_title in sheets.items():
        guide.append([])
        guide.append([worksheet_title])
        guide.cell(row=guide.max_row, column=1).font = HEADING
        description = schema.get_class(class_name).description
        if description:
            guide.append([description])
        guide.append(["Field", "Required", "Description"])
        for cell in guide[guide.max_row]:
            cell.font = BOLD
        for slot in schema.class_induced_slots(class_name):
            notes = [slot.description] if slot.description else []
            if slot.multivalued:
                notes.append(f"Separate several values with {delimiter}")
            required = is_required(slot)
            guide.append([label_of(slot), "Yes" if required else "No", "\n".join(notes) or None])
            for cell in guide[guide.max_row]:
                cell.alignment = WRAPPED
            if required:
                guide.cell(row=guide.max_row, column=1).fill = REQUIRED_FILL


@click.command()
@click.argument("schema", type=click.Path(exists=True, dir_okay=False))
@click.option(
    "--class",
    "-C",
    "class_names",
    multiple=True,
    help="Class to make a worksheet for. Repeat for several. Default: every class that is not "
    "abstract or a mixin.",
)
@click.option(
    "--strict",
    is_flag=True,
    help="Make dropdowns reject values that are not on their list. By default Excel warns and lets "
    "people keep them.",
)
@click.option(
    "--output",
    "-o",
    required=True,
    type=click.Path(dir_okay=False, path_type=Path),
    help="File to write",
)
@click.version_option(package_name="linkml-workbook")
def cli(schema: str, class_names: tuple[str, ...], strict: bool, output: Path) -> None:
    """Generate an Excel workbook to fill in from a LinkML SCHEMA."""
    view = SchemaView(schema)
    classes = view.all_classes()
    unknown = [name for name in class_names if name not in classes]
    if unknown:
        raise click.ClickException(f"{schema} has no class named {', '.join(unknown)}.")
    chosen = class_names or [n for n, c in classes.items() if not c.abstract and not c.mixin]
    if not chosen:
        raise click.ClickException(f"{schema} has no classes to make a worksheet for.")
    sheets = {name: sheet_title(name, classes) for name in chosen}
    try:
        workbook = build_workbook(view, sheets, strict=strict)
    except ValueError as e:
        raise click.ClickException(str(e)) from e
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    click.echo(f"Wrote {output}", err=True)
