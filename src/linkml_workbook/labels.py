"""The text that stands for each part of a model in a workbook, and the way back from it."""

import hashlib
from collections import defaultdict
from collections.abc import Iterable

from linkml_runtime.linkml_model import PermissibleValue, SlotDefinition

Element = SlotDefinition | PermissibleValue

GUIDE_TITLE = "Field guide"
LISTS_TITLE = "_enums"


def name_of(element: Element) -> str:
    """Return the name of a slot or the text of a permissible value."""
    return element.text if isinstance(element, PermissibleValue) else element.name


def label_of(element: Element) -> str:
    """Return the title of a slot or permissible value, or its name if it has no title."""
    return element.title or name_of(element)


def labels_of(owner: str, elements: Iterable[Element]) -> list[str]:
    """Return the label of each element, checking that each label can be traced back to one of them.

    :param owner: Name of the class or enum the elements belong to, for the error message.
    :param elements: The slots of a class or the permissible values of an enum.
    """
    elements = list(elements)
    labels = [label_of(element) for element in elements]
    names = [name_of(element) for element in elements]
    ambiguous = {
        label
        for label, name in zip(labels, names, strict=True)
        if labels.count(label) > 1 or (label != name and label in names)
    }
    if ambiguous:
        raise ValueError(
            f"'{owner}' has titles that could mean more than one entry: "
            f"{', '.join(sorted(ambiguous))}"
        )
    return labels


class LabelIndex:
    """Finds the name a label stands for.

    A label may be a title or a name, and its capitalization matters only where it has to, because
    Excel accepts any capitalization of a dropdown value.

    >>> index = LabelIndex([("danio_rerio", "Danio rerio"), ("other", None)])
    >>> index["danio rerio"], index["danio_rerio"], index["Martian"]
    ('danio_rerio', 'danio_rerio', 'Martian')
    """

    def __init__(self, names_and_titles: Iterable[tuple[str, str | None]]) -> None:
        pairs = list(names_and_titles)
        self._exact = {title: name for name, title in pairs if title} | {n: n for n, _ in pairs}
        folded = defaultdict(set)
        for label, name in self._exact.items():
            folded[label.casefold()].add(name)
        self._folded = {label: names.pop() for label, names in folded.items() if len(names) == 1}

    def __getitem__(self, label: str) -> str:
        """Return the name a label stands for, or the label itself if it is unknown."""
        label = label.strip()
        return self._exact.get(label, self._folded.get(label.casefold(), label))


def sheet_title(class_name: str, class_names: Iterable[str]) -> str:
    """Return the worksheet title for a class, which is its name unless Excel would not allow that.

    Excel allows 31 characters and ignores capitalization when it compares titles. The title depends
    only on the model, so a workbook made for some of its classes is read back the same way.

    :param class_name: Name of the class.
    :param class_names: Names of all classes in the model.

    >>> sheet_title("Sample", ["Sample", "Donor"])
    'Sample'
    >>> sheet_title("Sample", ["Sample", "sample"])
    'Sample_58fabf'
    >>> len(sheet_title("ASampleClassWithAnExtremelyLongName", []))
    31
    """
    others = [name for name in class_names if name != class_name]
    taken = {title.casefold() for title in (GUIDE_TITLE, LISTS_TITLE, *others)}
    if len(class_name) <= 31 and class_name.casefold() not in taken:
        return class_name
    digest = hashlib.sha1(class_name.encode(), usedforsecurity=False).hexdigest()
    return f"{class_name[:24]}_{digest[:6]}"
