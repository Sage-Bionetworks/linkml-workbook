"""The model the tests generate workbooks from."""

import copy
from pathlib import Path
from typing import Any

import pytest
import yaml

MODEL = {
    "id": "https://example.org/samples",
    "name": "samples",
    "prefixes": {"linkml": "https://w3id.org/linkml/"},
    "imports": ["linkml:types"],
    "default_range": "string",
    "classes": {
        "Sample": {
            "description": "One row per sample.",
            "attributes": {
                "sample id": {"title": "Sample ID", "required": True, "description": "x" * 400},
                "species": {"title": "Species", "range": "Species"},
                "count": {"title": "Cell Count", "range": "integer", "minimum_value": 1},
                "ratio": {"range": "float"},
                "collected": {"title": "Collected On"},
                "frozen": {"range": "boolean"},
                "tags": {"title": "Tags", "multivalued": True},
                "hosts": {"title": "Hosts", "range": "Species", "multivalued": True},
            },
        },
        "Donor": {"attributes": {"id": {"identifier": True}, "species": {"range": "Species"}}},
        "Thing": {"abstract": True},
        "Named": {"mixin": True},
    },
    "enums": {
        "Species": {
            "permissible_values": {
                "danio_rerio": {"title": "Danio rerio"},
                "homo_sapiens": {"title": "Homo sapiens"},
                "1": {"title": 'Other, such as "unknown"'},
                "untitled": {},
            }
        }
    },
}


@pytest.fixture
def model() -> dict[str, Any]:
    """The test model, to change before writing it."""
    return copy.deepcopy(MODEL)


@pytest.fixture
def write_model(tmp_path: Path):
    """Write a model to a file and return its path."""

    def write(content: dict[str, Any]) -> str:
        path = tmp_path / "samples.yaml"
        path.write_text(yaml.safe_dump(content, sort_keys=False))
        return str(path)

    return write


@pytest.fixture
def schema_path(write_model, model) -> str:
    """Path of the test model."""
    return write_model(model)
