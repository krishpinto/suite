"""A new sheet that starts with cells in it: an imported file's, or a program's."""

import base64
import gzip

import orjson

from suite.sheets.sync import node
from suite.sheets.sync.contents import Contents, CopyFailed
from suite.sheets.sync.upgrades import APPLY_VERSION


def starting_with(workbook: dict) -> Contents:
    """Answer the contents of a new sheet that starts with `workbook`, the JSON that an import makes.

    The browser's own code types it in, so a date or a number becomes what it would in a tab.
    """
    answer = node.ask({"workbook": True}, [gzip.compress(orjson.dumps(workbook), compresslevel=1)])
    if answer["apply"] != APPLY_VERSION:
        raise CopyFailed("the built converter is of another version")

    files = [base64.b64decode(file) for file in answer["files"]]
    return Contents("", 0, 0, APPLY_VERSION, 1, {0: files}, {})
