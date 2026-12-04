"""Saved copies: a whole sheet at one rev, stored as gzipped JSON files that the browser downloads as they are.

File 0 holds `{"files", "head", "chunks"}` and every other one `{"chunks"}`. `files` says how many there are, and the
chunks of all of them together with the head are what the browser's `SavedCopy` is.
"""

import gzip
import hashlib

import frappe
import orjson
from frappe.query_builder import Table

from suite.content.db import Unhex
from suite.sheets.sync.ids import NEW_TAB, Line
from suite.sheets.sync.lists import Tab, Tabs
from suite.sheets.sync.tables import COPY_TABLE

FIRST_TAB = "0.1"
FIRST_TAB_NAME = "Sheet1"
EMPTY_HEAD = {
    "schema": 1,
    "engine": "0.9.0",
    "rev": 0,
    "locale": "en",
    "names": [],
    "styles": [None],
    "tabs": [
        {
            "id": FIRST_TAB,
            "name": FIRST_TAB_NAME,
            "alive": 1,
            "rows": [[0, 1, NEW_TAB["row"], 1]],
            "cols": [[0, 1, NEW_TAB["col"], 1]],
            "rowLines": [],
            "colLines": [],
            "waiting": [],
            "objects": [],
            "chunks": [],
        }
    ],
}


def empty_copy() -> list[bytes]:
    """Answer the files of a new sheet's copy at rev 0."""
    return [gzip.compress(orjson.dumps({"files": 1, "head": EMPTY_HEAD, "chunks": {}}), mtime=0)]


def insert_copy(doc_id: str, rev: int, files: list[bytes]) -> None:
    """Write a copy's files in the caller's transaction, each in a statement of its own."""
    columns = ("doc_id", "rev", "chunk", "sha256", "gz")
    for number, packed in enumerate(files):
        sha256 = Unhex(hashlib.sha256(packed).hexdigest())
        values = (doc_id, rev, number, sha256, Unhex(packed.hex()))
        frappe.qb.into(Table(COPY_TABLE)).columns(*columns).insert(*values).run()


def load_file(doc_id: str, rev: int, number: int) -> bytes | None:
    """Load one gzipped file of the copy at `rev`; None when there is no such copy or file."""
    copy = Table(COPY_TABLE)
    query = frappe.qb.from_(copy).select(copy.gz).where(copy.doc_id == doc_id)
    found = query.where(copy.rev == rev).where(copy.chunk == number).run()
    return bytes(found[0][0]) if found else None


def copied_tabs(doc_id: str, rev: int) -> Tabs | None:
    """Answer the tabs of the copy at `rev`, or None without one."""
    packed = load_file(doc_id, rev, 0)
    return None if packed is None else tabs_in(orjson.loads(gzip.decompress(packed))["head"])


def tabs_in(head: dict) -> Tabs:
    """Read the tabs from a copy's head."""
    return {
        tab["id"]: Tab(tab["name"], int(tab["alive"]), Line(tab["rows"]), Line(tab["cols"]))
        for tab in head["tabs"]
    }
