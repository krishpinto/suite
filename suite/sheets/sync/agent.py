"""Reading and writing the cells of a sheet on the new sync in a request with no tab open, as an agent does.

Each call starts from the newest saved copy and every change after it, so it has the edits of a moment ago. A write is
saved as a browser's change is.
"""

from collections.abc import Callable
from typing import NoReturn

import frappe
import orjson
from frappe.utils.synchronization import filelock

from suite.sheets.sync import contents, followups, node, rows, saves

LOCK = "sheets_sync_agent"
WAIT_S = 10
TRIES = 4
PASSING = {"a", "b", "c", "d", "e", "behind", "epoch", "frame", "restore", "version"}


class Refused(Exception):
    """The save refuses the write for good."""


class Busy(Exception):
    """Others keep changing what the write is based on."""


def ask(doc_id: str, kind: str, timeout_s: float = node.TIMEOUT_S, **request: object) -> tuple[int, dict]:
    """Answer the sheet's rev and the child's reply to the agent's request on the sheet as it is now."""
    now = contents.read(doc_id)
    frappe.db.rollback()
    request = {"revs": now.applied_revs, "kind": kind, **request}
    with filelock(LOCK, timeout=WAIT_S):
        return now.rev, node.ask({"agent": request}, contents.parts_of(now, now.applied_revs), timeout_s)


def write(doc: frappe._dict, op: dict, refuse: Callable[[dict], NoReturn], *, is_new: bool = False) -> int:
    """Save the agent's write as a change of the request's user, and answer the sheet's rev after it.

    The browser's code turns it into a change; when someone else's change is in its way, it does so again on the newest
    sheet. `refuse` raises what the code refuses. In a sheet that `is_new`, the first tab added is the empty one it has.
    """
    user = frappe.session.user
    browser = saves.start_session(doc.id, frappe.generate_hash(length=32), user)
    for tried in range(TRIES):
        current = rows.load_doc(doc.id) or doc
        rev, answer = ask(doc.id, "write", write=op, browser=browser, isNew=is_new)
        if answer.get("refused"):
            refuse(answer["refused"])

        if not answer["ops"]:
            return rev

        change = {"v": 1, "frame": rev, "batch": 1, "ops": answer["ops"]}
        push = {
            "lineage": current.lineage,
            "epoch": int(current.epoch),
            "apply": int(current.apply_version),
            "session": browser,
            "changes": [{"seq": 1, "tries": tried, "change": change}],
        }
        [saved] = saves.push_changes(doc.id, saves.read_push(orjson.dumps(push)), user)["answers"]
        if "rev" in saved:
            followups.touch(doc.node)
            return saved["rev"]

        if saved["refused"] not in PASSING:
            raise Refused(saved["refused"])

    raise Busy
