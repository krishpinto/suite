import uuid
from unittest.mock import patch

import frappe
from frappe.tests import IntegrationTestCase

from suite import drive
from suite.content import Refusal
from suite.sheets import content as sheets_content
from suite.sheets.drive import SPEC, docname_for_node
from suite.sheets.sync import copy_jobs, places, rows, starts, versions
from suite.sheets.sync.tables import COLUMNS, DOC_TABLE
from suite.sheets.sync.tests.support import OpenSheet, typed
from suite.sheets.sync.tests.test_copy_jobs import HAS_NODE
from suite.tests.utils import ensure_user

OWNER = "sheets-drive-owner@example.com"


class TestDriveActions(OpenSheet, IntegrationTestCase):
    """What Drive does with a sheet on the new sync, each time with an edit that no saved copy holds yet."""

    def setUp(self):
        super().setUp()
        if not HAS_NODE:
            self.skipTest("needs Node and the built Sheets converter")

        ensure_user(OWNER)
        sheets_content.turn_on()
        frappe.set_user(OWNER)
        self.addCleanup(frappe.set_user, "Administrator")
        for started in (
            patch.dict(frappe.local.conf, sheets_new_sync="new"),
            patch.object(places, "request_calculation"),
        ):
            started.start()
            self.addCleanup(started.stop)

        self.home = drive.personal_root_for(OWNER) or drive.ensure_personal_root(OWNER)
        self.node = drive.create_document(self.home, f"Drive {uuid.uuid4().hex[:8]}", content_doctype="Sheet")
        frappe.db.commit()
        self.doc_id = rows.find_doc(self.node).id
        self.start_session()
        self.save(typed(A1="copied"))
        copy_jobs.make_copy(self.doc_id)
        self.save(typed(A2="later"))

    def use(self, node: str) -> None:
        """Go on with another sheet."""
        self.node, self.doc_id = node, rows.find_doc(node).id
        copy_jobs.make_copy(self.doc_id)

    def test_a_copy_has_the_newest_edits_and_goes_its_own_way(self):
        original = self.node
        copied = drive.copy(self.node, self.home, title=f"Copy {uuid.uuid4().hex[:8]}")
        frappe.db.commit()
        self.save(typed(A1="only in the original"))

        self.use(copied)

        self.assertEqual(self.texts(), {"0.1": ["copied"], "0.2": ["later"]})
        session = self.session
        self.start_session()
        self.assertGreater(self.session, session, "a browser number isn't used again in a copy")
        self.save(typed(A1="only in the copy"))
        self.use(original)
        self.assertEqual(self.texts(), {"0.1": ["only in the original"], "0.2": ["later"]})

    def test_a_version_is_restored_by_loading_it(self):
        seq = drive.take_version(self.node, kind="milestone", label="Before")
        frappe.db.commit()
        self.save(typed(A1="", A2="", A3="after"))
        self.assertIsNone(versions.loadable_rev(self.node, seq))
        [method, version] = places.request_calculation.call_args.args
        frappe.get_attr(method)(version)
        frappe.db.commit()

        self.assertEqual(self.save({"op": "load", "rev": versions.loadable_rev(self.node, seq)})["rev"], 4)

        copy_jobs.make_copy(self.doc_id)
        self.assertEqual(self.texts(), {"0.1": ["copied"], "0.2": ["later"]})

    def test_a_version_can_start_a_new_copy(self):
        seq = drive.take_version(self.node, kind="milestone", label="Before")
        frappe.db.commit()
        self.save(typed(A1="", A2="", A3="after"))
        source = self.node
        copied = drive.copy(source, self.home, title=f"Copy {uuid.uuid4().hex[:8]}")
        frappe.db.commit()

        versions.start_from_version(copied, source, seq)

        self.use(copied)
        self.assertEqual(self.texts(), {"0.1": ["copied"], "0.2": ["later"]})
        self.start_session()
        with self.assertRaises(Refusal):
            versions.start_from_version(copied, source, seq)

    def test_purging_a_sheet_deletes_everything_it_had(self):
        with patch.object(frappe, "enqueue") as queued:
            SPEC.on_purge(docname_for_node(self.node))

        frappe.db.commit()
        [call] = [call for call in queued.call_args_list if call.args == (starts.DELETE_PURGED,)]
        starts.delete_purged(call.kwargs["doc_id"])

        for name in COLUMNS:
            key = "id" if name == DOC_TABLE else "doc_id"
            self.assertFalse(frappe.db.sql(f"SELECT 1 FROM `{name}` WHERE `{key}` = %s", self.doc_id), name)
