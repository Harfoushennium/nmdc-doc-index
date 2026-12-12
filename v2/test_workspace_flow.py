"""Workspace isolation and native delivery regression checks."""
import hashlib
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from v2.launcher import App


class WorkspaceTests(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.app=App(self.root/"workspace",native_host=True)
        self.addCleanup(self.app.lock.close)
        self.addCleanup(self.app.invalidate)

    def test_fresh_search_restores_previous_selection(self):
        app=self.app
        folder=self.root/"DATA"
        folder.mkdir()
        app.mutate_source_roots({"action":"add","selected_path":str(folder)})
        with patch.object(app,"approved",return_value={"run_id":"verified","records":[]}):
            app.set_workflow_mode({"mode":"new"})
            self.assertEqual(app.list_source_roots(),[])
            stages=app.workflow_state()["stages"]
            self.assertFalse(any(s["accessible"] for s in stages[1:4]))
            self.assertEqual(stages[4]["status"],"faded")
            app.set_workflow_mode({"mode":"update"})
            self.assertEqual(app.source(),folder.resolve())

    def test_history_filters_order_formula_guard_and_native_receipt(self):
        app=self.app
        rows=[{"operation":"First"},{"operation":"Second","description":" =1+2"}]
        body={"indices":[1],"displayed":[["","Second",""," =1+2","","",""]]}
        with patch.object(app,"history_entries",return_value=rows):
            data=app.export_history(body)
            self.assertIn(b"' =1+2",data)
            self.assertNotIn(b"First",data)
            self.assertIn(hashlib.sha256(data).hexdigest(),app.pending_exports)
            target=self.root/"history.csv"
            target.write_bytes(data)
            self.assertTrue(app.register_export_delivery({"path":str(target)})["recorded"])
            rows.reverse()
            with self.assertRaises(ValueError):
                app.export_history(body)
