"""Regression coverage for the inspection workspace, using only synthetic data."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

import storage
import user_admin
from access_control import set_actor


class WorkspaceUITests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        for override in (
            patch.object(storage, "DATA_DIR", folder),
            patch.object(storage, "DB_PATH", folder / "workspace.db"),
            patch.object(storage, "BUNDLED_DATA_DIR", folder / "empty"),
            patch.object(user_admin, "bootstrap_from_environment", return_value=None),
        ):
            override.start()
            self.addCleanup(override.stop)
        self.addCleanup(set_actor)
        storage.init_db()
        self.uid = storage.register_user("Testbeheerder", "beheer@example.test", "TestWorkspace123!")
        with storage.connect() as con:
            con.execute("UPDATE users SET role='admin', is_active=1 WHERE id=?", (self.uid,))
        set_actor(self.uid, storage.get_user(self.uid)["session_version"])
        self.pid = storage.create_project("Voorbeeldproject", "Test", "P1", "", self.uid)

    def open_app(self, uid=None):
        uid = uid or self.uid
        at = AppTest.from_file(str(Path(__file__).with_name("app.py")), default_timeout=20)
        at.session_state["user_id"] = uid
        at.session_state["auth_session_version"] = storage.get_user(uid)["session_version"]
        self.run_app(at)
        return at

    def run_app(self, at):
        at.run()
        self.assertFalse(at.exception)
        self.assertFalse(at.error, [item.value for item in at.error])

    def click(self, at, *, key=None, label=None):
        button = at.button(key=key) if key else next(b for b in at.button if b.label == label)
        self.assertFalse(button.disabled, key or label)
        button.click()
        self.run_app(at)

    def assert_list(self, at, level, *ids):
        actions = {"project": "Nieuw project", "complex": "Nieuw complex", "report": "Nieuw rapport"}
        labels = {b.label for b in at.button}
        self.assertEqual(labels.intersection(actions.values()), {actions[level]})
        self.assertTrue(labels.isdisjoint({"Project aanmaken", "Complex aanmaken", "Rapport aanmaken",
                                           "Nieuwe bevinding", "Bevinding toevoegen"}))
        self.assertFalse(any(w.label in ("Projectnaam", "Complexnaam", "Rapportnaam") for w in at.text_input))
        self.assertFalse(any(r.key == "workspace_area" for r in at.radio))
        row_keys = {b.key for b in at.button if (b.key or "").startswith(
            ("open_project_", "open_complex_", "open_report_")
        )}
        self.assertEqual(row_keys, {f"open_{level}_{item_id}" for item_id in ids})

    def open_report(self, at, cid, rid):
        for key in (f"open_project_{self.pid}", f"open_complex_{cid}", f"open_report_{rid}"):
            self.click(at, key=key)
        self.assertEqual(at.session_state["selected_report_id"], rid)
        self.assertEqual(at.session_state["report_navigation"], "Dashboard")
        self.assertFalse(any((b.key or "").startswith(("open_project_", "open_complex_", "open_report_"))
                             for b in at.button))

    def navigate(self, at, section):
        at.session_state["navigate_to"] = section
        self.run_app(at)
        self.assertEqual(at.session_state["report_navigation"], section)
        self.assertNotIn("navigate_to", at.session_state)

    def create_complex(self):
        return storage.create_complex(self.pid, "Voorbeeldcomplex", "C1", "", "", "", self.uid)

    def create_report(self, cid, name):
        rid = storage.create_report(cid, name, self.uid)
        data = storage.load_report(rid)
        data.update(status=f"Status {name}", woonvorm=f"Woonvorm {name}")
        storage.save_report(rid, data, self.uid)
        return rid

    def test_new_items_open_only_their_own_form_and_advance_one_level(self):
        at = self.open_app()
        self.assert_list(at, "project", self.pid)
        steps = (
            ("Nieuw project", "Projectnaam", "Extra project", "Project aanmaken", "complex"),
            ("Nieuw complex", "Complexnaam", "Extra complex", "Complex aanmaken", "report"),
            ("Nieuw rapport", "Rapportnaam", "Extra rapport", "Rapport aanmaken", None),
        )
        for action, field, name, submit, next_level in steps:
            self.click(at, label=action)
            visible = {w.label for w in at.text_input}
            self.assertEqual(visible.intersection({"Projectnaam", "Complexnaam", "Rapportnaam"}), {field})
            next(w for w in at.text_input if w.label == field).set_value(name)
            self.click(at, label=submit)
            if next_level:
                self.assert_list(at, next_level)
        pid = at.session_state["selected_project_id"]
        cid = at.session_state["selected_complex_id"]
        rid = at.session_state["selected_report_id"]
        self.assertNotEqual(pid, self.pid)
        self.assertEqual(storage.load_project(pid)["name"], "Extra project")
        self.assertEqual(storage.load_complex(cid)["project_id"], pid)
        self.assertEqual(storage.load_complex(cid)["name"], "Extra complex")
        self.assertEqual(storage.load_report(rid)["complex_id"], cid)
        self.assertEqual(storage.load_report(rid)["title"], "Extra rapport")
        self.assertTrue(any(b.label == "Nieuwe bevinding" and not b.disabled for b in at.button))

    def test_drill_down_and_breadcrumbs_show_only_the_chosen_branch(self):
        cid = self.create_complex()
        rid = self.create_report(cid, "Voorbeeldrapport")
        other = storage.create_project("Ander project", "", "", "", self.uid)
        other_site = storage.create_complex(other, "Andere locatie", "", "", "", "", self.uid)
        self.create_report(other_site, "Ander rapport")
        at = self.open_app()
        self.assert_list(at, "project", self.pid, other)
        self.click(at, key=f"open_project_{self.pid}")
        self.assert_list(at, "complex", cid)
        self.click(at, key=f"open_complex_{cid}")
        self.assert_list(at, "report", rid)
        self.click(at, key=f"open_report_{rid}")
        self.assertEqual(at.session_state["report_navigation"], "Dashboard")
        self.click(at, key="back_level_2")
        self.assert_list(at, "report", rid)
        self.click(at, key="back_level_1")
        self.assert_list(at, "complex", cid)
        self.click(at, key="back_level_0")
        self.assert_list(at, "project", self.pid, other)
        self.click(at, key=f"open_project_{other}")
        self.assert_list(at, "complex", other_site)

    def test_navigation_keeps_inspection_context(self):
        cid = self.create_complex()
        rid = self.create_report(cid, "Controle")
        at = self.open_app()
        self.open_report(at, cid, rid)
        for section in (
            "Project & complex", "Rapportgegevens", "Algemene gegevens", "Situatie",
            "Tekeningen", "Inspectie", "Bevindingen", "Rapport", "Dashboard",
        ):
            with self.subTest(section=section):
                self.navigate(at, section)
                self.assertEqual(at.session_state["selected_project_id"], self.pid)
                self.assertEqual(at.session_state["selected_complex_id"], cid)
                self.assertEqual(at.session_state["selected_report_id"], rid)

    def test_switch_report_reloads_custom_values_and_discards_old_exports(self):
        cid = self.create_complex()
        first = self.create_report(cid, "Noord")
        second = self.create_report(cid, "Zuid")
        at = self.open_app()
        self.open_report(at, cid, first)
        self.navigate(at, "Rapportgegevens")
        self.assertEqual(next(w.value for w in at.selectbox if w.label == "Status"), "Status Noord")
        self.navigate(at, "Algemene gegevens")
        self.assertEqual(next(w.value for w in at.selectbox if w.label == "Woonvorm"), "Woonvorm Noord")
        self.navigate(at, "Rapport")
        self.click(at, label="Word-rapport voorbereiden")
        self.click(at, label="Kostenraming voorbereiden")
        self.assertTrue(at.session_state["report_bytes"])
        self.assertTrue(at.session_state["cost_estimate_bytes"])
        self.click(at, key="back_level_2")
        self.assert_list(at, "report", first, second)
        self.click(at, key=f"open_report_{second}")
        self.assertEqual(at.session_state["selected_report_id"], second)
        self.assertEqual(at.session_state["report_navigation"], "Dashboard")
        for key in ("report_bytes", "cost_estimate_bytes", "drawing_location"):
            self.assertNotIn(key, at.session_state)
        self.navigate(at, "Algemene gegevens")
        self.assertEqual(next(w.value for w in at.selectbox if w.label == "Woonvorm"), "Woonvorm Zuid")
        self.navigate(at, "Rapportgegevens")
        self.assertEqual(next(w.value for w in at.selectbox if w.label == "Status"), "Status Zuid")

    def test_reader_cannot_start_finding_or_export(self):
        cid = self.create_complex()
        rid = self.create_report(cid, "Alleen lezen")
        reader = storage.register_user("Lezer", "lezer@example.test", "TestReader123!")
        user_admin.update_user(reader, "lezer", True, False)
        user_admin.assign_project(self.pid, reader, "lezer", {})
        at = self.open_app(reader)
        self.open_report(at, cid, rid)
        for section in ("Dashboard", "Inspectie", "Bevindingen", "Rapport"):
            with self.subTest(section=section):
                self.navigate(at, section)
                labels = {button.label for button in at.button}
                self.assertNotIn("Nieuwe bevinding", labels)
                self.assertNotIn("Bevinding toevoegen", labels)
                self.assertNotIn("Word-rapport voorbereiden", labels)
                self.assertNotIn("Kostenraming voorbereiden", labels)


if __name__ == "__main__":
    unittest.main()
