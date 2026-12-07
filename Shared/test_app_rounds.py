import queue
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch
from urllib.request import urlopen

from Excel.app import ExcelCheckerApp
from Word.app import WordCheckerApp


class Variable:
    def __init__(self, value=""):
        self.value = value

    def get(self):
        return self.value

    def set(self, value):
        self.value = value


class ImmediateThread:
    def __init__(self, target, args=(), daemon=None):
        self.target = target
        self.args = args

    def start(self):
        self.target(*self.args)


class AppRoundsTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary_directory.name)

    def tearDown(self):
        self.temporary_directory.cleanup()

    def app(self, app_class):
        app = app_class.__new__(app_class)
        app.root = Mock()
        app.messages = queue.Queue()
        app.report_server = None
        app.report_server_folder = None
        app.report_server_thread = None
        app.reference = Variable()
        app.students = Variable()
        app.output = Variable()
        app.class_name = Variable()
        app._automatic_output = None
        app.filename_suffix = Variable()
        app.status = Variable()
        app.scoring_vars = {}
        app.run_button = Mock()
        app.server_button = Mock()
        app.progress = Mock()
        return app

    def test_selecting_new_class_updates_only_automatic_output_folder(self):
        for app_class, module, name in (
            (WordCheckerApp, "Word.app", "Word_Checker_rapporten"),
            (ExcelCheckerApp, "Excel.app", "Excel_Checker_rapporten"),
        ):
            with self.subTest(app=app_class.__name__):
                app = self.app(app_class)
                first, second, third = (self.root / item for item in ("a", "b", "c"))
                with patch(f"{module}.filedialog.askdirectory", side_effect=[
                    str(first), str(second), str(third),
                ]):
                    app._choose_students()
                    self.assertEqual(app.output.get(), str(first / name))
                    app._choose_students()
                    self.assertEqual(app.output.get(), str(second / name))
                    app.output.set(str(self.root / "zelf-gekozen"))
                    app._choose_students()
                    self.assertEqual(app.output.get(), str(self.root / "zelf-gekozen"))

    def test_class_name_selects_a_separate_automatic_report_folder(self):
        for app_class, module, product in (
            (WordCheckerApp, "Word.app", "Word"),
            (ExcelCheckerApp, "Excel.app", "Excel"),
        ):
            with self.subTest(app=app_class.__name__):
                app = self.app(app_class)
                students = self.root / app_class.__name__
                app.class_name.set("5A")
                with patch(f"{module}.filedialog.askdirectory", return_value=str(students)):
                    app._choose_students()
                self.assertEqual(
                    app.output.get(),
                    str(students / f"{product}_rapporten_5A"),
                )

                app.class_name.set("5B")
                app._update_automatic_output()
                self.assertEqual(
                    app.output.get(),
                    str(students / f"{product}_rapporten_5B"),
                )

                app.output.set(str(self.root / "aangepaste_rapportmap"))
                app.class_name.set("5C")
                app._update_automatic_output()
                self.assertEqual(app.output.get(), str(self.root / "aangepaste_rapportmap"))

    def test_two_comparisons_can_run_without_restart(self):
        for app_class, module, extension in (
            (WordCheckerApp, "Word.app", ".docx"),
            (ExcelCheckerApp, "Excel.app", ".xlsx"),
        ):
            with self.subTest(app=app_class.__name__):
                app = self.app(app_class)
                students = self.root / ("students" + extension)
                students.mkdir()
                reference = self.root / ("model" + extension)
                reference.touch()
                app.reference.set(str(reference))
                app.students.set(str(students))
                app.output.set(str(self.root / ("reports" + extension)))
                if app_class is WordCheckerApp:
                    style_patch = patch(f"{module}.reference_style_names", return_value=[])
                else:
                    style_patch = patch.object(app, "_reference_sheet_names", return_value=[])
                with style_patch, patch(f"{module}.threading.Thread", ImmediateThread), \
                        patch(f"{module}.check_folder", return_value=[]) as check:
                    app._start()
                    app._poll_messages()
                    app._start()
                    app._poll_messages()
                self.assertEqual(check.call_count, 2)
                self.assertEqual(app.run_button.configure.call_args_list[-1].kwargs["state"], "normal")
                self.assertEqual(app.server_button.configure.call_args_list[-1].kwargs["state"], "normal")

    def test_existing_reports_require_confirmation_before_comparison(self):
        for app_class, module, extension in (
            (WordCheckerApp, "Word.app", ".docx"),
            (ExcelCheckerApp, "Excel.app", ".xlsx"),
        ):
            with self.subTest(app=app_class.__name__):
                app = self.app(app_class)
                reference = self.root / ("model" + extension)
                reference.touch()
                app.reference.set(str(reference))
                app.students.set(str(self.root))
                app.output.set(str(self.root))
                (self.root / "old.html").touch()
                if app_class is WordCheckerApp:
                    style_patch = patch(f"{module}.reference_style_names", return_value=[])
                else:
                    style_patch = patch.object(app, "_reference_sheet_names", return_value=[])
                with style_patch, patch(f"{module}.messagebox.askyesno", return_value=False), \
                        patch(f"{module}.check_folder") as check:
                    app._start()
                check.assert_not_called()
                (self.root / "old.html").unlink()

    def test_report_viewer_switches_folders_and_ignores_stale_shutdown(self):
        for app_class, module in (
            (WordCheckerApp, "Word.app"),
            (ExcelCheckerApp, "Excel.app"),
        ):
            with self.subTest(app=app_class.__name__):
                app = self.app(app_class)
                first = self.root / (app_class.__name__ + "1")
                second = self.root / (app_class.__name__ + "2")
                first.mkdir()
                second.mkdir()
                (first / "eerste.html").write_text("eerste", encoding="utf-8")
                (second / "tweede.html").write_text("tweede", encoding="utf-8")
                try:
                    with patch(f"{module}.webbrowser.open", return_value=True), \
                            patch(f"{module}.messagebox.askyesno", return_value=True):
                        app.output.set(str(first))
                        app._start_report_server()
                        old_server = app.report_server
                        with urlopen(f"http://127.0.0.1:{old_server.server_port}/") as response:
                            self.assertIn("eerste", response.read().decode("utf-8"))
                        app.output.set(str(second))
                        app._start_report_server()
                        new_server = app.report_server
                        self.assertIsNot(old_server, new_server)
                        with urlopen(f"http://127.0.0.1:{new_server.server_port}/") as response:
                            content = response.read().decode("utf-8")
                            self.assertIn("tweede", content)
                            self.assertNotIn("eerste", content)
                        app.messages.put(("server_stopped", old_server))
                        app._poll_messages()
                        self.assertIs(app.report_server, new_server)
                finally:
                    app._stop_report_server()

    def test_comparison_respects_confirmation_to_close_viewer(self):
        for app_class, module, extension in (
            (WordCheckerApp, "Word.app", ".docx"),
            (ExcelCheckerApp, "Excel.app", ".xlsx"),
        ):
            with self.subTest(app=app_class.__name__):
                app = self.app(app_class)
                reference = self.root / ("model" + extension)
                reference.touch()
                app.reference.set(str(reference))
                app.students.set(str(self.root))
                app.output.set(str(self.root / ("new-reports" + extension)))
                old_output = self.root / ("old-reports" + extension)
                old_output.mkdir()
                (old_output / "report.html").touch()
                app.output.set(str(old_output))
                with patch(f"{module}.webbrowser.open", return_value=True):
                    app._start_report_server()
                old_server = app.report_server
                app.output.set(str(self.root / ("new-reports" + extension)))
                if app_class is WordCheckerApp:
                    style_patch = patch(f"{module}.reference_style_names", return_value=[])
                else:
                    style_patch = patch.object(app, "_reference_sheet_names", return_value=[])
                try:
                    with style_patch, patch(f"{module}.messagebox.askyesno", side_effect=[False, True]), \
                            patch(f"{module}.check_folder", return_value=[]) as check:
                        app._start()
                        self.assertIs(app.report_server, old_server)
                        check.assert_not_called()
                        with patch(f"{module}.threading.Thread", ImmediateThread):
                            app._start()
                        self.assertIsNone(app.report_server)
                        check.assert_called_once()
                finally:
                    app._stop_report_server()


if __name__ == "__main__":
    unittest.main()
