from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import tkinter as tk
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from site_apps.central.src.tk_startup import create_root


class StartupTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.script = Path(folder.name) / 'classicTheme.tcl'
        self.failure = tk.TclError(
            f"""Can't find a usable tk.tcl\ncouldn't read file "{self.script}": no such file or directory""")

    def test_transient_lookup_retries_once(self):
        self.script.touch()
        window = object()
        init = self.script.with_name('init.tcl')
        init.touch()
        init_failure = tk.TclError(f"""Can't find a usable init.tcl\ncouldn't read file "{init}": No error""")
        for failure in (self.failure, init_failure):
            with patch.object(tk, 'Tk', side_effect=[failure, window]) as start:
                self.assertIs(create_root(), window)
                self.assertEqual(start.call_count, 2)

    def test_missing_script_and_other_errors_propagate_immediately(self):
        for error in (self.failure, tk.TclError('no display')):
            with patch.object(tk, 'Tk', side_effect=error) as start:
                with self.assertRaises(tk.TclError):
                    create_root()
                start.assert_called_once_with()

    def test_persistent_error_propagates_after_second_attempt(self):
        self.script.touch()
        with patch.object(tk, 'Tk', side_effect=self.failure) as start:
            with self.assertRaises(tk.TclError):
                create_root()
            self.assertEqual(start.call_count, 2)
