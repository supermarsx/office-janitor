"""Verify the frozen bootstrap's output without loading the real application."""

import io
import os
import runpy
import sys
import types
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

_ENTRY = Path(__file__).resolve().parents[1] / "oj_entry.py"


class _Capture(io.StringIO):
    def __init__(self):
        super().__init__()
        self.flushes = 0

    def flush(self):
        self.flushes += 1
        super().flush()


class BootstrapOutputTests(TestCase):
    def _invoke(self, argv, *, debug=False, missing_main=False):
        package = types.ModuleType("office_janitor")
        package.__path__ = []
        modules = {"office_janitor": package}
        module_names = "version constants logging_ext elevation detect plan scrub ui main".split()
        for name in module_names:
            if name == "main" and missing_main:
                modules["office_janitor.main"] = None
                continue
            module = types.ModuleType(f"office_janitor.{name}")
            setattr(package, name, module)
            modules[module.__name__] = module

        def fake_main(*, start_time):
            del start_time
            print('{"status":"synthetic"}')
            return 0

        modules["office_janitor.version"].build_info = lambda: {"version": "fixture"}
        if not missing_main:
            modules["office_janitor.main"].main = fake_main
        out, err = _Capture(), _Capture()
        with (
            patch.dict(sys.modules, modules),
            patch.object(sys, "argv", [str(_ENTRY), *argv]),
            patch.object(sys, "_MEIPASS", "synthetic-bundle", create=True),
            patch.dict(os.environ, {"OFFICE_JANITOR_BOOTSTRAP_DEBUG": str(int(debug))}),
            redirect_stdout(out),
            redirect_stderr(err),
        ):
            if missing_main:
                with self.assertRaises(ImportError):
                    runpy.run_path(str(_ENTRY), run_name="__main__")
            else:
                with self.assertRaises(SystemExit) as caught:
                    runpy.run_path(str(_ENTRY), run_name="__main__")
                assert caught.exception.code == 0
        return out, err

    def test_quiet_invocations_do_not_flush_bootstrap_output(self):
        for argv in (
            ["--help"],
            ["--version"],
            ["diagnose", "--help"],
            ["diagnose", "--outlook-scan"],
        ):
            with self.subTest(argv=argv):
                out, err = self._invoke(argv)
                assert out.getvalue() == '{"status":"synthetic"}\n'
                assert not err.getvalue()
                assert out.flushes + err.flushes == 0

    def test_outlook_debug_progress_stays_off_stdout(self):
        out, err = self._invoke(["diagnose", "--outlook-scan"], debug=True)
        assert out.getvalue() == '{"status":"synthetic"}\n'
        assert "Pre-loading submodules" in err.getvalue()
        assert err.flushes > 0

    def test_other_invocations_keep_progress(self):
        out, _ = self._invoke([])
        assert "Pre-loading submodules" in out.getvalue()
        assert out.flushes > 0

    def test_quiet_bootstrap_still_reports_fatal_import_error(self):
        out, err = self._invoke(["--help"], missing_main=True)
        assert not out.getvalue()
        assert "FAILED" in err.getvalue()
        assert "office_janitor.main" in err.getvalue()
