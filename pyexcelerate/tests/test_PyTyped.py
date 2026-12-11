import importlib
import os
import shutil
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


class PyTypedTestCase(unittest.TestCase):
    def test_marker_is_in_the_package(self):
        self.assertTrue(os.path.isfile(os.path.join(ROOT, "pyexcelerate", "py.typed")))

    def test_wheel_ships_the_marker(self):
        # PEP 561: type checkers ignore the inline hints unless the wheel has py.typed.
        try:
            build_meta = importlib.import_module("setuptools.build_meta")
        except ImportError:
            self.skipTest("setuptools is not installed")
        if not os.path.isfile(os.path.join(ROOT, "pyproject.toml")):
            self.skipTest("not running from a source checkout")
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "src")
            shutil.copytree(
                ROOT,
                src,
                ignore=shutil.ignore_patterns(
                    ".git", ".venv", "build", "dist", "*.egg-info", "__pycache__"
                ),
            )
            out = os.path.join(tmp, "out")
            os.mkdir(out)
            cwd = os.getcwd()
            os.chdir(src)
            try:
                name = build_meta.build_wheel(out)
            finally:
                os.chdir(cwd)
            with zipfile.ZipFile(os.path.join(out, name)) as wheel:
                self.assertIn("pyexcelerate/py.typed", wheel.namelist())
