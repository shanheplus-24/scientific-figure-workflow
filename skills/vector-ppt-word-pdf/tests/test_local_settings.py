"""Exercise private settings from a temporary installation, without touching the user's files."""
import json
import os
from pathlib import Path
import runpy
import shutil
import tempfile
import unittest
from unittest.mock import patch


class LocalSettings(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        source = Path(__file__).resolve().parents[2]
        self.settings = self.root / "skill-profiles" / "scientific-figure-workflow"
        self.settings.mkdir(parents=True)
        self.scripts = []
        for rel in ("vector-ppt-word-pdf/scripts/house_profile.py", "nature-figure/scripts/house_layout.py"):
            target = self.root / "skills" / rel
            target.parent.mkdir(parents=True)
            shutil.copyfile(source / rel, target)
            self.scripts.append(target)
        env = patch.dict(os.environ)
        env.start()
        self.addCleanup(env.stop)
        for key in ("SCIENTIFIC_FIGURE_PROFILES", "NATURE_FIGURE_GRAPHIK_DIR", "NATURE_FIGURE_MATH_FONT"):
            os.environ.pop(key, None)

    def test_external_profile_and_explicit_precedence(self):
        builtin = self.scripts[0].parents[1] / "profiles"
        builtin.mkdir()
        (builtin / "default.json").write_text('{"label":"built-in"}')
        (self.settings / "default.json").write_text('{"label":"private"}')
        (self.settings / "sample.json").write_text('{"extends":"default","x":1}')
        load = runpy.run_path(str(self.scripts[0]))["load_profile"]
        self.assertEqual(load("sample"), {"extends":"default", "label":"built-in", "x":1})
        os.environ["SCIENTIFIC_FIGURE_PROFILES"] = str(self.root)
        (self.root / "sample.json").write_text('{"x":2}')
        self.assertEqual(load("sample"), {"x":2})
        self.assertEqual(load()["label"], "built-in")

    def test_font_paths_and_overrides(self):
        path = self.settings / "fonts.json"
        path.write_text(json.dumps({"graphik_dir": str(self.root), "math_font": str(self.root / "math.ttf")}))
        module = runpy.run_path(str(self.scripts[1]))
        self.assertEqual(module["GRAPHIK_DIR"], self.root)
        self.assertEqual(module["MATH_FONT_FILE"], self.root / "math.ttf")
        os.environ["NATURE_FIGURE_GRAPHIK_DIR"] = str(self.settings)
        self.assertEqual(runpy.run_path(str(self.scripts[1]))["GRAPHIK_DIR"], self.settings)
        path.write_text('{"math_font":"relative.ttf"}')
        with self.assertRaises(ValueError):
            runpy.run_path(str(self.scripts[1]))
