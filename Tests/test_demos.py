"""Exercise the gallery generator against an isolated, editable shader library."""

import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class DemoTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.readme = self.root / "README.md"
        self.original = b"Before\r\n<!-- demos:start -->\r\n<!-- demos:end -->\r\nAfter\r\n"
        self.readme.write_bytes(self.original)
        shutil.copytree(ROOT / "tools/demos", self.root / "tools/demos")
        library = self.root / "ShaderLibrary"
        library.mkdir()
        (library / "demo.vert").write_text("#version 120\nvoid main(){gl_Position=gl_Vertex;}")
        self.fragment = library / "demo.frag"
        self.fragment.write_text(
            "#version 120\nuniform int uSheetMode; uniform float uProgress;\n"
            "void main(){gl_FragColor=vec4(0.5,0.,0.,1.)*uProgress*float(uSheetMode);}"
        )
        shader = {"id": "effect.example", "type": "program", "stages": [
            {"type": "fragment", "source": "demo.frag"},
            {"type": "vertex", "source": "demo.vert"},
        ]}
        self.manifest = library / "manifest.json"
        self.mappings = library / "effect-mappings.json"
        self.demos = self.root / "docs/demos"
        self.examples = self.root / "tools/demos/examples.json"
        self.settings = library / "render-settings.json"
        shutil.copyfile(ROOT / "ShaderLibrary/render-settings.json", self.settings)
        self.manifest.write_text(json.dumps({"shaders": [shader], "renderSettings": self.settings.name}))
        self.profiles = library / "resource-profiles.json"

    def map_functions(self, *names):
        self.mappings.write_text(json.dumps([
            {"FunctionName": name, "ShaderID": "effect.example"} for name in names
        ]))

    def generate(self, *args, success=True):
        result = subprocess.run(
            [sys.executable, "-B", self.root / "tools/demos/generate.py", *args],
            capture_output=True, text=True,
        )
        self.assertEqual(result.returncode == 0, success, result.stdout + result.stderr)
        return result

    def test_add_change_and_remove(self):
        self.map_functions("min", "NEW.FUNC")
        self.generate("--check", success=False)
        self.assertEqual(self.readme.read_bytes(), self.original)
        self.assertFalse(self.demos.exists())
        self.generate()
        text = self.readme.read_bytes()
        self.assertTrue(text.startswith(b"Before\r\n<!-- demos:start -->\r\n"))
        self.assertTrue(text.endswith(b"\r\n<!-- demos:end -->\r\nAfter\r\n"))
        self.assertIn(b"**NEW.FUNC**", text)
        self.assertNotIn(b"<details>", text)
        self.assertIn(b"ShaderLibrary/demo.frag", text)
        image = self.demos / "min.webp"
        old = image.read_bytes()
        self.assertEqual(old[8:12], b"WEBP")
        self.assertGreater(old.count(b"ANMF"), 1)
        self.assertNotEqual(old, (self.demos / "new.func.webp").read_bytes())
        self.generate("--check")
        self.fragment.write_text(self.fragment.read_text().replace("0.5", "0.8"))
        self.generate()
        self.assertNotEqual(old, image.read_bytes())
        self.assertEqual(text, self.readme.read_bytes())
        other = self.demos / "manual.webp"
        other.write_bytes(b"untouched")
        self.map_functions("MIN")
        self.generate()
        self.assertNotIn("NEW.FUNC", self.readme.read_text())
        self.assertFalse((self.demos / "new.func.webp").exists())
        self.assertEqual(other.read_bytes(), b"untouched")

    def test_only_first_pair_is_visible(self):
        self.map_functions("MAX", "IF", "AVERAGE", "SUM", "MIN")
        self.generate()
        visible, more = self.readme.read_text().split("<details>")
        folded, after = more.split("</details>")
        self.assertLess(visible.index("**SUM**"), visible.index("**IF**"))
        self.assertEqual(visible.count(".webp)"), 2)
        self.assertIn("<summary>More demos (3) / ほかの関数デモを見る（3件）</summary>\n\n|", folded)
        self.assertEqual(folded.count(".webp)"), 3)
        for name in ("MAX", "AVERAGE", "MIN"):
            self.assertIn(f"**{name}**", folded)
        self.assertTrue(after.startswith("\n\n<!-- demos:end -->"))
        self.map_functions("SUM", "IF")
        self.generate()
        self.assertNotIn("<details>", self.readme.read_text())
        self.assertFalse((self.demos / "min.webp").exists())

    def test_invalid_inputs_leave_gallery_intact(self):
        self.map_functions("MIN", " min ")
        self.assertIn("duplicate function", self.generate(success=False).stderr)
        self.map_functions("MIN")
        self.fragment.write_text("invalid GLSL")
        self.assertIn("demo.frag", self.generate(success=False).stderr)
        self.assertEqual(self.readme.read_bytes(), self.original)
        self.assertFalse(self.demos.exists())
        self.readme.write_text("No markers")
        self.assertIn("demo markers", self.generate(success=False).stderr)
        self.assertEqual(self.readme.read_text(), "No markers")

    def test_description_comes_from_the_shared_shader(self):
        self.map_functions("MIN", "NEW.FUNC")
        self.generate()
        self.assertIn("MIN — Effect preview / エフェクトのプレビュー", self.readme.read_text())
        before = (self.demos / "min.webp").read_bytes()
        data = json.loads(self.manifest.read_text())
        shader = data["shaders"][0]
        shader["description"] = " Ice crystals / 氷の結晶\n [A] | B "
        self.manifest.write_text(json.dumps(data))
        self.generate()
        for name in ("MIN", "NEW.FUNC"):
            self.assertIn(rf"{name} — Ice crystals / 氷の結晶 \[A\] \| B", self.readme.read_text())
        self.assertEqual((self.demos / "min.webp").read_bytes(), before)
        shader["description"] = " \n "
        self.manifest.write_text(json.dumps(data))
        self.generate()
        self.assertIn("NEW.FUNC — Effect preview / エフェクトのプレビュー", self.readme.read_text())
        shader["description"] = 4
        self.manifest.write_text(json.dumps(data))
        self.assertIn("text description", self.generate(success=False).stderr)

    def test_new_function_example_can_be_supplied_in_json(self):
        self.map_functions("NEW.FUNC")
        self.generate()
        image = self.demos / "new.func.webp"
        before = image.read_bytes()
        self.examples.write_text(json.dumps({"NEW.FUNC": {"args": "A1", "input": 9, "result": 3}}))
        self.generate()
        self.assertNotEqual(before, image.read_bytes())
        self.generate("--check")

    def test_profile_and_compact_shader_keep_the_same_demo(self):
        self.map_functions("NEW.FUNC")
        self.generate()
        manifest = json.loads(self.manifest.read_text())
        shader = manifest["shaders"][0]
        shader["resourceProfile"] = "simple"
        self.profiles.write_text(json.dumps({"simple": {
            "vertex": "demo.vert", "resources": [{"name": "uSheetMode", "type": "uniform",
                                                  "binding": 0, "access": "read"}]
        }}))
        self.manifest.write_text(json.dumps(manifest))
        self.generate("--check")
        shader["fragment"] = "demo.frag"
        self.manifest.write_text(json.dumps(manifest))
        self.assertIn("single fragment", self.generate(success=False).stderr)
        del shader["stages"]
        self.manifest.write_text(json.dumps(manifest))
        self.generate("--check")
        shader["resourceProfile"] = "missing"
        self.manifest.write_text(json.dumps(manifest))
        self.assertIn("resource profile", self.generate(success=False).stderr)

    def test_custom_scenes_and_playback(self):
        self.map_functions("SUM", "MIN", "OTHER")
        options = {"frameCount": 5, "fps": 25, "maxEffects": 2, "sourceMargin": 12,
                   "spellFadeInEnd": 0.2, "spellFadeOutStart": 0.8}
        self.settings.write_text(json.dumps(options))
        effects = [{"function": "OTHER", "sources": ["A1"]}, {"function": "SUM", "sources": ["B1:B2"]}]
        example = {"featured": True, "image": "other-demo.webp", "formula": "=OTHER(A1,SUM(B1:B2))",
                   "spellName": "DEMO", "cells": {"B1": 3, "B2": 4}, "highlight": "A1",
                   "scenes": [{"cells": {"A1": x}, "result": x + 7, "effects": effects} for x in (1, 2)]}
        self.examples.write_text(json.dumps({"OTHER": example}))
        self.generate()
        self.assertLess(self.readme.read_text().index("**OTHER**"), self.readme.read_text().index("**SUM**"))
        image = self.root / "docs/other-demo.webp"
        before = image.read_bytes()
        self.assertEqual(before.count(b"ANMF"), 8)  # Two backgrounds and three samples each
        second = before.index(b"ANMF", before.index(b"ANMF") + 4)
        self.assertEqual(int.from_bytes(before[second + 20:second + 23], "little"), 80)
        self.settings.write_text(json.dumps(dict(options, maxEffects=1)))
        self.generate()
        self.assertNotEqual(before, image.read_bytes())
        self.settings.write_text(json.dumps(options))
        del example["spellName"]
        self.examples.write_text(json.dumps({"OTHER": example}))
        self.generate()
        self.assertNotEqual(before, image.read_bytes())

    def test_render_settings_are_required(self):
        self.map_functions("MIN")
        manifest = json.loads(self.manifest.read_text())
        del manifest["renderSettings"]
        self.manifest.write_text(json.dumps(manifest))
        self.assertIn("renderSettings", self.generate(success=False).stderr)
        manifest["renderSettings"] = "other.json"
        self.manifest.write_text(json.dumps(manifest))
        self.assertIn("renderSettings", self.generate(success=False).stderr)
        self.assertEqual(self.readme.read_bytes(), self.original)
        self.assertFalse(self.demos.exists())

    def test_bad_settings_or_scenes_do_not_publish(self):
        self.map_functions("MIN")
        options = json.loads((ROOT / "ShaderLibrary/render-settings.json").read_text())
        for change in ({"fps": 0}, {"frameCount": 2}, {"maxEffects": 1.5},
                       {"spellFadeInEnd": 0.8, "spellFadeOutStart": 0.4}, {"sourceMargin": -1}):
            self.settings.write_text(json.dumps({**options, **change}))
            self.generate(success=False)
        self.settings.write_text(json.dumps(options))
        for change in ({"bounds": [-2, 0, 560, 304]}, {"image": "../other.webp"},
                       {"effects": [{"function": "MIN", "sources": ["A1:A500"]}]},
                       {"effects": [{"function": "UNKNOWN", "sources": []}]}):
            self.examples.write_text(json.dumps({"MIN": {"args": "A1", "result": 3, **change}}))
            self.generate(success=False)
        self.assertEqual(self.readme.read_bytes(), self.original)
        self.assertFalse(self.demos.exists())

    def test_ranges_and_margin_change_the_render_area(self):
        self.map_functions("MIN")
        self.fragment.write_text(
            "#version 120\nuniform int uSheetMode; uniform int uSourceCount;\n"
            "void main(){gl_FragColor=vec4(.2,0.,0.,1.)*float(uSheetMode*uSourceCount)/4.;}"
        )
        options = {"frameCount": 3, "fps": 30, "maxEffects": 1, "sourceMargin": 12,
                   "spellFadeInEnd": 0.2, "spellFadeOutStart": 0.8}
        self.settings.write_text(json.dumps(options))
        example = {"args": "A1:B2", "result": 1, "cells": {"A1": 1, "B1": 2, "A2": 3, "B2": 4}}
        self.examples.write_text(json.dumps({"MIN": example}))
        self.generate()
        example["effects"] = [{"function": "MIN", "sources": ["A1:B2", "A1"]}]
        self.examples.write_text(json.dumps({"MIN": example}))
        self.generate("--check")
        self.settings.write_text(json.dumps(dict(options, sourceMargin=32)))
        self.assertIn("min.webp", self.generate("--check", success=False).stdout)


if __name__ == "__main__":
    unittest.main()
