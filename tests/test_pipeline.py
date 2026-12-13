"""Offline integration tests. Run from a clean checkout after npm ci."""
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "examples"
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
from check_pptx import check, load
from inspect_pptx import inspect, digest


class PipelineTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name) / "复刻 test"
        self.tmp.mkdir()
        self.target = self.tmp / "v1"
        self.layout = json.loads(load(EXAMPLE / "spec.json"))
        self.manifest = json.loads(load(EXAMPLE / "content.json"))

    def run_task(self, ok=True):
        for name, data in (("spec", self.layout), ("content", self.manifest)):
            (self.tmp / (name + ".json")).write_text(json.dumps(data), encoding="utf-8-sig")
        p = subprocess.run([sys.executable, SCRIPTS / "run_pipeline.py", "--no-render",
                            "--content", "content.json", "--spec", "spec.json", "--out", self.target],
                           cwd=self.tmp, capture_output=True)
        self.assertEqual(p.returncode == 0, ok, p.stdout + p.stderr)
        return self.target / "editable.pptx"

    def test_native_objects_and_revision_guard(self):
        deck = self.run_task()
        report = json.loads(load(self.target / "checks.json"))
        self.assertFalse(report["rendered"])
        self.assertEqual(report["slides"][0]["native"],
                         dict(text=7, shape=2, image=0, table=1, chart=1))
        self.assertEqual(report["slides"][1]["native"]["text"], 15)
        with ZipFile(deck) as z:
            self.assertTrue(any(n.endswith(".xlsx") for n in z.namelist()))
        original = digest(deck)
        self.run_task(ok=False)
        self.assertEqual(digest(deck), original)

    def test_missing_repeated_text_and_changed_cell(self):
        page = self.manifest["pages"][0]
        page["expectedText"].append(page["expectedText"][0])
        page["tables"][0][1][1] = "49"
        self.run_task(ok=False)
        self.assertEqual(len(json.loads(load(self.target / "checks.json"))["errors"]), 2)

    def test_chart_requires_verified_data(self):
        chart = next(o for o in self.layout["slides"][0]["objects"] if o["type"] == "chart")
        chart["dataReliable"] = "false"
        self.assertFalse(self.run_task(ok=False).exists())

    def test_image_containment_and_replay(self):
        shutil.copyfile(EXAMPLE / "slide-01.png", self.tmp / "figure.png")
        image = dict(type="image", path="figure.png", options=dict(x=2, y=2, w=2, h=2))
        title = dict(type="text", text="标题", options=dict(x=1, y=0.5, w=5, h=1))
        self.layout["slides"] = [dict(objects=[title, image])]
        self.manifest = dict(pages=[dict(expectedText=["标题"])])
        deck = self.run_task()
        bounds = inspect(deck)["slides"][0]["objects"][1]["bounds"]
        self.assertAlmostEqual(bounds["cy"], 1.125, places=4)
        self.assertTrue((self.target / "source" / "asset-1.png").is_file())
        image["options"] = dict(x=0, y=0, w=13.33333, h=7.5)
        self.target = self.tmp / "v2"
        self.assertFalse(self.run_task(ok=False).exists())

    def test_render_mismatch(self):
        render = self.tmp / "render-report.json"
        render.write_text(json.dumps(dict(sha256="0", slideCount=2, previews=[])), encoding="utf-8")
        result = check(EXAMPLE / "demo.pptx", self.manifest, render)
        self.assertFalse(result["passed"])
        self.assertEqual(len(result["errors"]), 2)

    def test_input_order_and_non_overwrite(self):
        command = ["node", SCRIPTS / "prepare.mjs", self.target,
                   EXAMPLE / "slide-02.png", EXAMPLE / "slide-01.png"]
        subprocess.run(command, cwd=self.tmp, check=True, capture_output=True)
        pages = json.loads(load(self.target / "content.json"))["pages"]
        self.assertEqual(pages[0]["sha256"], digest(EXAMPLE / "slide-02.png"))
        self.assertNotEqual(subprocess.run(command, cwd=self.tmp, capture_output=True).returncode, 0)


if __name__ == "__main__":
    unittest.main()
