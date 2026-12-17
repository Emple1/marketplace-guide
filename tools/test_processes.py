"""После сборки: python tools/test_processes.py"""
import json
import unittest
from pathlib import Path
from urllib.parse import unquote

from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parents[1]
WEB = ROOT / "dist" / "web"


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


class ProcessTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.guide = read(ROOT / "processes.json")
        cls.page = BeautifulSoup((WEB / "index.html").read_text(encoding="utf-8"), "html.parser")
        cls.ids = {e["id"]: e for e in cls.page.select("[id]")}

    def test_links(self):
        self.assertEqual(len(self.ids), len(self.page.select("[id]")))
        for a in self.page.select('#content a[href^="#"]'):
            self.assertIn(unquote(a["href"][1:]), self.ids, a)
        for key in self.guide.get("legacy_links", {}).values():
            self.assertEqual(self.ids[key]["data-kind"], "process")

    def test_sections(self):
        index = read(WEB / "sections.json")
        headers = self.page.select("#content h1, #content h2, #content h3")
        self.assertEqual([s["id"] for s in index], [h["id"] for h in headers])
        self.assertEqual(len(headers), len({h["data-num"] for h in headers}))
        stats = read(WEB / "stats.json")
        self.assertEqual(stats["headings"], len(index))
        self.assertEqual(stats["images"], len(self.page.select("#content img")))

    def test_tasks(self):
        for item in self.guide["principles"] + self.guide["processes"]:
            with self.subTest(section=item["id"]):
                h = self.ids[item["id"]]
                self.assertEqual(h["data-title"], item["title"])
                body = h.find_next_sibling()
                targets = {a["href"][1:] for a in body.select(".related a")}
                for link in item["ref"]:
                    self.assertIn(link["id"], targets)
                    self.assertEqual(self.ids[link["id"]]["data-title"], link["title"])
                for key in item.get("related", []):
                    self.assertIn(key, targets)
                if "steps" not in item:
                    continue
                self.assertEqual(h.get("data-mp", "").split(), item["mp"])
                self.assertEqual(h["data-scheme"].split(), item["scheme"])
                self.assertEqual(len(body.select(".process-steps li")), len(item["steps"]))
                self.assertEqual(len(body.select("[data-screen]")),
                                 sum("screen" in step for step in item["steps"]))
                for btn in body.select("[data-screen]"):
                    img = self.ids[btn["data-screen"]]
                    self.assertTrue((WEB / img["data-src"]).is_file())


if __name__ == "__main__":
    unittest.main()
