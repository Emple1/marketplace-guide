"""После сборки: python tools/test_processes.py"""
import json
import unittest
from pathlib import Path

from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parents[1]
WEB = ROOT / "dist" / "web"


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


class ProcessTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.page = BeautifulSoup((WEB / "index.html").read_text(encoding="utf-8"), "html.parser")
        cls.tasks = json.loads(cls.page.select_one("#tasksData").string)
        cls.heads = {h["id"]: h["data-title"] for h in cls.page.select("#content :is(h1,h2,h3)[id]")}
        cls.images = cls.page.select("#content img")

    def test_instruction_stays_separate(self):
        self.assertIsNone(self.page.select_one("#content #tasks, #content [data-kind=process], #toc #tasks"))
        self.assertFalse(self.page.select_one("#tasks").has_attr("open"))
        self.assertIsNone(self.page.select_one("#content [data-num]"))
        index = read(WEB / "sections.json")
        self.assertEqual(list(self.heads), [s["id"] for s in index])
        stats = read(WEB / "stats.json")
        self.assertEqual(stats["headings"], len(index))
        self.assertEqual(stats["images"], len(self.images))
        self.assertTrue(set(self.heads).isdisjoint(t["id"] for t in self.tasks))

    def test_links(self):
        source = read(ROOT / "processes.json")["processes"]
        self.assertEqual([t["id"] for t in source], [t["id"] for t in self.tasks[:len(source)]])
        for task in self.tasks[len(source):]:
            self.assertTrue(task["from_doc"])
            self.assertEqual(list(task["buttons"]), task["ref"])
            self.assertTrue(set(task["ref"]).issubset(self.heads))
            self.assertTrue(task["steps"])
        for task, original in zip(self.tasks, source):
            with self.subTest(task=task["id"]):
                self.assertEqual(task["ref"], [link["id"] for link in original["ref"]])
                for link in original["ref"]:
                    self.assertEqual(self.heads[link["id"]], link["title"])
                self.assertTrue(set(task["related"]).issubset(t["id"] for t in self.tasks))

    def test_section_buttons(self):
        labels = set()
        for task, src in zip(self.tasks, read(ROOT / "processes.json")["processes"]):
            with self.subTest(task=task["id"]):
                expected = {r["id"]: r["button"] for r in src["ref"] if "button" in r}
                self.assertTrue(expected)
                if task.get("from_doc"):
                    self.assertTrue(expected.items() <= task["buttons"].items())
                else:
                    self.assertEqual(task["buttons"], expected)
                for section, label in expected.items():
                    self.assertIn(section, self.heads)
                    self.assertTrue(label.strip())
                    self.assertNotIn((section, label), labels)
                    labels.add((section, label))

    def test_illustrations(self):
        for task, original in zip(self.tasks, read(ROOT / "processes.json")["processes"]):
            with self.subTest(task=task["id"]):
                if task.get("from_doc"):
                    self.assertTrue(task["steps"])
                    continue
                self.assertEqual(len(task["steps"]), len(original["steps"]))
                for step, src in zip(task["steps"], original["steps"]):
                    if "screen" in src:
                        img = self.images[step["image"]]
                        self.assertEqual(img.find_previous(["h1", "h2", "h3"])["id"], src["screen"]["ref"])
                        self.assertEqual(step["caption"], src["screen"]["caption"])
                        self.assertTrue((WEB / img["data-src"]).is_file())


if __name__ == "__main__":
    unittest.main()
