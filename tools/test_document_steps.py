import contextlib
import io
import json
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from build import task_data


SECTION = '<h2 id="reprice" data-title="Репрайсер" data-mp="wb">Репрайсер</h2>'
EXISTING_TITLE = "Настроить автоматическое изменение цен"


def build_tasks(fragment):
    with contextlib.redirect_stdout(io.StringIO()):
        return json.loads(task_data(fragment))


class DocumentStepsTests(unittest.TestCase):
    def test_new_process_changes_with_list_and_disappears_when_removed(self):
        first = '<p>По шагам — Проверить условия</p><ol><li>Проверьте условия.</li></ol>'
        second = ('<p>По шагам — Проверить условия</p>'
                  '<ol><li>Выберите профиль.</li><li>Проверьте условия.</li></ol>')
        baseline = build_tasks(SECTION)
        new = build_tasks(SECTION + first)[-1]
        updated = build_tasks(SECTION + second)[-1]
        self.assertEqual(len(build_tasks(SECTION + first)), len(baseline) + 1)
        self.assertNotIn(new["id"], {task["id"] for task in baseline})
        self.assertEqual(new["id"], updated["id"])
        self.assertEqual(updated["buttons"], {"reprice": "Проверить условия"})
        self.assertEqual(updated["mp"], ["wb"])
        self.assertEqual(updated["steps"], [{"text": "Выберите профиль."}, {"text": "Проверьте условия."}])

    def test_existing_process_uses_document_list_without_repeating_old_steps(self):
        section = SECTION.replace('id="reprice"', 'id="репрайсер"')
        block = f'<p>По шагам — {EXISTING_TITLE}</p><ol><li>Проверьте условие.</li></ol>'
        tasks = build_tasks(section + block)
        current = next(task for task in tasks if task["id"] == "repricer")
        previous = next(task for task in build_tasks(section) if task["id"] == "repricer")
        self.assertEqual(len(tasks), len(build_tasks(section)))
        self.assertEqual(current["ref"], previous["ref"])
        self.assertEqual(current["buttons"], previous["buttons"])
        self.assertEqual(current["steps"], [{"text": "Проверьте условие."}])
        self.assertEqual(current["branches"], [])
        self.assertEqual(current["notes"], "")

    def test_unnamed_marker_uses_single_scenario(self):
        section = SECTION.replace('id="reprice"', 'id="репрайсер"')
        tasks = build_tasks(section + '<p><strong>По шагам</strong></p><ol><li>Проверьте настройки.</li></ol>')
        task = next(item for item in tasks if item["id"] == "repricer")
        self.assertEqual(task["steps"], [{"text": "Проверьте настройки."}])

    def test_malformed_block_does_not_publish_stale_data(self):
        with self.assertRaisesRegex(ValueError, "нумерованный список"):
            build_tasks(SECTION + '<p>По шагам</p><ul><li>Условие</li></ul>')

    def test_duplicate_block_is_reported(self):
        duplicate = '<p>По шагам — Проверить условия</p><ol><li>Условие</li></ol>'
        with self.assertRaisesRegex(ValueError, "указан повторно"):
            build_tasks(SECTION + duplicate + duplicate)


if __name__ == "__main__":
    unittest.main()
