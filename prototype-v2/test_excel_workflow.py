import unittest
from excel_workflow import execute, steps
from retrieval import retrieve


class WorkflowTests(unittest.TestCase):
    def test_intermediate_read_and_token(self):
        calls = []
        def run(item, captured):
            calls.append(item)
            return "memory", "OK"
        execute({"mode": "edit"}, steps("Найди максимум, затем создай лист"), run)
        self.assertEqual(["analysis", "edit"], [item["mode"] for item in calls])
        self.assertEqual("memory", calls[1]["previous"])

    def test_failed_step_prevents_write(self):
        with self.assertRaises(ValueError):
            execute({}, ["one", "two"], lambda *_: ("", "Ошибка"))

    def test_retrieval_obeys_mode(self):
        self.assertTrue(retrieve("Отсортируй строки по цене", ["sort"]))
        self.assertFalse(retrieve("Отсортируй строки по цене", []))

    def test_analysis_uses_only_preceding_selection(self):
        from engine import process
        def planner(item):
            if item["request"].startswith("Найди"):
                return {"operation":"list","fields":["ID"],"where":{"field":"Цена","operator":">","value":2}}
            return {"operation":"calculate","expression":'col["Цена"] * 2'}
        data = {"request":"Найди строки дороже 2, затем удвой цену", "scope":"test",
                "headers":["ID","Цена"], "rows":[[1,2],[2,5],[3,8]]}
        _, reply = process(data, planner)
        self.assertIn("Рассчитано строк: 2. Итого: 26", reply)
