import unittest
from engine import process
from planner import validate


class TestReadPlan(unittest.TestCase):
    def setUp(self):
        self.payload = dict(scope="book/sheet/A1:C4", headers=["Заказ", "Цена", "Скидка"],
                            rows=[[102, 7, .1], [101, 55, .4], [103, 99, .2]],
                            request="Запрос", percent=["Скидка"])

    def run_plan(self, operation, **args):
        return process(self.payload, lambda msg: validate(dict(operation=operation, **args), msg["headers"]))

    def test_key_after_sort(self):
        token, answer = self.run_plan("maximum", field="Скидка", fields=["Заказ"], where=None)
        self.assertIn("40%", answer)
        self.payload.update(previous=token, request="А сколько он стоит?")
        self.payload["rows"].reverse()
        self.assertIn("Цена: 55", self.run_plan("follow", fields=["Цена"])[1])
        self.payload["scope"] = "other"
        self.assertIn("Уточните", self.run_plan("follow", fields=["Цена"])[1])

    def test_ties(self):
        self.payload["rows"][0][2] = .4
        token, answer = self.run_plan("maximum", field="Скидка", fields=["Заказ"], where=None)
        self.assertIn("Совпадений: 2", answer)
        self.payload.update(previous=token)
        self.assertIn("Уточните", self.run_plan("follow", fields=["Цена"])[1])

    def test_large_interval_and_alternative(self):
        self.payload["rows"] = [[i, i, 0] for i in range(10000)]
        cond = lambda op,v: dict(field="Цена", operator=op, value=v)
        where = {"any": [{"all":[cond(">=",7),cond("<=",10)]},cond("=",9999)]}
        self.assertIn("Совпадений: 5",self.run_plan("count",where=where)[1])

    def test_reject_bad_column(self):
        with self.assertRaises(ValueError):
            self.run_plan("maximum",field="Итого",fields=["Цена"],where=None)

    def test_removed_record(self):
        token, _ = self.run_plan("maximum",field="Скидка",fields=["Заказ"],where=None)
        self.payload.update(previous=token, request="А какая у него цена?")
        self.payload["rows"] = [self.payload["rows"][0]]
        self.assertIn("Запись изменилась",self.run_plan("follow",fields=["Цена"])[1])

    def test_updated_price(self):
        token, _ = self.run_plan("maximum",field="Скидка",fields=["Заказ"],where=None)
        self.payload.update(previous=token, request="А какая у него цена?")
        self.payload["rows"][1][1] = 88
        self.assertIn("Цена: 88",self.run_plan("follow",fields=["Цена"])[1])

    def test_invalid_comparison(self):
        with self.assertRaises(ValueError):
            self.run_plan("count",where={"field":"Цена","operator":"execute","value":7})

    def test_recover_after_model_failure(self):
        def offline(_):
            raise OSError("model offline")
        with self.assertRaises(OSError):
            process(self.payload,offline)
        self.assertIn("Совпадений: 3",self.run_plan("count",where=None)[1])

    def test_analysis_rejects_edit(self):
        self.assertNotEqual("ADD_PRICE", self.run_plan("add_price")[0])


if __name__ == "__main__":
    unittest.main()
