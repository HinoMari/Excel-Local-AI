"""Seeded differential SQL checks with explicit expected record IDs."""
import random
import unittest
from sql_engine import filter_rows


class GeneratedSelectionTests(unittest.TestCase):
    def test_numeric_and_category_conditions(self):
        for seed in range(200):
            with self.subTest(seed=seed):
                data = random.Random(seed)
                limit = data.randint(-75, 75)
                city = data.choice(["Воронеж", "Иркутск", "Киров"])
                rows = [{"ID": i, "Баланс": data.choice([None, data.randint(-100, 100)]),
                         "Город": data.choice(["Воронеж", "Иркутск", "Киров"])} for i in range(150)]
                expected = [r for r in rows if r["Баланс"] is not None
                            and r["Баланс"] >= limit and r["Город"] == city]
                plan = {"all": [{"field": "Баланс", "operator": ">=", "value": limit},
                                {"field": "Город", "operator": "=", "value": city}]}
                self.assertEqual(expected, filter_rows(rows, plan))
