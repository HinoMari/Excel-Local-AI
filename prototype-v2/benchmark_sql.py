"""Compare the compiled predicate with the reference evaluator at six snapshot sizes."""
import json
from statistics import median
from time import perf_counter

from engine import matches
from sql_engine import filter_rows

condition = {"all": [
    {"field": "units", "operator": ">", "value": 70},
    {"any": [
        {"field": "city", "operator": "=", "value": "москва"},
        {"field": "units", "operator": "=", "value": 99},
    ]},
]}


def benchmark(size):
    rows = [{"id": i, "units": i % 101, "city": [" Москва ", "Тула", None][i % 3]}
            for i in range(size)]
    expected = [row for row in rows if matches(row, condition)]
    durations = []
    for _ in range(5):
        start = perf_counter()
        actual = filter_rows(rows, condition)
        durations.append(perf_counter() - start)
        if actual != expected:
            raise AssertionError(f"Different records or order at {size} rows")
    return {"rows": size, "matched": len(expected), "median_seconds": median(durations)}


if __name__ == "__main__":
    print(json.dumps([benchmark(n) for n in (10, 100, 1000, 10000, 50000, 100000)], indent=2))
