"""Run dependent analysis steps in order, committing one final Excel action."""
import re
from graphlib import TopologicalSorter


def steps(request):
    parts = re.split(r"\s*(?:[,;.]\s*)?(?:а затем|затем|после этого)\s+", request, flags=re.I)
    return [part.strip() for part in parts if part.strip()]


def execute(payload, tasks, run):
    if len(tasks) > 8:
        raise ValueError("Разделите задачу на группы до восьми шагов.")
    dependencies = {i: (i - 1,) if i else () for i in range(len(tasks))}
    current = dict(payload)
    previous = payload.get("previous", "")
    for i in TopologicalSorter(dependencies).static_order():
        final = i == len(tasks) - 1
        captured = []
        mode = payload.get("mode", "analysis") if final else "analysis"
        if current.get("rows") is not payload.get("rows") and mode == "edit":
            if not re.search(r"новый лист|новом листе|отдельный лист|оформи отч[её]т", tasks[i], re.I):
                raise ValueError("Для правки выбранных строк укажите диапазон отдельным запросом.")
        token, answer = run(dict(current, request=tasks[i], previous=previous,
                                 mode=mode), captured)
        if final:
            return token, answer
        if not token or token in {"FORMULA", "TABLE", "SORT", "CLEAR", "ADD_PRICE", "WRITE"}:
            raise ValueError(f"Шаг {i+1} требует отдельного выполнения. {answer}")
        if answer.rstrip().endswith("?"):
            return token, answer
        if captured:
            current["rows"] = captured
        elif "Совпадений: 0" in answer:
            return token, answer
        previous = token
