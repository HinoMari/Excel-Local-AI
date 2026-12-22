"""Evaluate validated read-only plans on the typed snapshot provided by Excel."""
import operator
import re
import secrets
from threading import Lock
from time import monotonic
from sql_engine import filter_rows, group_totals
from planner import make_plan
from arithmetic import expression, evaluate, excel_expression

comparisons = {"=": operator.eq, "!=": operator.ne, "<": operator.lt, ">": operator.gt,
               "<=": operator.le, ">=": operator.ge}
history = {}
lock = Lock()


def matches(row, node):
    if node is None:
        return True
    if "all" in node:
        return all(matches(row, child) for child in node["all"])
    if "any" in node:
        return any(matches(row, child) for child in node["any"])
    value, target = row[node["field"]], node["value"]
    if isinstance(value, str) and isinstance(target, str):
        value, target = value.strip().casefold(), target.strip().casefold()
    elif type(value) not in (int, float) or type(target) not in (int, float):
        return False
    return comparisons[node["operator"]](value, target)


def process(payload, planner=make_plan, selected_rows=None):
    from excel_workflow import steps, execute
    tasks = steps(payload["request"])
    if len(tasks) > 1:
        return execute(payload, tasks, lambda item, captured: process(item, planner, captured))
    headers, values = payload["headers"], payload["rows"]
    rows = [dict(zip(headers, row, strict=True)) for row in values]
    scope = payload["scope"]
    with lock:
        now = monotonic()
        for token in list(history):
            if history[token][0] < now:
                del history[token]
        previous = history.get(payload.get("previous", ""))
    if previous and previous[1] != scope:
        previous = None
    message = payload["request"]
    if previous and len(previous) > 4 and re.search(r"новый лист|новом листе|отдельный лист|оформи отчет|оформи отчёт", message, re.I):
        if payload.get("mode") != "edit":
            return payload.get("previous", ""), "Результат сохранён. Переключитесь в редактирование и повторите просьбу создать лист."
        table = previous[4]
        if previous[2]["operation"] == "group":
            from formula_output import group_formulas
            table = group_formulas(previous[2], headers, payload["source"], [list(row) for row in table])
        if any("\t" in str(cell) or "\n" in str(cell) or "\r" in str(cell) for row in table for cell in row):
            raise ValueError("Для экспорта значения не должны содержать переводы строк и табуляцию.")
        return "TABLE", "\n".join("\t".join(("n:" + str(cell)) if type(cell) in (float,int) else ("f:" + cell["formula"]) if isinstance(cell,dict) and set(cell)=={"formula"} else ("s:" + str(cell)) for cell in row) for row in table)

    if previous and previous[2].get("operation") == "pending":
        message = previous[2]["request"] + "\nУточнение пользователя: " + message
        previous = None
    reference = re.search(
        r"у него|у нее|у неё|эт(от|ого|ой|ом)|найденн|сколько он|из них|"
        r"той же|только что нашли|предыдущего ответа", message, re.I)
    refinement = re.search(r"а теперь|теперь только|среди|из них", message, re.I)
    allowed = ["group", "calculate", "list", "count", "maximum", "minimum", "clarify"]
    if payload.get("mode") == "edit":
        allowed.extend(["add_price", "sort", "clear"])
    calculation_followup = previous and previous[2].get("operation") == "calculate" and re.search(r"^(для всех|все строки|всех строк|заполни этим|запиши этим|запиши результат|заполни результат|итог|сумма|покажи итог)", message, re.I)
    if calculation_followup:
        reference = None
    if reference and not refinement:
        if not previous or previous[3] is None:
            return "", "Уточните номер нужной записи."
        allowed = ["follow", "clarify"]
    if refinement and previous:
        allowed = [previous[2]["operation"], "clarify"]
    clearing = re.search(r"удали|очисти|очистить|убери", message, re.I) and re.search(r"([A-Za-z]{1,3}[1-9][0-9]*)\s*[-:]\s*([A-Za-z]{1,3}[1-9][0-9]*)", message)
    if clearing:
        if payload.get("mode") != "edit":
            return "", "Переключитесь в режим редактирования для очистки ячеек."
        allowed = ["clear", "clarify"]
    sorting = re.search(r"сортир|сортиров|упорядоч", message, re.I)
    if sorting:
        if payload.get("mode") != "edit":
            return "", "Переключитесь в режим редактирования для сортировки."
        allowed = ["sort", "clarify"]
    if calculation_followup:
        plan = previous[2]
    else:
        plan = planner({"headers": headers, "examples": values[:3], "request": message,
                    "mode": payload.get("mode", "analysis"), "allowed": allowed,
                    "selected_record": dict(zip(previous[3][::2], previous[3][1::2])) if previous and previous[3] else None,
                    "previous": previous[2] if previous and (reference or refinement) else None})
    op = plan["operation"]
    if op == "group":
        tree = expression(plan["expression"], headers)
        selected = filter_rows(rows, plan["where"])
        groups = group_totals([str(row[plan["field"]]) for row in selected],
                              [evaluate(tree, row) for row in selected])
        ordered = [label for label, _, _ in groups]
        totals = {label: amount for label, amount, _ in groups}
        counts = {label: count for label, _, count in groups}
        token = secrets.token_hex(16)
        table = [[plan["field"], "Сумма", "Число строк"]] + [[key, totals[key], counts[key]] for key in ordered]
        table.append(["Итого", sum(totals.values()), sum(counts.values())])
        with lock:
            history[token] = (now+7200, scope, plan, None, table)
        return token, "\r\n".join(f"{key}: {totals[key]:.2f} · строк {counts[key]}" for key in ordered) + f"\r\nИтого: {sum(totals.values()):.2f}"
    if op == "calculate":
        tree = expression(plan["expression"],headers)
        answers = [evaluate(tree,row) for row in rows]
        token = secrets.token_hex(16)
        with lock:
            history[token] = (now+7200,scope,plan,None)
        destination = re.search(r"столб(?:ец|це)\s+([A-Za-z]{1,3})\b", message, re.I)
        if destination and re.search(r"заполн|запиши", message, re.I):
            if payload.get("mode") != "edit":
                return token, "Расчёт сохранён. Переключитесь в редактирование и повторите просьбу записать результат."
            return "FORMULA", destination[1].upper()+"|"+excel_expression(plan["expression"],headers)
        output = [f"Строка {i+1}: {v:g}" for i,v in enumerate(answers[:200])]
        output.append(f"Рассчитано строк: {len(answers)}. Итого: {sum(answers):g}")
        return token, "\r\n".join(output)

    if sorting and op not in ("sort", "clarify"):
        raise ValueError("План не соответствует запросу сортировки.")
    if op == "clear":
        if not clearing or payload.get("mode") != "edit":
            raise ValueError("Для очистки укажите точный диапазон.")
        expected = clearing[1].upper()+":"+clearing[2].upper()
        if plan["address"].upper() != expected:
            raise ValueError("План очистки не совпадает с указанным диапазоном.")
        return "CLEAR", expected
    if op == "sort":
        if payload.get("mode") != "edit":
            raise ValueError("Для сортировки нужен режим редактирования.")
        return "SORT", str(headers.index(plan["field"]) + 1) + "|" + plan["direction"]
    if op == "add_price":
        if payload.get("mode") != "edit":
            return "", "Переключитесь в режим редактирования."
        return "ADD_PRICE", ""
    if op == "clarify":
        token = secrets.token_hex(16)
        with lock:
            history[token] = (now+7200, scope, {"operation":"pending","request":message,"question":plan["question"]},None)
        return token, plan["question"]
    if op == "follow":
        if not previous or previous[3] is None:
            return "", "Уточните номер нужной записи."
        field, value = previous[3]
        rows = [r for r in rows if r.get(field) == value]
        if len(rows) != 1:
            return "", "Запись изменилась. Уточните её номер."
    else:
        rows = filter_rows(rows, plan["where"])
    if op in ("maximum", "minimum"):
        from sql_engine import extreme_rows
        rows = extreme_rows(rows, plan["field"], op)
    key = None
    if len(rows) == 1:
        for h in headers:
            if h.casefold() in ("заказ", "номер заказа", "id", "код", "номер") and rows[0][h] is not None:
                idx = headers.index(h)
                if sum(v[idx] == rows[0][h] for v in values) == 1:
                    key = (h, rows[0][h])
                    break
    if selected_rows is not None and op in ("list", "maximum", "minimum", "follow"):
        selected_rows.extend([[row[h] for h in headers] for row in rows])
    fields = list(plan.get("fields", []))
    if op in ("maximum","minimum"):
        product = next((h for h in headers if h.casefold() in ("товар","название товара")),None)
        if product and product not in fields:
            fields.insert(0,product)
    if op in ("maximum", "minimum") and plan["field"] not in fields:
        fields.append(plan["field"])
    if key and key[0] not in fields:
        fields.append(key[0])
    def display(h, v):
        if h in payload.get("percent", []) and type(v) in (float, int):
            return f"{100*v:g}%"
        return str(v) if v is not None else "пусто"
    answer = [", ".join(f"{h}: {display(h,r[h])}" for h in fields) for r in rows[:200]] if op != "count" else []
    answer.append(f"Совпадений: {len(rows)}")
    token = secrets.token_hex(16)
    with lock:
        history[token] = (now + 7200, scope, previous[2] if op == "follow" and previous else plan, key, [fields] + [[r[h] for h in fields] for r in rows])
    return token, "\r\n".join(answer)
