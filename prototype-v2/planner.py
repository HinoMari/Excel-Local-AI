"""Local planner for Excel. Run with Python 3 or package as a console executable."""
import json
import winreg
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.request import Request, urlopen

OPERATIONS = {
    "group": ["field", "expression", "where"],
    "calculate": ["expression"],
    "list": ["fields", "where"],
    "count": ["where"],
    "maximum": ["field", "fields", "where"],
    "minimum": ["field", "fields", "where"],
    "add_price": [],
    "clear": ["address"],
    "sort": ["field", "direction"],
    "follow": ["fields"],
    "clarify": ["question"],
}


def validate(plan, headers):
    op = plan.get("operation")
    if not isinstance(op, str) or op not in OPERATIONS or set(plan) != {"operation", *OPERATIONS[op]}:
        raise ValueError("Неизвестная операция или неверный состав плана.")
    if op == "clarify":
        if not isinstance(plan["question"], str) or not plan["question"].strip():
            raise ValueError("Требуется уточнение.")
        return plan
    if op == "clear":
        import re
        if not re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]*:[A-Za-z]{1,3}[1-9][0-9]*", plan["address"]):
            raise ValueError("Нужен точный прямоугольный диапазон.")
        return plan
    if op == "sort" and plan["direction"] not in ("ascending", "descending"):
        raise ValueError("Неизвестный порядок сортировки.")
    if op == "group" and plan["field"] not in headers:
        raise ValueError("Неизвестный столбец группировки.")
    if op in ("calculate", "group"):
        from arithmetic import expression
        expression(plan["expression"], headers)
        if op == "calculate":
            return plan
    fields = plan.get("fields", [])
    if not isinstance(fields, list) or ("fields" in plan and not fields):
        raise ValueError("Укажите возвращаемые поля.")
    for field in fields + ([plan["field"]] if "field" in plan else []):
        if field not in headers:
            raise ValueError("Неизвестный столбец: " + str(field))

    def condition(node, depth=0):
        if depth > 8 or not isinstance(node, dict):
            raise ValueError("Некорректное условие.")
        if len(node) == 1 and next(iter(node)) in ("all", "any"):
            children = next(iter(node.values()))
            if not isinstance(children, list) or not children:
                raise ValueError("Пустая группа условий.")
            for child in children:
                condition(child, depth + 1)
        elif (set(node) != {"field", "operator", "value"} or node["field"] not in headers
              or node["operator"] not in ("=", "!=", "<", "<=", ">", ">=")
              or type(node["value"]) not in (int, float, str)):
            raise ValueError("Некорректный фильтр.")
    if plan.get("where") is not None:
        condition(plan["where"])
    return plan


def make_plan(payload):
    headers = payload["headers"]
    if not isinstance(headers, list) or not headers or not all(isinstance(h, str) and h.strip() for h in headers) or len(set(headers)) != len(headers):
        raise ValueError("Нужны уникальные заголовки таблицы.")
    instructions = ("Ты планировщик Excel. Верни один JSON-объект. Ключ operation и точные обязательные поля: "
                    + json.dumps(OPERATIONS) + ". fields — список заголовков, field — один заголовок. "
                    "where — null или {field,operator,value}, группы {all:[...]} и {any:[...]}. "
                    "follow означает поля предыдущей найденной записи. Для добавления столбца цены из прайса по артикулу в режиме edit используй add_price. Для остальных правок используй clarify. У самостоятельного вопроса свои условия. Если условия не указаны, where строго null. Никогда не заимствуй ограничения из примеров значений. Числа в условиях переписывай точно. Больше означает >, не меньше означает >=. Пример: «сколько единиц дороже 7» при поле Цена: {\"operation\":\"count\",\"where\":{\"field\":\"Цена\",\"operator\":\">\",\"value\":7}}. Вопрос о цене ранее найденной записи требует follow с полем цены. Не ищи новый максимум для такого вопроса.")
    instructions += """ Условия городов записывай ровно как значения примеров: Москва, Тула. Для слова процентов значение дели на 100. Уточнение «а теперь среди» меняет where прежнего плана и сохраняет операцию и поля. """
    instructions += """ Для расчёта по каждой строке используй calculate, expression — арифметика с полями вида col["Заголовок"]. Поддерживаются + - * / и скобки. group означает сумму выражения отдельно для каждого значения field, с условиями where. Для группировки выручки по городам используй group, field города и выражение цены*количества*(1-скидка). Все строки означают всю таблицу, уточнение товара не нужно. previous может содержать незавершённую просьбу. """
    instructions += " Если пользователь просит удалить все записи или содержимое явно указанного диапазона, используй clear, address в виде F2:F23. Это очистка ячеек, а не удаление строк, критерии отбора не нужны. Для сортировки строк используй sort, field и direction ascending или descending. Для запроса сортировки list недопустим. При вопросе о товаре fields обязательно содержит заголовок товара. При follow возвращай цену, когда вопрос о стоимости. selected_record содержит однозначно найденную запись по ключу. Если selected_record указан, вопрос «сколько он стоит» требует follow и поле цены, уточнение товара не требуется. При отсутствии явных условий where=null. Условия только в формате field/operator/value."
    from retrieval import retrieve
    examples = retrieve(payload["request"], payload.get("allowed", OPERATIONS))
    if examples:
        instructions += " Примеры выбора операции. Используй поля и условия текущего запроса. " + json.dumps(examples, ensure_ascii=False)
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\ExcelAIAssistantLocal") as settings:
            model = winreg.QueryValueEx(settings, "Model")[0]
    except OSError:
        model = "excel-qwen35-9b"
    body = {"model": model, "temperature": 0, "reasoning_effort": "none", "max_tokens": 512,
            "messages": [{"role": "system", "content": instructions},
                         {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]}
    col = {"type": "string", "enum": headers}
    condition = {"type":"object", "properties":{"field":col,"operator":{"type":"string","enum":["=","!=","<","<=",">",">="]},"value":{"type":["string","number"]}}, "required":["field","operator","value"],"additionalProperties":False}
    group = {"anyOf":[condition,{"type":"object","properties":{"all":{"type":"array","items":condition,"minItems":1}},"required":["all"],"additionalProperties":False},{"type":"object","properties":{"any":{"type":"array","items":condition,"minItems":1}},"required":["any"],"additionalProperties":False}]}
    variants = []
    for action, keys in OPERATIONS.items():
        if action not in payload.get("allowed", OPERATIONS):
            continue
        props = {"operation": {"type": "string", "enum": [action]}}
        for key in keys:
            props[key] = {"field": col, "fields": {"type": "array", "items": col, "minItems": 1},
                          "where": {"anyOf":[{"type":"null"},group]}, "question": {"type": "string"}, "direction": {"type":"string","enum":["ascending","descending"]}, "expression":{"type":"string"}, "address":{"type":"string"}}[key]
        variants.append({"type": "object", "properties": props, "required": list(props), "additionalProperties": False})
    body["response_format"] = {"type": "json_schema", "json_schema": {"name": "excel_plan", "schema": {"anyOf": variants}}}
    req = Request("http://127.0.0.1:1234/v1/chat/completions", json.dumps(body).encode(),
                  {"Content-Type": "application/json"})
    with urlopen(req, timeout=60) as response:
        reply = json.load(response)["choices"][0]["message"]["content"].strip()
    if reply.startswith("```json") and reply.endswith("```"):
        reply = reply[7:-3].strip()
    plan = validate(json.loads(reply), headers)
    from conditions import explicit_conditions
    mandatory = explicit_conditions(payload["request"], headers)
    if not mandatory and plan.get("operation") in ("list", "count", "maximum", "minimum", "group") and plan.get("where") is not None:
        body["messages"].append({"role":"assistant","content":reply})
        body["messages"].append({"role":"user","content":"Проверь план относительно исходного запроса. Включи ВСЕ условия одновременно. Не пропускай статус, числовые пороги и обе границы интервала. Не добавляй условий, которых пользователь не задавал. Верни исправленный полный план в том же формате."})
        req = Request("http://127.0.0.1:1234/v1/chat/completions", json.dumps(body).encode(), {"Content-Type":"application/json"})
        with urlopen(req, timeout=60) as response:
            result = json.load(response)["choices"][0]["message"]["content"].strip()
        plan = validate(json.loads(result), headers)
    if "where" in plan:
        if mandatory:
            existing = plan.get("where")
            plan["where"] = {"all": ([existing] if existing else []) + mandatory}
    return plan


class Handler(BaseHTTPRequestHandler):
    def respond(self, code, obj):
        data = json.dumps(obj, ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        if self.path != "/v2/plan":
            return self.respond(404, {})
        try:
            size = int(self.headers.get("Content-Length", 0))
            if not 0 < size <= 65536:
                return self.respond(413, {})
            payload = json.loads(self.rfile.read(size))
            result = make_plan(payload)
        except (ValueError, KeyError, TypeError, OSError, AttributeError) as error:
            return self.respond(422, {"error": str(error)})
        self.respond(200, {"version": 2, "plan": result})


if __name__ == "__main__":
    ThreadingHTTPServer(("127.0.0.1", 12402), Handler).serve_forever()
