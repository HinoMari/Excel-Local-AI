"""Offline lexical retrieval over curated Excel task examples."""
import re
from collections import Counter
from math import log

EXAMPLES = [
    ("maximum", "У какого товара самая большая скидка", "Найди максимум скидки и верни название из каждой подходящей строки."),
    ("minimum", "Какая позиция самая дешёвая", "Найди минимум цены и верни поля позиции."),
    ("follow", "А какая у него цена", "Возьми цену ранее найденной записи."),
    ("group", "Посчитай выручку по каждому городу", "Сгруппируй строки по городу и суммируй выражение выручки."),
    ("calculate", "Умножь цену на количество для каждой позиции", "Вычисли произведение двух столбцов отдельно по строкам."),
    ("count", "Сколько строк удовлетворяют всем условиям", "Сосчитай строки с одновременным выполнением каждого условия."),
    ("list", "Покажи названия товаров с заданным статусом", "Верни запрошенные поля подходящих строк."),
    ("clear", "Очисти содержимое ячеек диапазона", "Очисти только содержимое явно указанного прямоугольника."),
    ("sort", "Отсортируй строки по возрастанию цены", "Отсортируй целые строки по указанному полю."),
    ("add_price", "Подтяни цену из прайса по артикулу", "Свяжи артикулы и запиши цены в свободный столбец."),
]


def tokens(text):
    return [w[:5] for w in re.findall(r"\w+", text.lower().replace("ё", "е")) if len(w) > 2]


def retrieve(request, allowed):
    query = set(tokens(request))
    docs = [Counter(tokens(example)) for _, example, _ in EXAMPLES]
    ranked = []
    for (operation, example, guidance), words in zip(EXAMPLES, docs):
        if operation not in allowed:
            continue
        score = sum(log(1 + len(docs) / sum(term in d for d in docs)) for term in query & words.keys())
        if score:
            ranked.append((score, example, operation, guidance))
    return [(e, op, g) for _, e, op, g in sorted(ranked, reverse=True)[:2]]
