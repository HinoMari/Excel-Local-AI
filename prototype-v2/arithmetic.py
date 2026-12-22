"""Validated arithmetic expressions shared by analysis and writes."""
import ast
import operator
import math

OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}

def expression(text, headers):
    tree = ast.parse(text, mode="eval")
    def check(node, depth=0):
        if depth > 12:
            raise ValueError("Слишком сложное выражение.")
        if isinstance(node, ast.BinOp) and type(node.op) in OPS:
            check(node.left, depth+1)
            check(node.right, depth+1)
        elif isinstance(node, ast.Subscript) and isinstance(node.value, ast.Name) and node.value.id == "col" and isinstance(node.slice, ast.Constant) and node.slice.value in headers:
            pass
        elif isinstance(node, ast.Constant) and type(node.value) in (float,int) and math.isfinite(node.value):
            pass
        else:
            raise ValueError("Выражение содержит неподдерживаемое действие.")
    check(tree.body)
    return tree.body

def evaluate(tree, row):
    if isinstance(tree, ast.Constant):
        return tree.value
    if isinstance(tree, ast.Subscript):
        v = row[tree.slice.value]
        if type(v) not in (int,float) or not math.isfinite(v):
            raise ValueError("В исходном столбце есть пустое или нечисловое значение.")
        return v
    result = OPS[type(tree.op)](evaluate(tree.left,row),evaluate(tree.right,row))
    if not math.isfinite(result):
        raise ValueError("Недопустимый результат вычисления.")
    return result
import ast

def excel_expression(text, headers):
    tree = expression(text, headers)
    def render(node):
        if isinstance(node, ast.Constant):
            return str(node.value)
        if isinstance(node, ast.Subscript):
            return "RC[" + str(headers.index(node.slice.value)) + "]"
        symbols = {ast.Add:"+",ast.Sub:"-",ast.Mult:"*",ast.Div:"/"}
        return "(" + render(node.left) + symbols[type(node.op)] + render(node.right) + ")"
    return render(tree)
