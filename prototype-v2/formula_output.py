"""Compile validated expressions and predicates to Excel array formulas."""
import ast
from arithmetic import expression

def letter(n):
    value=""
    while n:
        n,r=divmod(n-1,26)
        value=chr(65+r)+value
    return value

def group_formulas(plan, headers, source, table):
    prefix="'"+source["sheet"].replace("'","''")+"'!"
    def column(field):
        col=letter(source["column"]+headers.index(field))
        return f"{prefix}${col}${source['row']+1}:${col}${source['row']+source['count']-1}"
    def literal(v):
        return '"'+v.replace('"','""')+'"' if isinstance(v,str) else str(v)
    def predicate(node):
        if node is None:return "1"
        if "all" in node:return "("+ "*".join(predicate(x) for x in node["all"])+")"
        if "any" in node:return "(("+ "+".join(predicate(x) for x in node["any"])+")>0)"
        return "("+column(node["field"])+{"!=":"<>"}.get(node["operator"],node["operator"])+literal(node["value"])+")"
    def render(node):
        if isinstance(node,ast.Constant):return str(node.value)
        if isinstance(node,ast.Subscript):return column(node.slice.value)
        return "("+render(node.left)+{ast.Add:"+",ast.Sub:"-",ast.Mult:"*",ast.Div:"/"}[type(node.op)]+render(node.right)+")"
    values=render(expression(plan["expression"],headers))
    for i,row in enumerate(table[1:-1],2):
        mask="("+column(plan["field"])+"=A"+str(i)+")*"+predicate(plan["where"])
        row[1]={"formula":"=SUMPRODUCT("+mask+"*"+values+")"}
        row[2]={"formula":"=SUMPRODUCT("+mask+")"}
    last=len(table)-1
    table[-1][1]={"formula":f"=SUM(B2:B{last})"}
    table[-1][2]={"formula":f"=SUM(C2:C{last})"}
    return table
