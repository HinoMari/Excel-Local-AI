"""Read-only extremum selection over numeric Excel cells."""
import duckdb


def extreme_rows(rows, field, operation):
    aggregate = {"maximum": "max", "minimum": "min"}[operation]
    positions = [i for i, row in enumerate(rows) if type(row[field]) in (int, float)]
    if not positions:
        return []
    values = [rows[i][field] for i in positions]
    with duckdb.connect(":memory:", config={"enable_external_access": "false"}) as connection:
        found = connection.execute(
            f"SELECT pos FROM unnest(?::DOUBLE[]) WITH ORDINALITY AS cells(v,pos) "
            f"QUALIFY v = {aggregate}(v) OVER () ORDER BY pos", [values]
        ).fetchall()
    return [rows[positions[pos - 1]] for (pos,) in found]


def filter_rows(rows, condition):
    """Compile typed predicates with bound values and preserve worksheet order."""
    if condition is None or not rows:
        return rows
    columns = {}
    parameters = []

    def predicate(node):
        for key, joiner, identity in (("all", " AND ", "TRUE"), ("any", " OR ", "FALSE")):
            if key in node:
                parts = [predicate(child) for child in node[key]]
                return "(" + joiner.join(parts) + ")" if parts else identity
        field, value, operator = node["field"], node["value"], node["operator"]
        if operator not in {"=", "!=", "<", ">", "<=", ">="}:
            raise ValueError("Unsupported comparison")
        text = isinstance(value, str)
        if not text and type(value) not in (int, float):
            return "FALSE"
        index = columns.setdefault((field, text), len(columns))
        parameters.append(value.strip().casefold() if text else value)
        return f"c{index} {operator} ?"

    where = predicate(condition)
    arrays = []
    expressions = ["generate_subscripts(?::INTEGER[], 1) AS pos"]
    arrays.append(list(range(len(rows))))
    for (field, text), index in columns.items():
        values = [row[field] for row in rows]
        if text:
            arrays.append([v.strip().casefold() if isinstance(v, str) else None for v in values])
        else:
            arrays.append([v if type(v) in (float, int) else None for v in values])
        kind = "VARCHAR" if text else "DOUBLE"
        expressions.append(f"unnest(?::{kind}[]) AS c{index}")
    query = "SELECT pos FROM (SELECT " + ", ".join(expressions) + ") WHERE " + where + " ORDER BY pos"
    with duckdb.connect(":memory:", config={"enable_external_access": "false"}) as connection:
        positions = connection.execute(query, arrays + parameters).fetchall()
    return [rows[pos - 1] for (pos,) in positions]


def group_totals(keys, amounts):
    with duckdb.connect(":memory:", config={"enable_external_access": "false"}) as connection:
        return connection.execute("""
            WITH source AS (
                SELECT unnest(?::VARCHAR[]) AS label, unnest(?::DOUBLE[]) AS amount,
                       generate_subscripts(?::VARCHAR[], 1) AS position
            )
            SELECT label, sum(amount) AS total, count(*) FROM source
            GROUP BY label ORDER BY total DESC, min(position)
        """, [keys, amounts, keys]).fetchall()
