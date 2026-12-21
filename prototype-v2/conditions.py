"""Read explicit comparisons independently from model output."""
import re

def explicit_conditions(message, headers):
    if re.search(r"\bили\b", message.casefold()):
        return []
    result = []
    text = message.casefold().replace("ё","е")
    stems = [re.escape(re.split(r"[, ]",h.casefold())[0]) for h in headers]
    separator = r"[,;]|\s+и\s+(?=(?:" + "|".join(stems) + "))"
    for clause in re.split(separator,text):
        matched = []
        for field in headers:
            stem = re.split(r"[, ]",field.casefold())[0]
            if stem and re.search(r"\b"+re.escape(stem),clause):
                matched.append(field)
        if len(matched)!=1:
            continue
        field = matched[0]
        stem = re.split(r"[, ]",field.casefold())[0]
        value = clause[clause.index(stem)+len(stem):].strip(' «»:"')
        interval = re.search(r"от\s+(\d+(?:[.,]\d+)?)\s+до\s+(\d+(?:[.,]\d+)?)",value)
        if interval:
            for op,v in zip((">=","<="),interval.groups()):
                result.append(dict(field=field,operator=op,value=float(v.replace(",","."))))
            continue
        number = re.search(r"(не меньше|не более|не больше|не менее|больше|меньше|ниже|выше|>=|<=|>|<|=)\s*(\d+(?:\.\d+)?)",value)
        if number:
            op={"не меньше":">=","не менее":">=","не больше":"<=","не более":"<=","больше":">","выше":">","меньше":"<","ниже":"<"}.get(number[1],number[1])
            v=float(number[2])
            if "%" in value or "процент" in value:v/=100
            result.append(dict(field=field,operator=op,value=v))
        elif stem in ("город","статус"):
            v=re.split(r"[.!?]",value)[0].strip(' «»')
            if v and len(v.split())<=2:result.append(dict(field=field,operator="=",value=v))
    return result

