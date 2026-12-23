"""網頁和 pay.py 之間的橋接。金額一律由 pay.py 計算，這裡只轉換格式。"""
import copy, io, json
import pay

BASE = pay.load_rules("rules.toml")


def _rules(o):
    r = copy.deepcopy(BASE)
    if o:
        r["school_name"] = o.get("school_name") or r["school_name"]
        r["rates"].update(o.get("rates", {})); r["leave"].update(o.get("leave", {}))
        r["overtime_rates"].update(o.get("overtime_rates", {}))
    return r


def _data(sheets):
    return {k: [(i, row) for i, row in enumerate(sheets.get(k, []), 1) if any(pay.norm(row.get(c)) for c in cols)]
            for k, cols in pay.SHEETS.items()}


def parse(blob, year):
    """讀 Excel；看得懂的日期和星期轉成標準寫法，看不懂的原樣保留給使用者改。"""
    try: data = pay.read_input(io.BytesIO(blob))
    except ValueError: raise
    except Exception: raise ValueError("這個檔案打不開，請確認是 .xlsx 格式，而且沒有設密碼") from None
    out = {}
    for name, rows in data.items():
        out[name] = []
        for _, r in rows:
            o = {}
            for c in pay.SHEETS[name]:
                v = r.get(c)
                if v is None or pay.norm(v) == "": o[c] = ""; continue
                try:
                    if c in ("日期", "起日", "迄日"): v = pay.parse_date(v, year).isoformat()
                    elif c == "星期": v = pay.WD[pay.parse_weekday(v)]
                    elif c == "節次": v = ",".join(map(str, pay.parse_periods(v, BASE["max_period"])))
                    elif isinstance(v, float) and v.is_integer(): v = int(v)
                except ValueError: pass
                o[c] = str(v).strip()
            out[name].append(o)
    return out


def run(sheets, rules, year, month):
    rules, data = _rules(rules), _data(sheets)
    lines, issues = pay.compute(data, rules, year, month)
    comp = pay.compare(lines, data["手算對照"])
    buf = io.BytesIO(); pay.write(buf, lines, issues, data, rules, year, month)
    people = {}
    for x in lines: p = people.setdefault(x.name, [0, 0]); p[0] += 1; p[1] += x.rate
    return {"registers": [{**k._asdict(), "rows": [x._asdict() for x in k.rows]} for k in pay.registers(lines)],
            "issues": [i._asdict() for i in sorted(issues, key=lambda i: i.level != "錯誤")],
            "compare": comp, "people": [[n, *v] for n, v in sorted(people.items())],
            "periods": len(lines), "amount": sum(x.rate for x in lines),
            "manual": rules["manual_items"], "file": buf.getvalue()}


def export(sheets, rules, year):
    import datetime as dt
    sample = {}
    for name, rows in _data(sheets).items():
        sample[name] = []
        for _, r in rows:
            cells = []
            for c in pay.SHEETS[name]:
                v = r.get(c) or None
                if v and c in ("日期", "起日", "迄日"):
                    try: v = dt.datetime.combine(pay.parse_date(v, year), dt.time())
                    except ValueError: pass
                elif v and c in ("節數", "金額"):
                    try: v = float(str(v).replace(",", "")); v = int(v) if v.is_integer() else v
                    except ValueError: pass
                cells.append(v)
            sample[name].append(cells)
    buf = io.BytesIO(); pay.template(buf, _rules(rules), sample); return buf.getvalue()


def call(name, args_json, blob=None):
    """回傳 (JSON 文字, 檔案位元組或 None)"""
    args = json.loads(args_json)
    try:
        res = globals()[name](bytes(blob.to_py()) if blob is not None else None, *args) if name == "parse" else globals()[name](*args)
    except ValueError as e: return json.dumps({"error": str(e)}, ensure_ascii=False), None
    file = None
    if isinstance(res, bytes): file, res = res, {}
    elif "file" in res: file = res.pop("file")
    return json.dumps({"ok": res}, ensure_ascii=False), file
