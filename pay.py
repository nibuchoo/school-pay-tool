#!/usr/bin/env python3
"""學校每月鐘點費核銷工具。
  python pay.py template 空白輸入.xlsx
  python pay.py run 輸入.xlsx 115-11 [-o 結果.xlsx] [--rules rules.toml]
"""
import argparse, calendar, datetime as dt, io, re, sys, unicodedata, zipfile
from collections import defaultdict, namedtuple
from pathlib import Path
try:
    import tomllib
except ModuleNotFoundError:      # Python 3.10 以下
    import tomli as tomllib
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

WD = "一二三四五六日"
SHEETS = {
    "代課紀錄": ["日期", "請假老師", "代課老師", "假別", "節次", "請假事由", "指定付款"],
    "超鐘點課表": ["老師", "星期", "節次", "經費來源", "起日", "迄日"],
    "統整課": ["日期", "節次", "老師", "處室"],
    "不上課日": ["日期", "說明"],
    "手算對照": ["清冊", "姓名", "節數", "金額"],
}
REQUIRED = {
    "代課紀錄": ["日期", "請假老師", "代課老師", "假別", "節次"],
    "超鐘點課表": ["老師", "星期", "節次", "經費來源"],
    "統整課": ["日期", "節次", "老師"], "不上課日": ["日期"],
    "手算對照": ["清冊", "姓名", "節數", "金額"],
}
Issue = namedtuple("Issue", "level where msg")   # level: 錯誤 / 提醒
Line = namedtuple("Line", "book kind sub payer name date period rate note")
Reg = namedtuple("Reg", "book kind sub payer rows")       # 一份清冊
Row = namedtuple("Row", "name when count rate amount note")
F = namedtuple("F", "formula value")                       # Excel 公式與算好的值


def norm(v):
    return "" if v is None else re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(v)))


def parse_month(s):
    m = re.fullmatch(r"(\d{2,4})[-/.年](\d{1,2})月?", norm(s))
    if not m or not 1 <= int(m[2]) <= 12:
        raise ValueError(f"月份寫法看不懂：{s}（請用 115-11 或 2026-11）")
    y = int(m[1])
    return (y + 1911 if y < 1911 else y), int(m[2])


def parse_date(v, year):
    if isinstance(v, dt.datetime): return v.date()
    if isinstance(v, dt.date): return v
    s = re.sub(r"\([^)]*\)$", "", norm(v))
    m = re.fullmatch(r"(?:(\d{2,4})[-/.年])?(\d{1,2})[-/.月](\d{1,2})日?", s)
    if not m: raise ValueError(f"日期看不懂：{v}")
    y = int(m[1]) if m[1] else year
    return dt.date(y + 1911 if y < 1911 else y, int(m[2]), int(m[3]))


def parse_periods(v, maxp):
    if isinstance(v, (dt.date, dt.datetime)):
        raise ValueError("節次被 Excel 轉成日期了，請把儲存格改成文字，例如 1-3")
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = re.sub(r"[第節]", "", norm(v)).replace("~", "-").replace("～", "-").replace("–", "-")
    out = []
    for part in re.split(r"[,、;.]", s):
        m = re.fullmatch(r"([1-9])(?:-([1-9]))?", part)
        if not m: raise ValueError(f"節次看不懂：{v}（請寫實際有課的節次，例如 1,2,5 或 1-3）")
        a, b = int(m[1]), int(m[2] or m[1])
        if a > b or b > maxp: raise ValueError(f"節次超出範圍：{v}")
        out += range(a, b + 1)
    return sorted(set(out))


def parse_weekday(v):
    s = re.sub(r"^(星期|週|周|禮拜)", "", norm(v)).removesuffix(".0")
    if s in list("1234567"): return int(s) - 1
    if len(s) == 1 and s in WD: return WD.index(s)
    raise ValueError(f"星期看不懂：{v}")


def read_input(path):
    """依標題名稱對欄位，欄位順序不拘；標題列可在前 10 列內。"""
    wb, data = load_workbook(path, data_only=True), {}
    for name in SHEETS:
        data[name] = []
        if name not in wb.sheetnames:
            if name == "代課紀錄": raise ValueError("輸入檔找不到「代課紀錄」工作表")
            continue
        rows = list(wb[name].iter_rows(values_only=True))
        need = set(REQUIRED[name])
        hi = next((i for i, r in enumerate(rows[:10]) if need <= {norm(c) for c in r}), None)
        if hi is None: raise ValueError(f"「{name}」缺少欄位，需要：{'、'.join(REQUIRED[name])}")
        head = [norm(c) for c in rows[hi]]
        for i, r in enumerate(rows[hi + 1:], hi + 2):
            rec = {h: v for h, v in zip(head, r) if h}
            if any(norm(rec.get(k)) for k in SHEETS[name]):
                data[name].append((i, rec))
    return data


def compute(data, rules, year, month):
    issues, lines = [], []
    err = lambda w, m: issues.append(Issue("錯誤", w, m))
    tip = lambda w, m: issues.append(Issue("提醒", w, m))
    maxp, rates = rules["max_period"], rules["rates"]
    days = [dt.date(year, month, d) for d in range(1, calendar.monthrange(year, month)[1] + 1)]
    off = {}
    for i, r in data["不上課日"]:
        try: off[parse_date(r["日期"], year)] = norm(r.get("說明")) or "不上課"
        except ValueError as e: err(f"不上課日 第{i}列", str(e))
    school = [d for d in days if d.weekday() < 5 and d not in off]

    # 1. 請假代課：展開成一節一筆
    leave, sub_at, sick, personal, seen_kind = {}, defaultdict(list), defaultdict(set), set(), set()
    for i, r in data["代課紀錄"]:
        w = f"代課紀錄 第{i}列"
        miss = [k for k in REQUIRED["代課紀錄"] if not norm(r.get(k))]
        if miss: err(w, f"缺少{'、'.join(miss)}，這列沒有計入"); continue
        try:
            d, ps = parse_date(r["日期"], year), parse_periods(r["節次"], maxp)
        except ValueError as e: err(w, f"{e}，這列沒有計入"); continue
        who, sub, kind = norm(r["請假老師"]), norm(r["代課老師"]), norm(r["假別"])
        kind = rules["leave_alias"].get(kind, kind)
        if (d.year, d.month) != (year, month): err(w, f"{d} 不在本月，這列沒有計入"); continue
        if d not in school: err(w, f"{d} 週{WD[d.weekday()]}{off.get(d, '')}不上課，這列沒有計入"); continue
        if kind not in rules["leave"]: err(w, f"設定檔沒有「{kind}」這個假別，這列沒有計入"); continue
        if sub in rules["no_pay_subs"]:
            tip(w, f"{who} {d:%m/%d} 登記「{sub}」，不產生代課費；若含超鐘點節次，仍算本人的，請確認"); continue
        if who == sub: err(w, "請假老師和代課老師是同一人，這列沒有計入"); continue
        payer, forced = rules["leave"][kind], norm(r.get("指定付款"))
        if forced:
            if forced not in ("公付", "自付"): err(w, f"指定付款只能填公付或自付：{forced}，這列沒有計入"); continue
            payer = forced
        seen_kind.add(kind)
        if kind == "病假" and not forced: sick[who].add(d)
        if kind in rules["reminders"]["personal_leave"] and not forced: personal.add(who)
        for p in ps:
            if (who, d, p) in leave:
                err(w, f"{who} {d:%m/%d} 第{p}節重複登記，只計第一筆"); continue
            leave[who, d, p] = (sub, kind, payer)
            sub_at[sub, d, p].append(who)

    # 2. 超鐘點：本人上課給本人，請假則改給代課老師
    slots = {}
    for i, r in data["超鐘點課表"]:
        w = f"超鐘點課表 第{i}列"
        miss = [k for k in REQUIRED["超鐘點課表"] if not norm(r.get(k))]
        if miss: err(w, f"缺少{'、'.join(miss)}，這列沒有計入"); continue
        try:
            wd, ps = parse_weekday(r["星期"]), parse_periods(r["節次"], maxp)
            a = parse_date(r["起日"], year) if norm(r.get("起日")) else days[0]
            b = parse_date(r["迄日"], year) if norm(r.get("迄日")) else days[-1]
        except ValueError as e: err(w, f"{e}，這列沒有計入"); continue
        t, fund = norm(r["老師"]), norm(r["經費來源"])
        for d in school:
            if d.weekday() != wd or not a <= d <= b: continue
            for p in ps:
                if (t, d, p) in slots: err(w, f"{t} {d:%m/%d} 第{p}節在課表重複，只計第一筆"); continue
                slots[t, d, p] = fund
    for (t, d, p), fund in slots.items():
        name, note = t, ""
        if (t, d, p) in leave:
            name = leave[t, d, p][0]; note = f"代{t}"
        rate = rules["overtime_rates"].get(fund, rates["超鐘點費"])
        lines.append(Line(f"超鐘點-{fund}", "超鐘點費", fund, "", name, d, p, rate, note))

    # 3. 代課費：排除已由超鐘點支付的節次
    for (who, d, p), (sub, kind, payer) in leave.items():
        if (who, d, p) in slots: continue
        lines.append(Line(f"代課-{kind}({payer})", "代課費", kind, payer, sub, d, p, rates["代課費"], f"代{who}"))

    # 4. 統整課
    teach = {}
    for i, r in data["統整課"]:
        w = f"統整課 第{i}列"
        miss = [k for k in REQUIRED["統整課"] if not norm(r.get(k))]
        if miss: err(w, f"缺少{'、'.join(miss)}，這列沒有計入"); continue
        try: d, ps = parse_date(r["日期"], year), parse_periods(r["節次"], maxp)
        except ValueError as e: err(w, f"{e}，這列沒有計入"); continue
        t = norm(r["老師"])
        if d not in school: err(w, f"{d} 不是本月上課日，這列沒有計入"); continue
        for p in ps:
            if (t, d, p) in teach: err(w, f"{t} {d:%m/%d} 第{p}節重複登記，只計第一筆"); continue
            if (t, d, p) in leave: err(w, f"{t} {d:%m/%d} 第{p}節當天請假，統整課沒有計入"); continue
            teach[t, d, p] = 1
            lines.append(Line("統整課", "統整主題課費", "統整課", "", t, d, p, rates["統整課"], norm(r.get("處室"))))

    # 5. 交叉檢查
    for (s, d, p), who in sorted(sub_at.items()):
        at = f"{s} {d:%m/%d} 第{p}節"
        if len(who) > 1: err("代課衝突", f"{at}同時代{'、'.join(who)}的課（都已計入，請修正）")
        if (s, d, p) in leave: err("代課衝突", f"{at}自己也請假（已計入，請修正）")
        if (s, d, p) in slots: err("代課衝突", f"{at}自己有超鐘點課（都已計入，請修正）")
        if (s, d, p) in teach: err("代課衝突", f"{at}自己有統整課（都已計入，請修正）")
    for d in school:
        if d.isoformat() in rules.get("holidays", {}):
            tip("不上課日", f"{d.month}/{d.day} 是{rules['holidays'][d.isoformat()]}，但「不上課日」沒有登記，目前仍當成上課日計算")
    n = rules["reminders"]["sick_days"]
    for who, ds in sorted(sick.items()):
        run = best = []
        for d in school:
            run = run + [d] if d in ds else []
            if len(run) > len(best): best = run
        if len(best) >= n:
            tip("病假", f"{who} {best[0]:%m/%d} 起連續 {len(best)} 個上課日請病假，若為一次請假滿 3 日，應由學校支付；確認後在「指定付款」填公付")
    if personal:
        tip("事假", f"{'、'.join(sorted(personal))}：請查全學年事假、家庭照顧假、身心調適假合計是否超過 7 日，超過者由學校支付")
    for k, m in rules["confirm"].items():
        if k in seen_kind: tip(k, m)
    return sorted(lines, key=lambda x: (x.book, x.name, x.note, x.date, x.period)), issues


def when(ls):
    by = defaultdict(list)
    for x in ls: by[x.date].append(x.period)
    return "、".join(f"{d.month}/{d.day}({','.join(map(str, sorted(p)))})" for d, p in sorted(by.items()))


def registers(lines):
    """把逐節明細整理成清冊；命令列、Excel、網頁都用這一份。"""
    order, books = {"代課費": 0, "超鐘點費": 1, "統整主題課費": 2}, defaultdict(list)
    for x in lines: books[x.book].append(x)
    out = []
    for b in sorted(books, key=lambda b: (order[books[b][0].kind], books[b][0].payer, b)):
        k, g = books[b][0], defaultdict(list)
        for x in books[b]: g[x.name, x.note, x.rate].append(x)
        rows = [Row(nm, when(xs), len(xs), rate, len(xs) * rate, note) for (nm, note, rate), xs in sorted(g.items())]
        out.append(Reg(b, k.kind, k.sub, k.payer, rows))
    return out


def compare(lines, hand_rows):
    """只比對有填手算的清冊。回傳 [清冊, 姓名, 工具節數, 手算節數, 工具金額, 手算金額, 差額, 結果]"""
    mine, hand = defaultdict(lambda: [0, 0]), defaultdict(lambda: [0, 0])
    for x in lines: m = mine[norm(x.book), x.name]; m[0] += 1; m[1] += x.rate
    for i, r in hand_rows:
        h = hand[norm(r["清冊"]), norm(r["姓名"])]
        try: h[0] += float(norm(r["節數"]).replace(",", "")); h[1] += float(norm(r["金額"]).replace(",", ""))
        except ValueError: raise ValueError(f"手算對照 第{i}列的節數或金額不是數字") from None
    filled, rows = {b for b, _ in hand}, []
    for k in sorted(k for k in set(mine) | set(hand) if k[0] in filled):
        m, h = mine.get(k, [0, 0]), hand.get(k, [0, 0])
        rows.append([*k, m[0], h[0], m[1], h[1], m[1] - h[1], "相符" if m == h else "不符"])
    return rows


# ---------- 輸出 ----------
FONT = "標楷體"
thin = Side(style="thin", color="808080"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD, RED, YEL = (PatternFill("solid", fgColor=c) for c in ("DCE6F1", "F8CBAD", "FFF2CC"))
MONEY = "#,##0"


def put(ws, r, c, v, bold=False, fill=None, align="center", fmt=None, size=12, box=True):
    x = ws.cell(r, c, v.formula if isinstance(v, F) else v)
    if isinstance(v, F): ws.parent.cached[ws.title, x.coordinate] = v.value
    x.font = Font(name=FONT, size=size, bold=bold)
    x.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if box: x.border = BOX
    if fill: x.fill = fill
    if fmt: x.number_format = fmt
    return x


def page(ws, widths, repeat, landscape=True):
    for i, w in enumerate(widths, 1): ws.column_dimensions[L(i)].width = w
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{repeat}:{repeat}"
    ws.freeze_panes = f"A{repeat + 1}"


def title(ws, text, n):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    put(ws, 1, 1, text, True, size=16, box=False); ws.row_dimensions[1].height = 30


def table(ws, row, head, rows, left=(), money=(), fills=None):
    for c, h in enumerate(head, 1): put(ws, row, c, h, True, HEAD)
    for i, r in enumerate(rows):
        for c, v in enumerate(r, 1):
            put(ws, row + 1 + i, c, v, align="left" if c in left else "center",
                fmt=MONEY if c in money else None, fill=fills[i] if fills else None)
    return row + 1 + len(rows)


def fit_height(ws, r, text, width):
    units = sum(2 if ord(c) > 255 else 1 for c in text)
    ws.row_dimensions[r].height = max(24, 17 * -(-units // max(1, int(width * .8))) + 7)


def sheet_name(s):
    return re.sub(r"[\\/*?:\[\]]", "_", s)[:31]


def save(wb, out):
    """存檔並把算好的值寫進公式儲存格，讓手機預覽和 Excel 受保護的檢視也看得到金額。"""
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    vals = {f"xl/worksheets/sheet{i}.xml": {c: v for (t, c), v in wb.cached.items() if t == ws.title} for i, ws in enumerate(wb.worksheets, 1)}
    with zipfile.ZipFile(buf) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for n in src.namelist():
            data = src.read(n)
            if vals.get(n):
                data = re.sub(r'(<c r="([A-Z]+\d+)"[^>]*><f>[^<]*</f>)<v\s*(?:/>|></v>)',
                              lambda m: f"{m[1]}<v>{vals[n][m[2]]}</v>", data.decode("utf-8")).encode("utf-8")
            dst.writestr(n, data)


def write(path, lines, issues, data, rules, year, month):
    wb = Workbook(); wb.cached = {}; roc = f"{year - 1911}年{month}月"; school = rules["school_name"]
    regs = registers(lines)
    nerr = sum(i.level == "錯誤" for i in issues)

    # 清冊先建，檢查表用公式引用合計
    ws0, ws1 = wb.active, wb.create_sheet("待確認"); ws0.title = "核銷檢查表"
    total_ref = {}
    for k in regs:
        ws = wb.create_sheet(sheet_name(k.book))
        what = {"代課費": f"代課鐘點費（{k.sub}・{k.payer}）", "超鐘點費": f"超鐘點費（{k.sub}）", "統整主題課費": "統整主題課鐘點費"}[k.kind]
        title(ws, f"{school}{roc}{what}請領清冊", 8)
        for c, h in enumerate(["編號", "姓名", "日期（節次）", "節數", "單價", "金額", "備註", "簽章"], 1): put(ws, 2, c, h, True, HEAD)
        for r, x in enumerate(k.rows, 3):
            for c, v in enumerate([r - 2, x.name, x.when, x.count, x.rate, F(f"=D{r}*E{r}", x.amount), x.note, None], 1):
                put(ws, r, c, v, align="left" if c == 3 else "center", fmt=MONEY if c in (5, 6) else None)
            fit_height(ws, r, x.when, 46)
        r = len(k.rows) + 3; n, amt = sum(x.count for x in k.rows), sum(x.amount for x in k.rows)
        for c, v in enumerate(["合計", None, None, F(f"=SUM(D3:D{r-1})", n), None, F(f"=SUM(F3:F{r-1})", amt), None, None], 1):
            put(ws, r, c, v, True, fmt=MONEY if c in (4, 6) else None)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        for c, v in zip((1, 3, 5, 7), ("承辦人", "教務主任", "會計", "校長")): put(ws, r + 2, c, v, align="left", box=False)
        total_ref[k.book] = (F(f"='{ws.title}'!D{r}", n), F(f"='{ws.title}'!F{r}", amt))
        page(ws, [7, 13, 46, 8, 9, 12, 18, 16], 2)

    # 核銷檢查表
    title(ws0, f"{school}{roc}鐘點費核銷檢查表", 10)
    msg = f"還有 {nerr} 筆錯誤沒處理，請先看「待確認」，不要送核。" if nerr else "沒有錯誤。提醒事項請看「待確認」。"
    ws0.merge_cells("A2:J2"); put(ws0, 2, 1, msg, True, RED if nerr else YEL, "left")
    rows = [[k.kind, k.book, k.payer or "—", *total_ref[k.book], "工具產出"] + ["☐"] * 3 + [None] for k in regs]
    rows += [[k, x, "—", None, None, "自行製作"] + ["☐"] * 3 + [None] for k, xs in rules["manual_items"].items() for x in xs]
    end = table(ws0, 3, ["類別", "項目", "付款", "節數", "金額", "來源", "清冊完成", "已送核", "已核銷", "備註"], rows, left=(2,), money=(4, 5))
    for c in range(1, 11):
        put(ws0, end, c, {1: "工具產出合計", 4: F(f"=SUM(D4:D{end-1})", len(lines)), 5: F(f"=SUM(E4:E{end-1})", sum(x.rate for x in lines))}.get(c), True, fmt=MONEY if c in (4, 5) else None)
    ws0.merge_cells(start_row=end, start_column=1, end_row=end, end_column=3)
    dv = DataValidation(type="list", formula1='"☐,☑,本月無"'); ws0.add_data_validation(dv); dv.add(f"G4:I{end-1}")
    page(ws0, [16, 26, 8, 8, 12, 12, 11, 10, 10, 18], 3)

    # 待確認
    title(ws1, "待確認事項", 3)
    iss = sorted(issues, key=lambda i: i.level != "錯誤")
    table(ws1, 2, ["等級", "位置", "內容"], [list(i) for i in iss] or [["—", "—", "沒有待確認事項"]], left=(2, 3),
          fills=[RED if i.level == "錯誤" else YEL for i in iss] or [None])
    for r, i in enumerate(iss, 3): fit_height(ws1, r, i.msg, 80)
    page(ws1, [9, 22, 80], 2)

    # 個人彙總 / 自付應收
    ws = wb.create_sheet("個人彙總"); title(ws, f"{roc}個人應領彙總", 6)
    kinds = ["代課費", "超鐘點費", "統整主題課費"]; per = defaultdict(lambda: defaultdict(int))
    for x in lines: per[x.name][x.kind] += x.rate; per[x.name]["n"] += 1
    table(ws, 2, ["姓名", "總節數", *kinds, "合計"],
          [[n, v["n"], *[v[k] for k in kinds], F(f"=SUM(C{r}:E{r})", sum(v[k] for k in kinds))] for r, (n, v) in enumerate(sorted(per.items()), 3)], money=(3, 4, 5, 6))
    page(ws, [16, 10, 14, 14, 16, 14], 2, False)
    owe = defaultdict(list)
    for x in lines:
        if x.payer == "自付": owe[x.note[1:], x.name, x.sub].append(x)
    if owe:
        ws = wb.create_sheet("自付應收"); title(ws, f"{roc}請假老師自付代課費", 6)
        table(ws, 2, ["請假老師", "代課老師", "假別", "日期（節次）", "節數", "金額"],
              [[*k, when(v), len(v), sum(x.rate for x in v)] for k, v in sorted(owe.items())], left=(4,), money=(6,))
        page(ws, [14, 14, 14, 42, 8, 12], 2, False)

    # 手算對照
    bad = None
    if data["手算對照"]:
        rows = compare(lines, data["手算對照"]); bad = sum(r[-1] == "不符" for r in rows)
        fills = [RED if r[-1] == "不符" else None for r in rows]
        ws = wb.create_sheet("對帳結果", 2); title(ws, f"{roc}工具與手算對帳：{bad} 筆不符（只列有填手算的清冊）", 8)
        table(ws, 2, ["清冊", "姓名", "工具節數", "手算節數", "工具金額", "手算金額", "差額", "結果"], rows, left=(1,), money=(5, 6, 7), fills=fills)
        page(ws, [28, 14, 11, 11, 12, 12, 10, 10], 2)
    save(wb, path)
    return nerr, bad


def template(path, rules, sample=None):
    wb = Workbook(); wb.cached = {}; wb.remove(wb.active)
    tips = {
        "代課紀錄": "一列一位老師一天。節次只寫實際有課的節，例如 1,2,5 或 1-3。「指定付款」平常留空，要推翻預設時才填公付或自付。",
        "超鐘點課表": "每位老師固定的超鐘點節次。學期中異動才需要填起日、迄日。",
        "統整課": "行政老師當月實際上的統整課。",
        "不上課日": "國定假日、補假、校外活動等平日不上課的日子；六日不用填。",
        "手算對照": "選填。填入手算結果，工具會產生「對帳結果」。清冊名稱要和結果檔的工作表同名。",
    }
    for name, head in SHEETS.items():
        ws = wb.create_sheet(name)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(7, len(head)))
        put(ws, 1, 1, tips[name], align="left", box=False, size=11); ws.row_dimensions[1].height = 34
        for c, h in enumerate(head, 1): put(ws, 2, c, h, True, HEAD)
        for r, rec in enumerate((sample or {}).get(name, []), 3):
            for c, v in enumerate(rec, 1): put(ws, r, c, v)
        for c, h in enumerate(head, 1):
            ws.column_dimensions[L(c)].width = 30 if h == "清冊" else 20 if h in ("請假事由", "說明") else 14
            fmt = "yyyy/m/d" if h in ("日期", "起日", "迄日") else "@" if h in ("節次", "星期") else None
            if fmt:
                for r in range(3, 301): ws.cell(r, c).number_format = fmt
        lists = {"假別": ",".join(rules["leave"]), "指定付款": "公付,自付", "星期": "一,二,三,四,五"}
        for c, h in enumerate(head, 1):
            if h in lists:
                dv = DataValidation(type="list", formula1=f'"{lists[h]}"', allow_blank=True)
                ws.add_data_validation(dv); dv.add(f"{L(c)}3:{L(c)}300")
        ws.freeze_panes = "A3"
    wb.save(path)


def load_rules(p):
    return tomllib.loads(Path(p).read_text(encoding="utf-8-sig"))


def main():
    for f in (sys.stdout, sys.stderr):    # 非中文系統的終端機也不會因為印中文而中斷
        if hasattr(f, "reconfigure"): f.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="學校每月鐘點費核銷工具")
    ap.add_argument("--rules", default=str(Path(__file__).with_name("rules.toml")))
    sp = ap.add_subparsers(dest="cmd", required=True)
    t = sp.add_parser("template", help="產生空白輸入檔"); t.add_argument("out")
    r = sp.add_parser("run", help="計算並產生清冊"); r.add_argument("input"); r.add_argument("month"); r.add_argument("-o", "--out")
    a = ap.parse_args()
    try:
        rules = load_rules(a.rules)
        if a.cmd == "template":
            if Path(a.out).exists(): raise ValueError(f"{a.out} 已存在，不覆蓋")
            template(a.out, rules); print("已產生", a.out); return 0
        y, m = parse_month(a.month); out = a.out or f"核銷結果_{y-1911}-{m:02d}.xlsx"
        data = read_input(a.input); lines, issues = compute(data, rules, y, m)
        nerr, bad = write(out, lines, issues, data, rules, y, m)
    except (ValueError, OSError, tomllib.TOMLDecodeError) as e:
        print("無法完成：", e, file=sys.stderr); return 1
    print(f"{out}：{len(lines)} 節，{sum(x.rate for x in lines):,} 元；錯誤 {nerr} 筆，提醒 {len(issues)-nerr} 筆" + ("" if bad is None else f"；對帳不符 {bad} 筆"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
