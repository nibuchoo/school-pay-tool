"""python test_pay.py — 每個案例的答案都是人工推算寫死的。2026/11/1 是星期日。"""
import copy, datetime as dt, unittest
from pathlib import Path
import pay
R = pay.load_rules(Path(__file__).with_name("rules.toml"))

def go(sub=(), ot=(), it=(), off=(), rules=R, y=2026, m=11):
    d = {"代課紀錄": sub, "超鐘點課表": ot, "統整課": it, "不上課日": off, "手算對照": ()}
    d = {k: [(i, dict(zip(pay.SHEETS[k], r))) for i, r in enumerate(v, 3)] for k, v in d.items()}
    return pay.compute(d, rules, y, m)
def tot(lines):
    o = {}
    for x in lines: o[x.book, x.name] = o.get((x.book, x.name), 0) + x.rate
    return o
def errs(iss): return [i.msg for i in iss if i.level == "錯誤"]

class T(unittest.TestCase):
    def test_public_and_self(self):
        l, i = go([("11/3", "甲", "乙", "公假", "1,2,3"), ("11/4", "甲", "乙", "生理假", "1-2")])
        self.assertEqual(tot(l), {("代課-公假(公付)", "乙"): 1215, ("代課-生理假(自付)", "乙"): 810}); self.assertEqual(i, [])
    def test_overtime_month(self):               # 11 月有 5 個週一(2,9,16,23,30)
        l, _ = go(ot=[("甲", "一", "5", "教育部")]); self.assertEqual(tot(l), {("超鐘點-教育部", "甲"): 2025})
    def test_overtime_goes_to_sub_not_double(self):  # 週二 4 次；11/3 第 5 節是超鐘點、第 1 節不是
        l, _ = go([("11/3", "甲", "乙", "病假", "1,5")], [("甲", "二", "5", "薪傳")])
        self.assertEqual(tot(l), {("超鐘點-薪傳", "甲"): 1215, ("超鐘點-薪傳", "乙"): 405, ("代課-病假(自付)", "乙"): 405}); self.assertEqual(len(l), 5)
    def test_holiday(self):
        l, i = go([("11/2", "甲", "乙", "公假", "1")], [("甲", "一", "5", "教育部")], off=[("2026/11/2", "補假")])
        self.assertEqual(tot(l), {("超鐘點-教育部", "甲"): 1620}); self.assertEqual(len(errs(i)), 1)
    def test_date_range(self):
        l, _ = go(ot=[("甲", "一", "5", "教育部", "11/10", "11/23")]); self.assertEqual(len(l), 2)
    def test_duplicate_counted_once(self):
        l, i = go([("11/3", "甲", "乙", "公假", "1"), ("11/3", "甲", "丙", "公假", "1")])
        self.assertEqual(tot(l), {("代課-公假(公付)", "乙"): 405}); self.assertEqual(len(errs(i)), 1)
    def test_conflicts(self):
        _, i = go([("11/3", "甲", "乙", "公假", "1"), ("11/3", "丙", "乙", "公假", "1")], [("乙", "二", "1", "教育部")])
        self.assertEqual(len(errs(i)), 2)
    def test_bad_rows_excluded(self):
        l, i = go([("11/7", "甲", "乙", "公假", "1"), ("12/1", "甲", "乙", "公假", "1"), ("11/3", "甲", "乙", "怪假", "1"), ("11/3", "甲", "乙", "公假", "整日"),
                   ("11/3", "甲", "甲", "公假", "1"), ("11/3", "甲", None, "公假", "1"), ("11/3", "甲", "乙", "公假", "8"), ("11/31", "甲", "乙", "公假", "1")])
        self.assertEqual(l, []); self.assertEqual(len(errs(i)), 8)
    def test_sick_over_weekend_and_override(self):   # 11/5 四、11/6 五、11/9 一
        rows = [(d, "甲", "乙", "病假", "1") for d in ("11/5", "11/6", "11/9")]
        l, i = go(rows); self.assertTrue(any("連續 3" in x.msg for x in i)); self.assertEqual(tot(l), {("代課-病假(自付)", "乙"): 1215})
        l, i = go([(*r, "", "公付") for r in rows]); self.assertEqual(tot(l), {("代課-病假(公付)", "乙"): 1215}); self.assertEqual(i, [])
    def test_integrated(self):
        l, i = go([("11/3", "甲", "乙", "公假", "3")], it=[("11/3", "2,3", "甲", "教務處")])
        self.assertEqual(tot(l), {("代課-公假(公付)", "乙"): 405, ("統整課", "甲"): 405}); self.assertEqual(len(errs(i)), 1)
    def test_swap(self):
        l, i = go([("11/3", "甲", "自行調課", "事假", "1,5")], [("甲", "二", "5", "教育部")])
        self.assertEqual(tot(l), {("超鐘點-教育部", "甲"): 1620}); self.assertEqual(errs(i), []); self.assertEqual(len(i), 1)
    def test_national_holiday_reminder(self):    # 2026/12/25 週五；12 月有 4 個週五
        l, i = go(ot=[("甲", "五", "1", "教育部")], m=12); self.assertEqual(len(l), 4); self.assertEqual([x.where for x in i], ["不上課日"])
        l, i = go(ot=[("甲", "五", "1", "教育部")], off=[("2026-12-25", "")], m=12); self.assertEqual(len(l), 3); self.assertEqual(i, [])
    def test_cached_values(self):                # 不經 Excel 重算也讀得到金額
        import io; from openpyxl import load_workbook
        d = {k: [] for k in pay.SHEETS}; d["代課紀錄"] = [(3, dict(zip(pay.SHEETS["代課紀錄"], ("11/3", "甲", "乙", "公假", "1,2"))))]
        d["手算對照"] = [(3, {"清冊": "代課-公假(公付)", "姓名": "乙", "節數": 2, "金額": "810"})]
        l, i = pay.compute(d, R, 2026, 11); b = io.BytesIO(); self.assertEqual(pay.write(b, l, i, d, R, 2026, 11), (0, 0))
        w = load_workbook(b, data_only=True); self.assertEqual([w["代課-公假(公付)"][c].value for c in ("F3", "D4", "F4")], [810, 2, 810])
        self.assertEqual(w["核銷檢查表"]["E4"].value, 810); self.assertEqual(w["個人彙總"]["F3"].value, 810)
    def test_fund_rate(self):
        r = copy.deepcopy(R); r["overtime_rates"]["薪傳"] = 500
        self.assertEqual(tot(go(ot=[("甲", "二", "1", "薪傳")], rules=r)[0]), {("超鐘點-薪傳", "甲"): 2000})
    def test_formats(self):
        for v in ("115/11/3", "2026-11-03", "11月3日", "11/3(二)", "115.11.3", dt.datetime(2026, 11, 3)): self.assertEqual(pay.parse_date(v, 2026), dt.date(2026, 11, 3))
        for v in ("1,2,3", "1-3", "第1~3節", "１、２、３", "1.2.3"): self.assertEqual(pay.parse_periods(v, 7), [1, 2, 3])
        self.assertEqual(pay.parse_periods(3.0, 7), [3]); self.assertEqual(pay.parse_month("115-11"), (2026, 11)); self.assertEqual(pay.parse_weekday("週三"), 2)
if __name__ == "__main__": unittest.main()
