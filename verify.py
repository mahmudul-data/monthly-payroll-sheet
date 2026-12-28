"""Recomputes the payroll from the CSV files without the workbook formulas and compares every result."""
import csv
from decimal import Decimal as X, ROUND_HALF_UP
from pathlib import Path
import openpyxl
D = Path(__file__).parent; rd = lambda n: list(csv.reader(open(D / f"data/{n}.csv", encoding="utf8")))[1:]
wb = openpyxl.load_workbook(D / "Monthly_Payroll_Sheet.xlsx", data_only=True); p = wb["Payroll"]; n = 0; tot = [X(0)] * 3
r2 = lambda v: v.quantize(X("0.01"), ROUND_HALF_UP)
def eq(a, b, w):
    global n; n += 1; assert (a == b) if isinstance(b, str) else abs(float(a) - float(b)) < 0.006, (w, a, b)
dept = {}
for i, (e, a, o) in enumerate(zip(rd("employees"), rd("attendance"), rd("overtime"))):
    basic, allow, adv = map(X, e[4:7]); day = basic / 30; marks = a[1:]; h = sum(map(X, o[1:]))
    ot = r2(h * day / 8 * X("1.5")); gross = basic + allow + ot; ab = r2(marks.count("A") * day); late = r2((marks.count("T") // 3) * day)
    pf = r2(basic * X("0.05")); tax = r2(max(X(0), gross - ab - late - 2000) * X("0.10")); ded = ab + late + pf + tax + adv; net = gross - ded
    for c, v in zip(range(1, 17), [e[0], e[1], e[2], basic, allow, 30 - marks.count("A"), h, ot, gross, ab, late, pf, tax, adv, ded, net]): eq(p.cell(5+i, c).value, v, (e[0], c))
    tot = [x + y for x, y in zip(tot, (gross, ded, net))]; dept[e[2]] = dept.get(e[2], X(0)) + net
    if e[0] == wb["Payslip"]["F4"].value: eq(wb["Payslip"]["F19"].value, net, "payslip")
for c, v in zip((9, 15, 16), tot): eq(p.cell(29, c).value, v, "total")
s = wb["Summary"]
for r in range(12, 17): eq(s.cell(r, 9).value, dept[s.cell(r, 2).value], "department")
eq(s["F33"].value, "OK", "check")
bad = [(w.title, c.coordinate, c.value) for w in wb for l in w.iter_rows() for c in l if isinstance(c.value, str) and c.value.startswith("#")]
assert not bad, bad
print(f"OK: {n} values match, 0 formula errors, net pay {tot[2]:,}")
