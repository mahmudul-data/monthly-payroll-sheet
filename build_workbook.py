"""Builds Monthly_Payroll_Sheet.xlsx: attendance, overtime, deductions, payslip. Works in Excel and Google Sheets."""
import csv, datetime as dt
from pathlib import Path
from sheet_kit import *
from generate_data import YEAR, MONTH, DAYS
D = Path(__file__).parent; OUT = D / "Monthly_Payroll_Sheet.xlsx"
rd = lambda n: list(csv.reader(open(D / f"data/{n}.csv", encoding="utf8")))[1:]
E, AT, OT = rd("employees"), rd("attendance"), rd("overtime"); N = len(E); F, Z = 5, 4 + N
k = Kit(OUT, "Monthly Payroll Sheet"); U, U2 = '"$"#,##0', '"$"#,##0.00'
su = k.sheet("Summary", [2] + [13] * 9 + [2], TEAL); pay = k.sheet("Payroll", [8, 18, 12] + [10.5] * 14, TEAL); slip = k.sheet("Payslip", [3, 24, 16, 4, 24, 16, 3], TEAL)
att = k.sheet("Attendance", [8, 18] + [3.6] * DAYS + [8] * 5, NAVY); ov = k.sheet("Overtime", [8, 18] + [4.2] * DAYS + [9], NAVY)
em = k.sheet("Employees", [8, 20, 14, 20, 13, 12, 12], NAVY); se = k.sheet("Settings", [34, 16, 70], GREY)

# ---- Settings
k.title(se, "Settings", "Change the blue values, every sheet follows", 2)
S = [("Company", "Northfield Trading", None, ""), ("Month (first day)", dt.datetime(YEAR, MONTH, 1), "mmmm yyyy", "Weekday letters on Attendance and Overtime follow this date"),
     ("Hours per day", 8, "0", "Used for the hourly rate"), ("Overtime multiplier", 1.5, "0.0", "Hourly rate x this value"),
     ("Late days that cost one day", 3, "0", "Every 3 late marks = 1 day deducted"), ("Provident fund", 0.05, "0.0%", "Share of basic salary"),
     ("Tax-free pay per month", 2000, U, "Example rule, replace with your local rule"), ("Tax rate above that", 0.10, "0.0%", "Example rule, replace with your local rule")]
k.header(se, 3, 0, ["Setting", "Value", "Note"], align="left")
for i, (a, v, nf, note) in enumerate(S):
    fm = k.cell(nf, font_color=INPUT, align="right"); se.write(4+i, 0, a, k.cell()); se.write(4+i, 2, note, k.cell(font_color=GREY))
    (se.write_datetime if isinstance(v, dt.datetime) else se.write)(4+i, 1, v, fm)
s = lambda i: f"Settings!$B${5+i}"

# ---- Employees
k.title(em, "Employees", "Salary data, one row per person", 6)
k.header(em, 3, 0, ["ID", "Name", "Department", "Job", "Basic salary", "Allowance", "Advance"])
for i, r in enumerate(E):
    for j, v in enumerate(r): em.write(4+i, j, float(v) if j > 3 else v, k.cell(U if j > 3 else None, font_color=INPUT if j > 3 else TEXT))
em.freeze_panes(4, 2)

# ---- Attendance / Overtime grids
def grid(ws, title, sub, rows, num):
    k.title(ws, title, sub, 1 + DAYS + (1 if num else 5)); ws.set_row(2, 15); small = k.fmt(font_size=9, font_color=GREY, align="center")
    k.header(ws, 3, 0, ["ID", "Name"])
    for d in range(DAYS):
        k.f(ws, (2, 2+d), f'=MID("SMTWTFS",WEEKDAY({s(1)}+{d}),1)', small); ws.write(3, 2+d, d+1, k.cell(bold=True, bg_color=TEAL, font_color="white", align="center", font_size=9))
    for i, r in enumerate(rows):
        for j in (0, 1): k.f(ws, (4+i, j), f"=Employees!{'AB'[j]}{5+i}", k.cell())
        for d, v in enumerate(r[1:]):
            c = k.cell("0.0;;", align="center", font_size=9) if num else k.cell(align="center", font_size=9)
            ws.write(4+i, 2+d, float(v) if num else v, c)
    ws.freeze_panes(4, 2)
grid(att, "Attendance", "P present, T late, A absent, L paid leave, H holiday, W weekly day off", AT, False); grid(ov, "Overtime hours", "Extra hours per day", OT, True)
a1, a2 = "C", xlsxwriter.utility.xl_col_to_name(1 + DAYS); grid_ = lambda i: f"${a1}{5+i}:${a2}{5+i}"
k.header(att, 3, 2 + DAYS, ["On time", "Late", "Absent", "Leave", "Paid days"]); k.header(ov, 3, 2 + DAYS, ["Total"])
col = lambda x: xlsxwriter.utility.xl_col_to_name(2 + DAYS + x)
for i in range(N):
    for x, q in enumerate("PTAL"): k.f(att, (4+i, 2+DAYS+x), f'=COUNTIF({grid_(i)},"{q}")', k.cell("0", align="center", bg_color=LIGHT))
    k.f(att, (4+i, 6+DAYS), f'=COUNTA({grid_(i)})-{col(2)}{5+i}', k.cell("0", align="center", bg_color=LIGHT, bold=True)); k.f(ov, (4+i, 2+DAYS), f"=SUM({grid_(i)})", k.cell("0.0", align="center", bg_color=LIGHT, bold=True))
area = f"C5:{a2}{Z}"
for q, bg, fg in (("A", "#F9D9D6", "#9C2B22"), ("L", "#DCE9F7", "#1F4FBF"), ("T", "#FCE9D2", "#8A4B08"), ("H", "#D8F0EC", "#0B6B5E"), ("W", "#EDF1F4", GREY)):
    att.conditional_format(area, {"type": "cell", "criteria": "==", "value": f'"{q}"', "format": k.wb.add_format({"bg_color": bg, "font_color": fg})})
att.data_validation(area, {"validate": "list", "source": list("PTALHW")}); ov.conditional_format(area, {"type": "cell", "criteria": ">", "value": 0, "format": k.wb.add_format({"bg_color": "#D8F0EC"})})

# ---- Payroll
H = ["ID", "Name", "Department", "Basic", "Allowance", "Paid days", "OT hours", "OT pay", "Gross pay", "Absence", "Late", "Provident fund", "Tax", "Advance", "Total deductions", "Net pay"]
k.title(pay, "Payroll", "Everything here is calculated, do not type on this sheet", 15); k.header(pay, 3, 0, H); pay.set_row(3, 32)
for i in range(N):
    e = 5 + i; day = f"D{e}/DAY(EOMONTH({s(1)},0))"
    FO = [f"=Employees!A{e}", f"=Employees!B{e}", f"=Employees!C{e}", f"=Employees!E{e}", f"=Employees!F{e}", f"=Attendance!{col(4)}{e}", f"=Overtime!{col(0)}{e}",
          f"=ROUND(G{e}*{day}/{s(2)}*{s(3)},2)", f"=D{e}+E{e}+H{e}", f"=ROUND(Attendance!{col(2)}{e}*{day},2)", f"=ROUND(INT(Attendance!{col(1)}{e}/{s(4)})*{day},2)",
          f"=ROUND(D{e}*{s(5)},2)", f"=ROUND(MAX(0,I{e}-J{e}-K{e}-{s(6)})*{s(7)},2)", f"=Employees!G{e}", f"=SUM(J{e}:N{e})", f"=I{e}-O{e}"]
    for j, fo in enumerate(FO): k.f(pay, (4+i, j), fo, k.cell(None if j < 3 else "0" if j == 5 else "0.0" if j == 6 else '#,##0.00;-#,##0.00;"-"', bold=j in (8, 15), bg_color=LIGHT if j in (8, 14, 15) else "white"))
t = dict(bold=True, bg_color="#E7F5F3", top=2, top_color=TEAL); pay.write(Z, 0, "Total", k.cell(**t)); pay.write(Z, 1, "", k.cell(**t)); pay.write(Z, 2, "", k.cell(**t))
for j in range(3, 16): L = xlsxwriter.utility.xl_col_to_name(j); k.f(pay, (Z, j), f"=SUM({L}5:{L}{Z})", k.cell("0" if j == 5 else "0.0" if j == 6 else "#,##0.00", **t))
pay.freeze_panes(4, 2)

# ---- Payslip
k.title(slip, "Payslip", "Choose an employee ID, the payslip fills itself", 6)
k.f(slip, "B4", f"={s(0)}", k.fmt(bold=True, font_size=16, font_color=NAVY)); k.f(slip, "B5", f'="Payslip for "&TEXT({s(1)},"mmmm yyyy")', k.fmt(font_color=GREY)); slip.set_row(3, 26)
slip.write("E4", "Employee ID", k.fmt(align="right", font_color=GREY)); slip.write("F4", E[5][0], k.fmt(bold=True, align="center", bg_color="#FFF6E9", border=1, border_color=AMBER, font_size=13))
slip.data_validation("F4", {"validate": "list", "source": f"=Employees!$A$5:$A${Z}"})
look = lambda sh, c_, idc="A": f"INDEX({sh}!${c_}$5:${c_}${Z},MATCH($F$4,{sh}!$A$5:$A${Z},0))"
for r, a, fo, b, fo2 in ((6, "Name", look("Employees", "B"), "Paid days", look("Payroll", "F")), (7, "Department", look("Employees", "C"), "Absent days", look("Attendance", col(2))), (8, "Job", look("Employees", "D"), "Late marks", look("Attendance", col(1)))):
    slip.write(r, 1, a, k.fmt(font_color=GREY)); k.f(slip, (r, 2), "=" + fo, k.fmt(bold=True)); slip.write(r, 4, b, k.fmt(font_color=GREY)); k.f(slip, (r, 5), "=" + fo2, k.fmt(bold=True, num_format="0"))
k.header(slip, 10, 1, ["Earnings", "Amount"]); k.header(slip, 10, 4, ["Deductions", "Amount"], bg=NAVY)
L_, R_ = [("Basic salary", "D"), ("Allowance", "E"), ("Overtime pay", "H")], [("Absence", "J"), ("Late", "K"), ("Provident fund", "L"), ("Tax", "M"), ("Advance", "N")]
for i in range(5):
    for c0, X in ((1, L_), (4, R_)):
        if i < len(X): slip.write(11+i, c0, X[i][0], k.cell()); k.f(slip, (11+i, c0+1), "=" + look("Payroll", X[i][1]), k.cell("#,##0.00"))
        else: slip.write(11+i, c0, "", k.cell()); slip.write(11+i, c0+1, "", k.cell())
for c0, a, x in ((1, "Gross pay", "I"), (4, "Total deductions", "O")): slip.write(16, c0, a, k.cell(bold=True, bg_color=LIGHT)); k.f(slip, (16, c0+1), "=" + look("Payroll", x), k.cell("#,##0.00", bold=True, bg_color=LIGHT))
slip.set_row(18, 34); k.merged(slip, 18, 1, 18, 4, "  Net pay", k.fmt(bg_color=TEAL, font_color="white", bold=True, font_size=16)); k.f(slip, (18, 5), "=" + look("Payroll", "P"), k.fmt(bg_color=TEAL, font_color="white", bold=True, font_size=16, num_format=U2))
slip.write(20, 1, "Prepared by: ____________________", k.fmt(font_color=GREY)); slip.write(20, 4, "Received by: ____________________", k.fmt(font_color=GREY)); slip.fit_to_pages(1, 1)

# ---- Summary
k.title(su, "Northfield Trading: payroll summary", "Attendance, overtime, deductions, net pay", 10); su.set_row(2, 8)
k.f(su, "B4", f'=TEXT({s(1)},"mmmm yyyy")&", {N} employees"', k.fmt(bold=True, font_size=14, font_color=NAVY)); su.set_row(3, 24); su.set_row(4, 8)
T = Z + 1
k.card(su, 5, 1, 3, "Net pay", f"=Payroll!P{T}", U, f'="gross "&TEXT(Payroll!I{T},"$#,##0")'); k.card(su, 5, 4, 2, "Overtime pay", f"=Payroll!H{T}", U, f'=TEXT(Payroll!G{T},"0.0")&" hours"')
k.card(su, 5, 6, 2, "Deductions", f"=Payroll!O{T}", U, f'=TEXT(Payroll!O{T}/Payroll!I{T},"0.0%")&" of gross"')
k.card(su, 5, 8, 2, "Absent days", f"=SUM(Attendance!{col(2)}5:{col(2)}{Z})", "0", f'=SUM(Attendance!{col(1)}5:{col(1)}{Z})&" late marks"')
k.section(su, 9, 1, 9, "By department"); k.header(su, 10, 1, ["Department", "People", "Basic", "OT hours", "OT pay", "Gross pay", "Deductions", "Net pay", "Share of net"])
dep = ["Sales", "Office", "Warehouse", "Delivery", "Production"]
for i, d in enumerate(dep):
    e = 12 + i; su.write(e-1, 1, d, k.cell()); k.f(su, f"C{e}", f"=COUNTIF(Payroll!$C$5:$C${Z},B{e})", k.cell("0"))
    for c_, p, nf in (("D", "D", U), ("E", "G", "0.0"), ("F", "H", U), ("G", "I", U), ("H", "O", U), ("I", "P", U)): k.f(su, f"{c_}{e}", f"=SUMIFS(Payroll!${p}$5:${p}${Z},Payroll!$C$5:$C${Z},$B{e})", k.cell(nf))
    k.f(su, f"J{e}", f"=I{e}/Payroll!$P${T}", k.cell("0.0%"))
su.write("B17", "Total", k.cell(bold=True, bg_color=LIGHT))
for c_, nf in zip("CDEFGHIJ", ("0", U, "0.0", U, U, U, U, "0.0%")): k.f(su, f"{c_}17", f"=SUM({c_}12:{c_}16)", k.cell(nf, bold=True, bg_color=LIGHT))
su.insert_chart("B19", k.chart("bar", "Net pay by department", [("Net pay", "=Summary!$B$12:$B$16", "=Summary!$I$12:$I$16", TEAL)], 424, 250, U, labels=True, gap=45))
su.insert_chart("B19", k.chart("bar", "Overtime hours by department", [("OT hours", "=Summary!$B$12:$B$16", "=Summary!$E$12:$E$16", AMBER)], 424, 250, "0.0", labels=True, gap=45), {"x_offset": 440})
su.write("B33", "Check: gross minus deductions equals net", k.fmt(font_color=GREY)); k.f(su, "F33", f'=IF(ABS(Payroll!I{T}-Payroll!O{T}-Payroll!P{T})<0.01,"OK","CHECK")', k.fmt(bold=True, font_color=TEAL)); su.fit_to_pages(1, 1); su.print_area(0, 0, 33, 10)
k.guide([("1. Settings", "Set the month, overtime multiplier, provident fund and tax rule. The tax rule is an example, not legal advice."), ("2. Employees", "Add names and salaries. The blue amounts are typed in."),
         ("3. Attendance", "Mark each day: P, T, A, L, H or W. Days marked absent are deducted, paid leave is not."), ("4. Overtime", "Type the extra hours per day."),
         ("5. Payslip", "Choose an employee ID in the orange cell, then print or save as PDF."), ("About the data", "Northfield Trading and all employees are made up for this sample.")])
su.activate(); k.close(); print(OUT)
