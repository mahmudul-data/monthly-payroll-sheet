"""Creates fictional employees, attendance and overtime for "Northfield Trading", November 2026."""
import csv, random, datetime as dt
from pathlib import Path
YEAR, MONTH, DAYS = 2026, 11, 30
HOLIDAYS = {26}                       # one public holiday, invented for the sample
FIRST = "Adam Nora Ivan Lena Marco Priya Omar Tessa Felix Grace Hugo Mina Peter Sofia Victor Wendy Yusuf Clara Dennis Elena Frank Holly Isaac Julia".split()
LAST = "Hart Lowe Pike Marsh Reed Shaw Cole Dunn Frost Gray Hale Kerr Lane Moss Nash Park Quinn Ross Snow Todd Vance Webb York Bell".split()
JOBS = [("Sales", "Sales officer", 1500), ("Sales", "Sales manager", 2600), ("Warehouse", "Warehouse helper", 1050), ("Warehouse", "Store keeper", 1400),
        ("Delivery", "Driver", 1250), ("Office", "Accountant", 2100), ("Office", "Office assistant", 1150), ("Production", "Packing operator", 1100)]

if __name__ == "__main__":
    random.seed(77); D = Path(__file__).parent / "data"; D.mkdir(exist_ok=True)
    random.shuffle(LAST); emp, att, ot = [], [], []
    for i in range(24):
        dept, job, base = JOBS[i % 8]; eid = f"E{101+i}"
        emp.append([eid, f"{FIRST[i]} {LAST[i]}", dept, job, base + random.choice([0, 0, 50, 100, 150]), random.choice([60, 80, 100]), random.choice([0, 0, 0, 0, 100, 150, 200])])
        a, o = [eid], [eid]
        for d in range(1, DAYS + 1):
            wd = dt.date(YEAR, MONTH, d).weekday()
            s = "W" if wd == 6 else "H" if d in HOLIDAYS else random.choices("PALT", [91, 3, 3, 3])[0]
            a.append(s); o.append(random.choices([0, 1, 1.5, 2, 3], [70, 10, 8, 8, 4])[0] if s in "PT" else 0)
        att.append(a); ot.append(o)
    days = [str(d) for d in range(1, DAYS + 1)]
    for name, head, rows in (("employees", ["id", "name", "department", "job", "basic_salary", "allowance", "advance"], emp), ("attendance", ["id"] + days, att), ("overtime", ["id"] + days, ot)):
        with open(D / f"{name}.csv", "w", newline="", encoding="utf8") as f: w = csv.writer(f); w.writerow(head); w.writerows(rows)
    print(len(emp), "employees")
