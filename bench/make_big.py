"""Builds large base/mine/theirs workbooks for timing: python make_big.py OUTDIR [ROWS]."""
import copy, datetime as dt, random, sys
from openpyxl import Workbook

out = sys.argv[1]
n = int(sys.argv[2]) if len(sys.argv) > 2 else 20000
rnd = random.Random(42)
base = [[f"P-{i}", f"Item {i}", rnd.randint(1, 50), round(rnd.uniform(1, 500), 2),
         rnd.choice(["open", "closed"]), dt.datetime(2026, 1, 1) + dt.timedelta(days=i % 365)] for i in range(n)]

def edit(rows, seed):
    r = random.Random(seed)
    rows = copy.deepcopy(rows)
    for _ in range(n // 100):                       # 1% of cells changed
        rows[r.randrange(len(rows))][2] = r.randint(100, 999)
    for _ in range(n // 1000):                      # 0.1% rows inserted
        k = r.randrange(len(rows))
        rows.insert(k, [f"N{seed}-{k}", "new", 1, 1.0, "open", dt.datetime(2026, 6, 1)])
    for _ in range(n // 1000):                      # 0.1% rows deleted
        del rows[r.randrange(len(rows))]
    return rows

def build(path, rows):
    wb = Workbook(write_only=False)
    ws = wb.active
    ws.title = "Data"
    ws.append(["ID", "Item", "Qty", "Price", "Status", "Date", "Total"])
    for i, row in enumerate(rows, start=2):
        ws.append(row + [f"=C{i}*D{i}"])
    ws.cell(len(rows) + 3, 7, f"=SUM(G2:G{len(rows) + 1})")
    wb.save(path)

build(f"{out}/base.xlsx", base)
build(f"{out}/mine.xlsx", edit(base, 1))
build(f"{out}/theirs.xlsx", edit(base, 2))
