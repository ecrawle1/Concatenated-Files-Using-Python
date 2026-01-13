import re
import os
from decimal import Decimal, ROUND_HALF_UP

print("Working directory:", os.getcwd())

INFILE = "input.txt"
OUTFILE = "output.txt"
MAX_COLS = 500

def to6(s: str) -> str:
    n = Decimal(s)
    v = (n * Decimal("1000")).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return f"{int(v):06d}"

# Case 1: line ends with TWO numbers (optional leading N before first number)
pat_two = re.compile(r'(.*?)(N?)(\d+(?:\.\d+)?)[ \t]+(\d+(?:\.\d+)?)(\s*)$')

# Case 2: line ends with ONE number (optional leading N)
pat_one = re.compile(r'(.*?)(N?)(\d+(?:\.\d+)?)(\s*)$')

changed = 0
total = 0

with open(INFILE, "r", encoding="utf-8") as f:
    lines = f.readlines()

out_lines = []
for line in lines:
    total += 1
    s = line.rstrip("\n")

    m2 = pat_two.search(s)
    if m2:
        prefix = m2.group(1)
        leadN  = m2.group(2)
        first  = to6(m2.group(3))
        second = to6(m2.group(4))
        suffix = m2.group(5)
        newline = prefix + leadN + first + second + suffix
        out_lines.append(newline[:MAX_COLS] + "\n")
        changed += 1
        continue

    m1 = pat_one.search(s)
    if m1:
        prefix = m1.group(1)
        leadN  = m1.group(2)
        first  = to6(m1.group(3))
        suffix = m1.group(4)
        newline = prefix + leadN + first + "000000" + suffix
        out_lines.append(newline[:MAX_COLS] + "\n")
        changed += 1
        continue

    out_lines.append(line[:MAX_COLS] + "\n")


with open(OUTFILE, "w", encoding="utf-8") as f:
    f.writelines(out_lines)

print(f"Done. Lines read: {total}. Lines changed: {changed}. Wrote: {OUTFILE}")
