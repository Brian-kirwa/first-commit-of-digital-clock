import csv
import random
from datetime import datetime, timedelta

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

DAY_CODES = {"mon": 0, "tue": 1, "wed": 2, "thu": 3, "fri": 4, "sat": 5, "sun": 6}


# ------------------------------ INPUTS ------------------------------
def ask_int(prompt, minimum=1):
    while True:
        s = input(prompt).strip()
        if s.isdigit() and int(s) >= minimum:
            return int(s)
        print(f"  Please enter a number (at least {minimum}).")


def read_title():
    t = input("Title of the roster (e.g. Church Duty Roster - April 2026): ").strip()
    return t or "Duty Roster"


def read_names():
    print("\nPaste all names (one per line, or separated by commas).")
    print("Press ENTER on an empty line when finished:\n")
    lines = []
    while True:
        line = input()
        if not line.strip():
            if lines:
                break
            continue
        lines.append(line)
    text = "\n".join(lines).replace(",", "\n")
    names = [n.strip() for n in text.split("\n") if n.strip()]
    return list(dict.fromkeys(names))


def read_events():
    n = ask_int("\nHow many columns (events/duties) do you want? ")
    events = {}
    for i in range(1, n + 1):
        name = input(f"  Name of column {i}: ").strip() or f"Event {i}"
        size = ask_int(f"  How many people for '{name}'? ")
        events[name] = size
    return events


def parse_date(s):
    return datetime.strptime(s.strip(), "%d/%m/%Y")


def read_dates():
    print("\nDATES: either type a START date (e.g. 25/4/2026) and I will make the dates,")
    print("or type your own dates separated by commas (e.g. 25/4/2026, 2/5/2026, 9/5/2026)")
    while True:
        s = input("Dates: ").strip()
        try:
            if "," in s:
                return [parse_date(x) for x in s.split(",") if x.strip()]
            start = parse_date(s)
            break
        except ValueError:
            print("  Invalid date. Use day/month/year, e.g. 25/4/2026")

    count = ask_int("How many dates do you want? ")
    while True:
        w = input("Which weekdays? e.g. Sun,Wed  (press ENTER for every day): ").strip().lower()
        if not w:
            allowed = set(range(7))
            break
        try:
            allowed = {DAY_CODES[x.strip()[:3]] for x in w.split(",") if x.strip()}
            break
        except KeyError:
            print("  Use day names like Mon, Tue, Wed, Thu, Fri, Sat, Sun")

    dates, d = [], start
    while len(dates) < count:
        if d.weekday() in allowed:
            dates.append(d)
        d += timedelta(days=1)
    return dates


# ------------------------------ ROSTER ------------------------------
def build_roster(names, events, dates):
    per_day = sum(events.values())
    if len(names) < per_day:
        raise ValueError(f"Each day needs {per_day} different people, but you gave only {len(names)} names.")

    count = {n: 0 for n in names}
    last = {n: -99 for n in names}
    rows = []
    for idx, date in enumerate(dates):
        ranked = sorted(names, key=lambda n: (count[n], last[n], random.random()))
        today = ranked[:per_day]
        random.shuffle(today)
        row = {"Date": date.strftime("%A\n%d/%m/%Y")}
        i = 0
        for event, size in events.items():
            row[event] = "\n".join(today[i:i + size])   # names on separate lines
            i += size
        for n in today:
            count[n] += 1
            last[n] = idx
        rows.append(row)
    return rows, count


# ------------------------------ OUTPUT ------------------------------
def print_table(title, rows):
    cols = list(rows[0].keys())
    widths = {c: max(len(c), *(len(l) for r in rows for l in r[c].split("\n"))) for c in cols}
    line = "+" + "+".join("-" * (widths[c] + 2) for c in cols) + "+"
    total = len(line)
    print("\n" + title.center(total))
    print(line)
    print("| " + " | ".join(c.center(widths[c]) for c in cols) + " |")
    print(line)
    for r in rows:
        cells = {c: r[c].split("\n") for c in cols}
        height = max(len(v) for v in cells.values())
        for k in range(height):
            parts = [(cells[c][k] if k < len(cells[c]) else "").ljust(widths[c]) for c in cols]
            print("| " + " | ".join(parts) + " |")
        print(line)


def save_xlsx(title, rows, filename="duty_roster.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Roster"
    cols = list(rows[0].keys())
    side = Side(style="thin")
    border = Border(left=side, right=side, top=side, bottom=side)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    ws["A1"] = title
    ws["A1"].font = Font(size=16, bold=True)
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 32

    for j, c in enumerate(cols, 1):
        cell = ws.cell(row=2, column=j, value=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="305496")
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[2].height = 24

    for i, r in enumerate(rows, 3):
        lines = 1
        for j, c in enumerate(cols, 1):
            cell = ws.cell(row=i, column=j, value=r[c])
            cell.alignment = center
            cell.border = border
            lines = max(lines, r[c].count("\n") + 1)
        ws.row_dimensions[i].height = 16 * lines + 6

    for j, c in enumerate(cols, 1):
        longest = max(len(c), *(len(l) for r in rows for l in r[c].split("\n")))
        ws.column_dimensions[get_column_letter(j)].width = longest + 6
    wb.save(filename)
    return filename


def save_csv(rows, filename="duty_roster.csv"):
    with open(filename, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    return filename


# ------------------------------- MAIN -------------------------------
if __name__ == "__main__":
    title = read_title()
    names = read_names()
    print(f"\n{len(names)} names received.")
    events = read_events()
    dates = read_dates()

    rows, count = build_roster(names, events, dates)
    print_table(title, rows)

    out = save_xlsx(title, rows) if HAS_XLSX else save_csv(rows)
    print(f"\nSaved to {out}")
    if not HAS_XLSX:
        print("(For a nicer Excel file with a title, run:  pip install openpyxl)")
    print("Times each person is on duty:", sorted(set(count.values())))