import csv
import random
from datetime import datetime, timedelta

# ---------------- SETTINGS (change these if needed) ----------------
NUM_DAYS = 17
EVENTS = {
    "Tithe and Offerings": 3,
    "Food Warming": 3,
    "Welcoming": 2,
}
OUTPUT_FILE = "duty_roster.csv"
# --------------------------------------------------------------------


def read_names():
    print("Paste all names (one per line, or separated by commas).")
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
    # remove duplicates but keep order
    return list(dict.fromkeys(names))



def read_start_date():
    while True:
        s = input("\nStart date (day/month/year, e.g. 25/4/2026): ").strip()
        try:
            return datetime.strptime(s, "%d/%m/%Y")
        except ValueError:
            print("Invalid date. Please use the format 25/4/2026")


def read_step():
    s = input("Days between each event date (1 = every day, 7 = weekly) [1]: ").strip()
    return int(s) if s.isdigit() and int(s) > 0 else 1


def build_roster(names, start_date, step):
    per_day = sum(EVENTS.values())
    if len(names) < per_day:
        raise ValueError(f"You need at least {per_day} names, but only {len(names)} were given.")

    count = {n: 0 for n in names}        # how many times each person served
    last_day = {n: -99 for n in names}   # last day index each person served
    rows = []

    for d in range(NUM_DAYS):
        # Pick people who have served the least, and not recently (random tie-break)
        ranked = sorted(names, key=lambda n: (count[n], last_day[n], random.random()))
        today = ranked[:per_day]
        random.shuffle(today)

        row = {"Date": (start_date + timedelta(days=d * step)).strftime("%d/%m/%Y")}
        i = 0
        for event, size in EVENTS.items():
            group = today[i:i + size]
            row[event] = ", ".join(group)
            i += size
        for n in today:
            count[n] += 1
            last_day[n] = d
        rows.append(row)
    return rows, count


def print_table(rows):
    cols = list(rows[0].keys())
    widths = {c: max(len(c), *(len(r[c]) for r in rows)) for c in cols}
    line = "+" + "+".join("-" * (widths[c] + 2) for c in cols) + "+"
    print("\n" + line)
    print("| " + " | ".join(c.ljust(widths[c]) for c in cols) + " |")
    print(line)
    for r in rows:
        print("| " + " | ".join(r[c].ljust(widths[c]) for c in cols) + " |")
        print(line)


def save_csv(rows):
    with open(OUTPUT_FILE, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    print(f"\nSaved to {OUTPUT_FILE} (opens in Excel)")


if __name__ == "__main__":
    names = read_names()
    print(f"\n{len(names)} names received.")
    start = read_start_date()
    step = read_step()
    rows, count = build_roster(names, start, step)
    print_table(rows)
    save_csv(rows)
    print("\nTimes each person is on duty:", sorted(set(count.values())))