import pdfplumber                      # reads the PDF and extracts tables
import pandas as pd                    # organizes the data into a table
from datetime import datetime, timedelta

# ---------- 1. GET USER INPUT ----------
phone = input("Enter your phone number (e.g. 0712345678): ").strip()
pdf_path = input("Path to your M-Pesa statement PDF: ").strip()
pdf_password = input("PDF password (sent by Safaricom, usually your ID number): ").strip()

# Normalize the number so 0712..., +254712... and 254712... all match.
# We keep only the last 9 digits (e.g. 712345678).
phone_core = "".join(ch for ch in phone if ch.isdigit())[-9:]

# ---------- 2. OPEN THE PDF AND EXTRACT ROWS ----------
rows = []
with pdfplumber.open(pdf_path, password=pdf_password) as pdf:

    # Verify the statement belongs to the number entered.
    # The first page contains the customer's mobile number.
    first_page_text = (pdf.pages[0].extract_text() or "").replace(" ", "")
    if phone_core not in first_page_text:
        raise SystemExit("This statement does not belong to that phone number.")

    # Loop through every page and pull out every table row
    for page in pdf.pages:
        for table in page.extract_tables():
            for row in table:
                rows.append(row)

# ---------- 3. CLEAN THE ROWS ----------
records = []
for row in rows:
    # A valid transaction row has at least 7 columns:
    # Receipt No | Completion Time | Details | Status | Paid In | Withdrawn | Balance
    if not row or len(row) < 7:
        continue

    receipt, time_str, details, status, paid_in, withdrawn, balance = row[:7]

    # Skip header rows and anything whose date can't be parsed
    try:
        date = datetime.strptime(time_str.strip(), "%Y-%m-%d %H:%M:%S")
    except (ValueError, AttributeError):
        continue

    # Convert text amounts like "1,500.00" into numbers (empty cells become 0)
    def to_number(value):
        value = (value or "").replace(",", "").strip()
        return float(value) if value else 0.0

    records.append({
        "Receipt": receipt.strip(),
        "Date": date,
        # Details can wrap across lines inside the PDF, so join them into one line
        "Details": " ".join((details or "").split()),
        "Status": (status or "").strip(),
        "Paid In": to_number(paid_in),
        "Withdrawn": to_number(withdrawn),
        "Balance": to_number(balance),
    })

df = pd.DataFrame(records)

# ---------- 4. FILTER THE LAST 1 YEAR ----------
one_year_ago = datetime.now() - timedelta(days=365)
df = df[df["Date"] >= one_year_ago]

# Newest transactions first
df = df.sort_values("Date", ascending=False).reset_index(drop=True)

# ---------- 5. DISPLAY RESULTS ----------
if df.empty:
    print("No transactions found in the last 12 months.")
else:
    pd.set_option("display.max_rows", None)      # show every row
    pd.set_option("display.max_colwidth", 60)    # keep details readable
    pd.set_option("display.width", 200)
    print(df.to_string(index=False))

    # Quick summary
    print("\n--- SUMMARY (last 12 months) ---")
    print(f"Transactions : {len(df)}")
    print(f"Total received: KES {df['Paid In'].sum():,.2f}")
    print(f"Total spent   : KES {df['Withdrawn'].sum():,.2f}")

    # Optional: save to Excel-friendly CSV
    df.to_csv("mpesa_last_12_months.csv", index=False)
    print("Saved to mpesa_last_12_months.csv")