import pandas as pd
import shutil
from datetime import datetime

FILE_NAME = "sales.xlsx"
BACKUP_NAME = "sales_backup.xlsx"

# ---------- Utilities ----------

def load_data():
    """Load Excel file or create new if not exists"""
    try:
        return pd.read_excel(FILE_NAME)
    except FileNotFoundError:
        print(f"❌ {FILE_NAME} not found. Creating a new file.")
        df = pd.DataFrame(columns=["Date", "Product", "Region", "Sales"])
        df.to_excel(FILE_NAME, index=False)
        return df

def backup_file():
    """Create backup of Excel file"""
    shutil.copy(FILE_NAME, BACKUP_NAME)
    print("🛡 Backup created.")

def save_data(df):
    """Save Excel file with backup"""
    backup_file()
    df.to_excel(FILE_NAME, index=False)
    print("💾 Data saved successfully.")

def display_data(df):
    """Print current data"""
    if df.empty:
        print("\n📊 No data available.\n")
    else:
        print("\n📊 CURRENT SALES DATA:\n")
        print(df.to_string(index=False))

def valid_date(date_str):
    """Check if date string is in YYYY-MM-DD format"""
    try:
        datetime.strptime(date_str, "%Y-%m-%d")
        return True
    except:
        return False

# ---------- CRUD Operations ----------

def add_data(df):
    """Add a new record"""
    date = input("Date (YYYY-MM-DD): ").strip()
    if not valid_date(date):
        print("❌ Invalid date format.")
        return df

    product = input("Product: ").strip()
    region = input("Region: ").strip()

    try:
        sales = float(input("Sales amount: "))
        if sales < 0:
            raise ValueError
    except:
        print("❌ Sales must be a positive number.")
        return df

    new_row = {
        "Date": date,
        "Product": product,
        "Region": region,
        "Sales": sales
    }

    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    print("✅ Record added.")
    return df

def update_data(df):
    """Update record(s) by Date + Product, multiple columns"""
    date = input("Enter Date of record to update (YYYY-MM-DD): ").strip()
    product = input("Enter Product name: ").strip()

    mask = (df["Date"] == date) & (df["Product"].str.lower() == product.lower())

    if not mask.any():
        print("❌ Record not found.")
        return df

    print("\nFound record(s):")
    print(df[mask])

    # Ask which columns to update (multiple)
    columns_to_update = input(
        "Enter columns to update (comma-separated, e.g., Date,Product,Sales,Region): "
    ).strip().split(",")

    for col_input in columns_to_update:
        col_input_clean = col_input.strip().lower()

        # Match column case-insensitively
        matched_cols = [c for c in df.columns if c.lower() == col_input_clean]

        if not matched_cols:
            print(f"❌ Invalid column: {col_input}. Skipping.")
            continue

        col = matched_cols[0]

        new_value = input(f"Enter new value for {col}: ").strip()

        if col == "Date" and not valid_date(new_value):
            print("❌ Invalid date. Skipping.")
            continue

        if col == "Sales":
            try:
                new_value = float(new_value)
            except:
                print("❌ Sales must be numeric. Skipping.")
                continue

        df.loc[mask, col] = new_value
        print(f"✅ Column {col} updated.")

    # Sort by Date after update
    sort_choice = input("Do you want to sort data by Date? (yes/no): ").lower()
    if sort_choice == "yes":
        order_choice = input("Sort Ascending or Descending? (asc/desc): ").lower()
        ascending = True if order_choice == "asc" else False
        df["Date"] = pd.to_datetime(df["Date"])  # ensure date format
        df = df.sort_values(by="Date", ascending=ascending).reset_index(drop=True)
        print("✅ Data sorted by Date.")

    return df

def delete_data(df):
    """Delete record(s) by Date + Product"""
    date = input("Enter Date of record to delete (YYYY-MM-DD): ").strip()
    product = input("Enter Product name: ").strip()

    mask = (df["Date"] == date) & (df["Product"].str.lower() == product.lower())

    if not mask.any():
        print("❌ Record not found.")
        return df

    print("\nDeleting record(s):")
    print(df[mask])

    confirm = input("Confirm delete? (yes/no): ").lower()
    if confirm == "yes":
        df = df[~mask].reset_index(drop=True)
        print("🗑 Record deleted.")
    else:
        print("❎ Delete cancelled.")

    return df

# ---------- Main Menu Loop ----------

df = load_data()

while True:
    print("""
========= SALES MANAGEMENT SYSTEM =========
1. Display data
2. Add new record
3. Update record (by Date + Product, multiple columns)
4. Delete record
5. Save & Exit
==========================================
""")

    choice = input("Choose (1-5): ").strip()

    if choice == "1":
        display_data(df)

    elif choice == "2":
        df = add_data(df)

    elif choice == "3":
        df = update_data(df)

    elif choice == "4":
        df = delete_data(df)

    elif choice == "5":
        save_data(df)
        print("👋 Exiting program.")
        break

    else:
        print("❌ Invalid choice. Please select 1-5.")

