import pandas as pd
from sqlalchemy import create_engine
import re

# ---------------------------------------
# PostgreSQL Database Configuration
# ---------------------------------------
DB_USER = "postgres"
DB_PASSWORD = "binny905"
DB_HOST = "localhost"
DB_PORT = "5433"
DB_NAME = "ezmedtech.ai"

# ---------------------------------------
# Excel File Name
# ---------------------------------------
EXCEL_FILE = "project_management.xlsx"

# ---------------------------------------
# PostgreSQL Connection String
# ---------------------------------------
DATABASE_URL = (
    f"postgresql+psycopg2://{DB_USER}:{DB_PASSWORD}"
    f"@{DB_HOST}:{DB_PORT}/{DB_NAME}"
)

# Create database engine
engine = create_engine(DATABASE_URL)

print("Connecting to PostgreSQL...")
print("Connected Successfully!")

# ---------------------------------------
# Read All Excel Sheets
# ---------------------------------------
try:
    excel_sheets = pd.read_excel(
        EXCEL_FILE,
        sheet_name=None
    )

    print("\nExcel file loaded successfully.")
    print("Sheets found:", list(excel_sheets.keys()))

except Exception as e:
    print(f"Error reading Excel file: {e}")
    exit()

# ---------------------------------------
# Import Each Sheet into PostgreSQL
# ---------------------------------------
for sheet_name, df in excel_sheets.items():

    print(f"\nProcessing sheet: {sheet_name}")

    # Clean table name
    table_name = re.sub(
        r'[^a-zA-Z0-9_]',
        '_',
        sheet_name.lower()
    )

    # Clean column names
    df.columns = [
        re.sub(
            r'[^a-zA-Z0-9_]',
            '_',
            str(col).strip().lower()
        )
        for col in df.columns
    ]

    # Remove empty rows
    df.dropna(how="all", inplace=True)

    try:
        # Upload to PostgreSQL
        df.to_sql(
            name=table_name,
            con=engine,
            if_exists="replace",  # replace old table
            index=False,
            method="multi"
        )

        print(
            f"Successfully loaded "
            f"{len(df)} rows into '{table_name}'"
        )

    except Exception as e:
        print(
            f"Error loading "
            f"{sheet_name}: {e}"
        )

print("\nAll sheets imported successfully!")