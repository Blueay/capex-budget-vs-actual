"""
Data profiling of one raw actuals export (example: March 2026).

Shows size, data types, missing values, inconsistent project IDs and duplicates
before the data is cleaned in Power Query.

Run:  python src/data_overview.py
"""

from pathlib import Path

import pandas as pd

# Path relative to this file, so the script works from any working directory
csv_path = Path(__file__).parent.parent / "data" / "raw" / "actuals" / "actuals_2026_03.csv"
df = pd.read_csv(csv_path, sep=";", decimal=",")

print("Rows and columns:")
print(df.shape)

print("\nFirst 10 rows:")
print(df.head(10))

print("\nColumns, data types, non-null values:")
df.info()  # info() prints itself, no print() needed

print("\nMissing values per column:")
print(df.isna().sum())

print("\nBookings per project ID:")
print(df["project_id"].value_counts())

print("\nFully duplicated rows:")
print(df.duplicated().sum())
