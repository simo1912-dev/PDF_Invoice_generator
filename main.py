import pandas as pd
import glob, openpyxl  # this module is mostly used for pattern matching searches

filepaths = glob.glob("invoices/*.xlsx")


for filepath in filepaths:
    df = pd.read_excel(filepath, sheet_name="Sheet 1")
    print(df)