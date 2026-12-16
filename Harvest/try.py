import pandas as pd
import glob
import sys
import os
import sys

sys.path.append("C:/Users/Administrator/Documents/Python_Automations/")
from harvest_data_logmanager_posts import conn, my_cursor as my_cur

# SQL query to select top 5 rows
sql = "SELECT * FROM logmanager1.Customer_credit;"
# Execute the query
my_cur.execute(sql)

# Fetch the results
df_mysql = my_cur.fetchall()

print(f"tail of df_mysql: {df_mysql[-5:]}")


# Read all Excel files
# files = glob.glob("YU_AR_ETL_Legacy_20Aug/Customer Credit*.xlsx")
# files = "YU_AR_ETL_Legacy_20Aug/Customer Credit Report - 2020-06-15.xlsx"
# df = pd.read_excel(files, header=None)

# # Get date from first row, third column
# report_date = df.iloc[0, 3]
# df["Date"] = report_date
# df = df.iloc[1:-1].reset_index(drop=True)
# # Create Date column
# df["Date"] = report_date
# print(f"{df.head()},columns: {df.columns.tolist()}")