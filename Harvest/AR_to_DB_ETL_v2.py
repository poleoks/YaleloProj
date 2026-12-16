import pandas as pd
import glob
import sys
import os
import sys

sys.path.append("C:/Users/Administrator/Documents/Python_Automations/")



# # SQL query to select top 5 rows
# sql = "SELECT * FROM logmanager1.Customer_credit;"
# # Execute the query
# my_cur.execute(sql)

# # Fetch the results
# df_mysql = my_cur.fetchall()

# col_names=[i[0] for i in my_cur.description]
# print(f"Column names: {col_names}")


# Read all Excel files
files = glob.glob("YU_AR_ETL_Legacy_20Aug/YU_AR_ETL_Legacy_20Aug/Customer Credit*.xlsx")
# files = "YU_AR_ETL_Legacy_20Aug/Customer Credit Report - 2020-06-15.xlsx"
# df = pd.read_excel(files, header=None)

# # Get date from first row, third column
# report_date = df.iloc[0, 3]
# df["Date"] = report_date
# df = df.iloc[1:-1].reset_index(drop=True)
# # Create Date column
# df["Date"] = report_date
# print(f"{df.head()},columns: {df.columns.tolist()}")
# df.to_excel("_ARTrialData.xlsx", index=False)
df = pd.DataFrame()
print(df.head())
from harvest_data_logmanager_posts import conn, my_cursor


i=0
for fil in files: 
    i+=1
    # if i%10==0:
    #     from harvest_data_logmanager_posts import conn, my_cursor
    print(f"Processed {i} files")
    # else:
    #     pass
    print(f"file : {fil}")
    temp = pd.read_excel(fil, sheet_name="Customer Details UG", header=None)
    print(f"temp shape: {temp.shape}")

    if temp.shape[1] != 10:
        temp = pd.read_excel(fil, sheet_name="Customer Details KY", header=None)
        print("Picked from YK sheet")
        
    # Get date from first row, third column
    # report_date = temp.iloc[0, 3]
    
    report_date = pd.to_datetime(
        str(temp.iloc[0, 3]).split("As at:")[1].split("[")[0].strip()
    )
    
    temp = temp.iloc[1:-1].reset_index(drop=True)
    temp["ReportingDate"] = report_date
    
    temp.columns = ["Account", "Name", "Customer_group", "latest_balance", "90plus_days_ugx", 
                      "90_days_ugx", "60_days_ugx", "30_days_ugx", "Current_Date_ugx", "overall","ReportingDate"]
    # print(f"cols: {temp.columns.tolist()}")
    if df.empty:
        df = pd.concat([df, temp], axis=0)
    else:
        df = temp
            
    
    

    # Replace NaN with None for MySQL
    df = df.astype(object).where(pd.notna(df), None)
    print(f"shape: {df.shape}")

    # SQL table name
    table_name = "customer_credit_clean"   

    # Prepare INSERT statement
    columns = ", ".join(f"`{col}`" for col in df.columns)
    placeholders = ", ".join(["%s"] * len(df.columns))

    sql = f"""
    INSERT INTO `{table_name}` ({columns})
    VALUES ({placeholders})
    """

    # Insert records in batches
    batch_size = 1000

    for start in range(0, len(df), batch_size):
        batch = df.iloc[start:start + batch_size]
        my_cursor.executemany(sql, batch.values.tolist())
        conn.commit()
    print(f"Inserted {len(df)} records into the database table '{table_name}'.")
    os.remove(fil)  # Delete the file after processing
    print(f"Deleted file: {fil}")
    # if i%10==0:
    #     my_cursor.close()
    #     conn.close()
    # else:
    #     pass   

    print(f"Inserted {len(df)} records into the database table '{table_name}'.")
    
# print(f"Files processed: {len(files)}")
# print(f"Total records: {len(df):,}")



