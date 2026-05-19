#This code has been written by Florian Demir (Sustainability Data Analyst)
#This code has been written for column harmonization


#Scope 1, Scope 2, 
#S3 Cat 1 Purchased G&S, S3 Cat 7 Employee Commuting, S3 Cat 5 Waste,  Water, S3 Cat 9 Downstream Transport, S3 Cat 12 End of Life, S3 Cat 6 Business Travel, S3 Cat 11 Use of Sold, S3 Cat 4 Upstream Transport, S3 Cat 3 FERA, 
#DC Log, Anomalies, Company Totals, Company by GHGP Sheet Totals,  GHGP Sheet Totals, Data Volume Summary, Company Stacked Data, Company Stacked Data by Months


import pandas as pd
from datetime import datetime
import seaborn as sy


file_path = "C:\Users\FlorianDemir\Desktop\Desktop- August\Mapping\output\mapped_results_window_2025-01-01_12_20260105_170557.xlsx"
df = pd.read_excel("C:\Users\FlorianDemir\Desktop\Desktop- August\Mapping\output\mapped_results_window_2025-01-01_12_20260105_170557.xlsx")

df = pd.headers

print("=== HEADER LIST FOR {Scope1}} SHEET ===\n")

# Scope 1, 

for source, path in file_path.items():
    print(f"--- {source} ---")
    try:
        df = pd.read_excel(path, sheet_name="Scope 1", header=1)
        print(list(df.columns))
    except Exception as e:
        print(f"Error reading {source}: {e}")
    print("\n")

if df in df.columns:
    for headers, in df.columns:
        df.columns

# Scope 2

for source, path in file_path.items():
    print(f"--- {source} ---")
    try:
        df = pd.read_excel(path, sheet_name="Scope 2", header=1)
        print(list(df.columns))
    except Exception as e:
        print(f"Error reading {source}: {e}")
    print("\n")

if df in df.columns:
    for headers, in df.columns:
        df.columns

# S3 Cat 1 Purchased G&S, 

for source, path in file_path.items():
    print(f"--- {source}---")
    try:
        df= pd.read_excel(path, sheet_name= "S3 Cat 1 Purhcased G&S", header=1)
        print(list(df.columns))
    except Exception as e:
        print (f"Error reading {source}: {e}")
    print ("/n")
    
#S3 Cat 7 Employee Commuting

for source, path in file_path.items():
    print (f"---{source}---")
    try:
        df=pd.read_excel(path, sheet_name="S3 Cat 7 Employee Commute", header=1)
        print (list(df.columns))
    except Exception as e:
        print(f"Error reading {source}: {e}")
    print ("/n")

# S3 Cat 5 Waste

for source, path in file_path.items():
    print (f"---{source}")
    try:
        df=pd.read_excel(path, sheet_name="S3 Cat 5 Waste", header=1)
        print (list(df.columns))
    except Exception as e:
        print(f"Error reading {source}: {e}")
    print ("/n")


# Water, S3 Cat 9 Downstream Transport, S3 Cat 12 End of Life, S3 Cat 6 Business Travel, S3 Cat 11 Use of Sold, S3 Cat 4 Upstream Transport, S3 Cat 3 FERA




# DC Log, Anomalies, Company Totals, Company by GHGP Sheet Totals,  GHGP Sheet Totals, Data Volume Summary, Company Stacked Data, Company Stacked Data by Months
