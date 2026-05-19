import pandas as pd
from datetime import datetime
import seaborn as sy

mapped_file_path = "C:/Users/FlorianDemir/Desktop/Desktop- August/Mapping/output/mapped_results_window_2025-01-01_12_20260105_170557.xlsx"
mapped_excel = pd.ExcelFile(mapped_file_path)


# Dictionary to hold all sheet mappings
header_mappings = {
    "Scope 1": {},
    "Scope 2": {},
    "S3 Cat 1 Purchased G&S": {},
    "S3 Cat 4 Upstream Transport": {},
    "S3 Cat 5 Waste": {},
    "S3 Cat 6 Business Travel": {},
    "S3 Cat 7 Employee Commuting": {},
    "S3 Cat 9 Downstream Transport": {},
    "S3 Cat 11 Use of Sold": {},
    "S3 Cat 12 End of Life": {},
    "S3 Cat 3 FERA": {},
    "Water": {},
    "DC Log": {},
    "Anomalies": {},
    "Company Totals": {},
    "Company by GHGP Sheet Totals": {},
    "GHGP Sheet Totals": {},
    "Data Volume Summary": {},
    "Company Stacked Data": {},
    "Company Stacked Data by Months": {}
}

#Scope 1

header_mappings["Scope 1"]["Company"] = "Company"
header_mappings["Scope 1"]["country"] = "Country"
header_mappings["Scope 1"]["Date"] = "Date"
header_mappings["Scope 1"]["Activity Type"] = "Activity Type"
header_mappings["Scope 1"]["Activity Volume"] = "Activity Volume"
header_mappings["Scope 1"]["emission factor name"] = "Emission Factor Name"
header_mappings["Scope 1"][""] = "Emission Factor Unit"
header_mappings["Scope 1"][""] = "Emission Factor Value"
header_mappings["Scope 1"]["ef_id"] = "Emission Factor ID"
header_mappings["Scope 1"]["co2e (t)"] = "CO2e (t)"
header_mappings["Scope 1"]["match_method"] = "Match Method"
header_mappings["Scope 1"]["Sheet_booklets"] = "Data Collection Source"
header_mappings["Scope 1"][""] = "Calculation Method"
header_mappings["Scope 1"][""] = "GHGP Category"
header_mappings["Scope 1"]["Data_Type"] = "Data Type"

#Scope 2

header_mappings["Scope 2"]["Company"] = "Company"
header_mappings["Scope 2"]["country"]= "Country"
header_mappings["Scope 2"]["Date"]= "Date"
header_mappings["Scope 2"]["match_method"]= "Match Method"
header_mappings["Scope 2"][""]= "Activity Type"
header_mappings["Scope 2"][""]= "Consumption Volume"
header_mappings["Scope 2"][""]= "Consumption Unit"
header_mappings["Scope 2"]["Electricity Sources (stated in bill)"]= "Electricity Sources"
header_mappings["Scope 2"][""]= "Renewable or non-renewable?"
header_mappings["Scope 2"]["emission factor name"]= "Emission Factor Name"
header_mappings["Scope 2"][""]= "Emission Factor Unit"
header_mappings["Scope 2"][""]= "Emission Factor Value"
header_mappings["Scope 2"]["ef_id"]= "Emission Factor ID"
header_mappings["Scope 2"]["co2e (t)"]= "CO2e (t)"
header_mappings["Scope 2"]["match_method"]= "Match Method"
header_mappings["Scope 2"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["Scope 2"][""]= "Calculation Method"
header_mappings["Scope 2"][""]= "GHGP Category"
header_mappings["Scope 2"]["Data_Type"]= "Data Type"

# S3 Cat 1 Purchased G&S, 

header_mappings["S3 Cat 1 Purchased G&S"]["Company"]= "Company"
header_mappings["S3 Cat 1 Purchased G&S"]["country"]= "Country"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "Date"
header_mappings["S3 Cat 1 Purchased G&S"]["Product type"]= "Description of Purchase"
header_mappings["S3 Cat 1 Purchased G&S"]["Service Provided"]= "Description of Purchase"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "Spend"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "Currency"
header_mappings["S3 Cat 1 Purchased G&S"]["emission factor name"]= "Emission Factor Name"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "Emission Factor Value"
header_mappings["S3 Cat 1 Purchased G&S"]["ef_id"]= "Emission Factor ID"
header_mappings["S3 Cat 1 Purchased G&S"]["co2e (t)"]= "CO2e (t)"
header_mappings["S3 Cat 1 Purchased G&S"]["match_method"]= "Match Method"
header_mappings["S3 Cat 1 Purchased G&S"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "Calculation Method"
header_mappings["S3 Cat 1 Purchased G&S"][""]= "GHGP Category"
header_mappings["S3 Cat 1 Purchased G&S"]["Data_Type"]= "Data Type"


#S3 Cat 3 FERA
# Do something similar  like scope 2
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""
header_mappings["S3 Cat 3 FERA"][""]= ""


#S3 Cat 4 Upstream Transport

header_mappings["S3 Cat 4 Upstream Transport"]["Company"]= "Company"
header_mappings["S3 Cat 4 Upstream Transport"]["country"]= "Country"
header_mappings["S3 Cat 4 Upstream Transport"]["Date"]= ""
header_mappings["S3 Cat 4 Upstream Transport"]["description"]= "Description of Purchase"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "Spend"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "Currency"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "Emission Factor Name"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "Emission Factor Value"
header_mappings["S3 Cat 4 Upstream Transport"]["ef_id"]= "Emission Factor ID"
header_mappings["S3 Cat 4 Upstream Transport"]["co2e (t)"]= "CO2e (t)"
header_mappings["S3 Cat 4 Upstream Transport"]["match_method"]= "Match Method"
header_mappings["S3 Cat 4 Upstream Transport"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "Calculation Method"
header_mappings["S3 Cat 4 Upstream Transport"][""]= "GHGP Category"
header_mappings["S3 Cat 4 Upstream Transport"]["Data_Type"]= "Data Type"


#S3 Cat 5 Waste

header_mappings["S3 Cat 5 Waste"]["Company"]= "Company"
header_mappings["S3 Cat 5 Waste"]["country"]= "Country"
header_mappings["S3 Cat 5 Waste"]["Date"]= "Date"
header_mappings["S3 Cat 5 Waste"]["description"]= "Description of Purchase"
header_mappings["S3 Cat 5 Waste"][""]= "Waste Stream"
header_mappings["S3 Cat 5 Waste"][""]= "Weight"
header_mappings["S3 Cat 5 Waste"][""]= "Weight unit"
header_mappings["S3 Cat 5 Waste"][""]= "Facility/ site label"
header_mappings["S3 Cat 5 Waste"][""]= "Emission Factor Name"
header_mappings["S3 Cat 5 Waste"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 5 Waste"][""]= "Emission Factor Value"
header_mappings["S3 Cat 5 Waste"]["ef_id"]= "Emission Factor ID"
header_mappings["S3 Cat 5 Waste"]["co2e (t)"]= "CO2e (t)"
header_mappings["S3 Cat 5 Waste"]["match_method"]= "Match Method"
header_mappings["S3 Cat 5 Waste"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 5 Waste"][""]= "Calculation Method"
header_mappings["S3 Cat 5 Waste"][""]= "GHGP Category"
header_mappings["S3 Cat 5 Waste"]["Data_Type"]= "Data Type"


#S3 Cat 6 Business Travel

header_mappings["S3 Cat 6 Business Travel"]["Company"]= "Company"
header_mappings["S3 Cat 6 Business Travel"]["country"]= "Country"
header_mappings["S3 Cat 6 Business Travel"]["Date"]= "Date"
header_mappings["S3 Cat 6 Business Travel"][""]= "Travel Type"
header_mappings["S3 Cat 6 Business Travel"][""]= "Spend"
header_mappings["S3 Cat 6 Business Travel"][""]= "Currency"
header_mappings["S3 Cat 6 Business Travel"][""]= "Emission Factor Name"
header_mappings["S3 Cat 6 Business Travel"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 6 Business Travel"][""]= "Emission Factor Value"
header_mappings["S3 Cat 6 Business Travel"]["ef_id"]= "Emission Factor ID"
header_mappings["S3 Cat 6 Business Travel"]["co2e (t)"]= "CO2e (t)"
header_mappings["S3 Cat 6 Business Travel"]["match_method"]= "Match Method"
header_mappings["S3 Cat 6 Business Travel"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 6 Business Travel"][""]= "Calculation Method"
header_mappings["S3 Cat 6 Business Travel"][""]= "GHGP Category"
header_mappings["S3 Cat 6 Business Travel"]["Data_Type"]= "Data Type"



#S3 Cat 7 Employee Commuting

header_mappings["S3 Cat 7 Employee Commute"]["Company"]= "Company"
header_mappings["S3 Cat 7 Employee Commute"]["country"]= "Country"
header_mappings["S3 Cat 7 Employee Commute"]["Date"]= "Date"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Mode of Transport"
header_mappings["S3 Cat 7 Employee Commute"][""]= "km travelled per month"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Currency"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Emission Factor Name"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Emission Factor Value"
header_mappings["S3 Cat 7 Employee Commute"]["ef_id"]= "Emission Factor ID"
header_mappings["S3 Cat 7 Employee Commute"]["co2e (t)"]= "CO2e (t)"
header_mappings["S3 Cat 7 Employee Commute"]["match_method"]= "Match Method"
header_mappings["S3 Cat 7 Employee Commute"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Calculation Method"
header_mappings["S3 Cat 7 Employee Commute"][""]= "GHGP Category"
header_mappings["S3 Cat 7 Employee Commute"][""]= "Synthetic"
header_mappings["S3 Cat 7 Employee Commute"]["Synthetic_Record_Note"]= "Synthetic Record Note"
header_mappings["S3 Cat 7 Employee Commute"]["Data_Type"]= "Data Type"



#S3 Cat 9 Downstream Transport

header_mappings["S3 Cat 9 Downstream Transport"]["Company"]= "Company"
header_mappings["S3 Cat 9 Downstream Transport"]["country"]= "Country"
header_mappings["S3 Cat 9 Downstream Transport"]["Date"]= "Date"
header_mappings["S3 Cat 9 Downstream Transport"][""]= "Product"
header_mappings["S3 Cat 9 Downstream Transport"][""]= "Quantity of Products Sold per Month"
header_mappings["S3 Cat 9 Downstream Transport"][""]= "Product weight (including packaging, if available)"
header_mappings["S3 Cat 9 Downstream Transport"][""]= "Weight unit"
header_mappings["S3 Cat 9 Downstream Transport"]["ef_id"]= "Emission Factor ID"
header_mappings["S3 Cat 9 Downstream Transport"]["Total t CO2e/t-km"]= "CO2e (t)/ km"
header_mappings["S3 Cat 9 Downstream Transport"]["match_method"]= "Match Method"
header_mappings["S3 Cat 9 Downstream Transport"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 9 Downstream Transport"][""]= "Calculation Method"
header_mappings["S3 Cat 9 Downstream Transport"][""]= "GHGP Category"
header_mappings["S3 Cat 9 Downstream Transport"]["Data_Type"]= "Data Type"

#S3 Cat 11 Use of Sold

header_mappings["S3 Cat 11 Use of Sold"]["Company"]= "Company"
header_mappings["S3 Cat 11 Use of Sold"]["country"]= "Country"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Date"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Product Name"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Product Function and use phase"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Quantity of Products Sold per month"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Final Product Use Location"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Expected Product Lifetime (years)"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Annual End-Product Power Consumption Value"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Annual End-Product Power Consumption Unit"
header_mappings["S3 Cat 11 Use of Sold"]["Emission factor source"]= "Emission Factor Name"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Emission Factor Value"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Emission Factor ID"
header_mappings["S3 Cat 11 Use of Sold"]["CO2e emissions from electricity consumed from use scenarios (tonnes CO2e)"]= "CO2e (t)"
header_mappings["S3 Cat 11 Use of Sold"]["match_method"]= "Match Method"
header_mappings["S3 Cat 11 Use of Sold"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 11 Use of Sold"][""]= "Calculation Method"
header_mappings["S3 Cat 11 Use of Sold"][""]= "GHGP Category"
header_mappings["S3 Cat 11 Use of Sold"]["Data_Type"]= "Data Type"



#S3 Cat 12 End of Life

header_mappings["S3 Cat 12 End of Life"][""]= "Company"
header_mappings["S3 Cat 12 End of Life"]["country"]= "Country"
header_mappings["S3 Cat 12 End of Life"]["Date"]= "Date"
header_mappings["S3 Cat 12 End of Life"][""]= "Product Name"
header_mappings["S3 Cat 12 End of Life"][""]= "Product Function and use phase"
header_mappings["S3 Cat 12 End of Life"][""]= "Quantity of Products Sold per month"
header_mappings["S3 Cat 12 End of Life"][""]= "Product Weight (including packaging, if available)"
header_mappings["S3 Cat 12 End of Life"][""]= "Weight unit"
header_mappings["S3 Cat 12 End of Life"][""]= "Do you know the waste streams for the product at the end of its use phase?"
header_mappings["S3 Cat 12 End of Life"][""]= "End of Life Treatment"
header_mappings["S3 Cat 12 End of Life"][""]= "Categorisation"
header_mappings["S3 Cat 12 End of Life"][""]= "Emission Factor Name"
header_mappings["S3 Cat 12 End of Life"][""]= "Emission Factor Unit"
header_mappings["S3 Cat 12 End of Life"][""]= "Emission Factor Value"
header_mappings["S3 Cat 12 End of Life"]["ef_id"]= "Emission Factor ID"
# header_mappings["S3 Cat 12 End of Life"]["CO2e emissions from electricity consumed from use scenarios (tonnes CO2e)"]= "CO2e (t)"
header_mappings["S3 Cat 12 End of Life"]["match_method"]= "Match Method"
header_mappings["S3 Cat 12 End of Life"]["Sheet_booklets"]= "Data Collection Source"
header_mappings["S3 Cat 12 End of Life"][""]= "Calculation Method"
header_mappings["S3 Cat 12 End of Life"][""]= "GHGP Category"
header_mappings["S3 Cat 12 End of Life"]["Data_Type"]= "Data Type"


#Water

header_mappings["Water"]["Company"]= "Company"
header_mappings["Water"]["country"]= "Country"
header_mappings["Water"][""]= "Date"
header_mappings["Water"][""]= "Consumption of water"
header_mappings["Water"][""]= "Unit"
header_mappings["Water"]["Data_Type"]= "Data Type"


#DC Log

header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""
header_mappings["DC Log"][""]= ""

# Anomalies

header_mappings["Anomalies"][""]= ""

#Company Totals

header_mappings["Company Totals"]["Company"]= "Company"
header_mappings["Company Totals"]["co2e (t)"]= "CO2e (t)"

#Company by GHGP Sheet Totals

header_mappings["Company by GHGP Sheet Totals"][""]= ""

#GHGP Sheet Totals

header_mappings["GHGP Sheet Totals"][""]= ""

#Data Volume Summary

header_mappings["Data Volume Summary"][""]= ""

#Company Stacked Data

header_mappings["Company Stacked Data"][""]= ""

#Company Stacked Data by Months

header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""
header_mappings["Company Stacked Data by Months"][""]= ""

#Sheet Name Mapping

sheet_name_mappings = {
    "Scope 1": "",
    "Scope 2": "",
    "S3 Cat 1 Purchased G&S": "",
    # Not DONE
}

# Write to new Excel file with renamed headers

now = datetime.now().strftime("%Y%m%d_%H%M")
output_file_name = f"harmonized_output_{now}.xlsx"
output_writer = pd.ExcelWriter(output_file_name, engine='xlsxwriter')


for sheet_name in mapped_excel.sheet_names:
    df = mapped_excel.parse(sheet_name)
    mapping = header_mappings.get(sheet_name, {})

    if mapping:
        # Only keep and rename mapped columns
        valid_old_columns = [old_col for old_col, new_col in mapping.items() if new_col]
        df = df[valid_old_columns]
        df = df.rename(columns=mapping)
        new_order = [new_col for old_col, new_col in mapping.items() if new_col]
        df = df[[col for col in new_order if col in df.columns]]

    # Get new sheet name if provided
    new_sheet_name = sheet_name_mappings.get(sheet_name, sheet_name)

    df.to_excel(output_writer, sheet_name=new_sheet_name, index=False)

output_writer.save()
print("Harmonized file saved with updated sheet names.")

