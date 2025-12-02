# ---
# jupyter:
#   jupytext:
#     formats: ipynb,py:light
#     text_representation:
#       extension: .py
#       format_name: light
#       format_version: '1.5'
#       jupytext_version: 1.16.1
#   kernelspec:
#     display_name: Python 3 (ipykernel)
#     language: python
#     name: python3
# ---

import pandas as pd



# # Importing Headcount Report

# Read the employee headcount, only the extract dates
dates_ref = pd.read_excel(
    "101.workday_exports.xlsx", 
    sheet_name="101.headcount_filtered",
    usecols=["export_date"]
)



# Get the oldest export_date from the headcount
oldest_export_date = dates_ref.export_date.min()
newest_export_date = dates_ref.export_date.max()



dates_ref.drop_duplicates(ignore_index=True, inplace=True)
dates_ref.sort_values(by="export_date", ascending=False, inplace=True, ignore_index=True)

# Copy the dates over to a new column
dates_ref["export_date_prev"] = dates_ref.export_date

# Shift the new column by one so that the dates are next to the previous month's date
# I should add a column here which specifies the type of comparison (ex: "Month-to-month", "Previous Quarter", "Previous Year")
dates_ref["export_date_prev"] = dates_ref["export_date_prev"].shift(-1)

# Drops the last row where the oldest date has no previous (because it is the oldest)
    # Purposefully not dropping to avoid having nulls for the filter columns. Beside, merging on this table will result in nulls
        # Also this way I can add more infor about the export_dates
# dates_ref.dropna(inplace=True) # Could add ignore_index but it since taking off the last one it wouldn't do anything



dates_ref["is_newest"] = dates_ref.export_date==newest_export_date
dates_ref["is_oldest"] = dates_ref.export_date==oldest_export_date

dates_ref.head()



# # Exporting the processed data

dates_ref.to_excel("250.headcount_export_dates_ref.xlsx", index=False, sheet_name="250.headcount_export_dates_ref")



# # Removing unnecessary DataFrames and printing process message

print("***Updated 2500.headcount_export_dates_ref***")
# print()
# # %whos DataFrame
# print()
