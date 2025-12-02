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

# +
# Here's what this file accomplishes
# -

import pandas as pd

import DataDrivenBiz as bc

# # Importing Headcount Report

# +
# We're only importing the columns we need which will help us understand what we are accomplishing with out data and where we can do more.

hc = pd.read_excel(
    "101.workday_exports.xlsx", 
    sheet_name="101.headcount_filtered",
    usecols=[
        "export_date",
        "Employee ID",
        "Cost Center",
        "Job Classification", 
        "Worker Name",
        "Gender",
        "Business Title",
        "Job Title",
        "Is Manager",
        "Manager ID",
        "Business Email",
        "City",
        "Location", 
        "Hire Date", 
        "Age",
    ]
    # dtype={"Employee ID": str}
)
# -

# Specifying the employee columns because we do not want this data to reflect what it was at a point in time
    # If someone's last name changed, it's fine to show the new last name as the previous month's value
    # Should maybe put this at the 310 file
    # Don't include age! We want to see aging, not just present age
    # Hire date is a little tricky. Not clear based on Krishan's explanation whether it should be included here but I think so
emp_info_cols = ["Worker Name", "fname", "lname", "Gender", "Business Email", "Hire Date"]

hc.head()



# # Processing Columns to Extract Valuable Information

# +
# Dropping Gender because the data is not complete. Undoing because Mark needs it
# hc.drop(columns=["Gender"], inplace=True)
# -

# Changing the string to remove the Company id from our Cost Center column. AKA extracting only the Cost Center
hc["Cost Center"] = hc["Cost Center"].str[-5:]

# +
## Since we don't have seperate columns for first and last name, we need to embed some logic. 
## The chose approach is to look at anything before the first space as a first name and the rest as the last name
## Naturally this approach is a little flawed and we need to be careful to check that no one has a first name with a space 

hc["fname"] = hc["Worker Name"].str.split(' ', n=1).str[0]
hc["lname"] = hc["Worker Name"].str.split(' ', n=1).str[1]
hc["lname"] = hc["lname"].str.split(' \\(', n=1).str[0]
# -

hc["tenure"] = hc["export_date"] - hc["Hire Date"]

hc["Is Manager"] = hc["Is Manager"].map({"Yes":True,"No":False})

hc["year"] = hc.export_date.dt.year
hc.year = hc.year.astype(int)

hc.head()



# # Exporting the processed data

bc.verify_reference_table(hc, ["export_date", "Employee ID"], check_nulls=True)

hc.to_excel("310.headcount_cleaned_process.xlsx", index=False, sheet_name="310.headcount_cleaned_process")



# # Removing unnecessary DataFrames and printing process message

print("***Updated 3100.headcount_cleaned_process***")
# print()
# # %whos DataFrame
# print()
