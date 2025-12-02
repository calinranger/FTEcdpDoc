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

print("***Updating 3500.headcount_detailed***")

import pandas as pd

import DataDrivenBiz as bc

from _2500_allocation_ref import *
from _2500_os_aurora_ref import *
from _3100_headcount_cleaned_processed import *





# # Importing Data

# ## From Manual Reference Tables
# *Creating a single Excel file which will contain all of our reference tables. **This is the wrong way to do this!** We should have a more centralized and automated way to get this data.*

manual_reference_file = "106.manual_reference_tables.xlsx"

mr_xls = pd.ExcelFile(manual_reference_file)

# +
# Importing Parts_Contracts (a simple list containing employee id that should have the job class service contracts)
emp_pc = pd.read_excel(mr_xls, sheet_name="106.emp_parts_contracts")
emp_pc.set_index("emp_id", inplace=True)
# Check for duplicate employee ids?

# Importing emp_half_allocation (a simple list of employee id that need their allocations halved)
emp_half_allocation = pd.read_excel(mr_xls, sheet_name="106.emp_half_allocation")
emp_half_allocation.set_index("emp_id", inplace=True)
# emp_half_allocation["multiplier"] = 1/2

# # Importing os_account_details (a reference table to map employee details to OneStream accounts)
# os_account = pd.read_excel(mr_xls, sheet_name="106.os_account_details")
# os_account.set_index(["emp_type", "job_class"], inplace=True)
# # emp_half_allocation["multiplier"] = 1/2
# -

mr_xls.close()





# # Creating the fact table

# ## Merging fact table to details and adding/modifying necessary columns

# +
headcount = hc.join(allocation_ref.set_index(["year", "Cost Center"]), on=["year", "Cost Center"])

# Filling a binary column with zeros
headcount.is_serv_contr = headcount.is_serv_contr.fillna(0).astype(int)

# Reseting the headcount index to be in order
headcount.reset_index(inplace=True, drop=True)

# Dirty data with the department column. Should fill the nulls. 
# -

bc.no_nulls(headcount,"allocation")



# We need to keep an eye on this and if these operations don't actually impact the data, I don't need to flatten everything. 
    # We could keep our Cost Center reference table and use it for allocations

headcount.loc[
    headcount["Employee ID"].isin(emp_half_allocation.index)
# &(headcount["job_class_w/serv_cont"]!="Service Contract")
    , "allocation"
]*=0.5

# In cases where employee id is in the list of employees who are parts contracts update to service contract.
    # I don't think we're saving much time by filtering out those employees who are already service contracts 
headcount.loc[
    headcount["Employee ID"].isin(emp_pc.index)
# &(headcount["job_class_w/serv_cont"]!="Service Contract")
    ,"job_class_w/serv_cont"
]="Service Contract"

# Adding OneStream and aurora Account Ids and Descriptions
os_aurora_ref = os_aurora_ref.reset_index().set_index(["emp_type", "job_class"])
headcount = headcount.join(os_aurora_ref, on=["Job Classification", "job_class_w/serv_cont"])

# +
# bc.disable_excel_exports()
# -

headcount.to_excel("350.headcount_detailed.xlsx", index=False, sheet_name="350.headcount_detailed")
headcount



print("\tComplete")
# print()
# # %whos DataFrame
# print()
