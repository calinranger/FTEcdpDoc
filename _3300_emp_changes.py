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

# +
# import DataDrivenBiz as bc
# -

from _2500_headcount_export_dates_ref import *
from _3100_headcount_cleaned_processed import *



# +
## Do an export of this. Might be helpful.
# -

emp_changes = hc.copy(deep=True).join(dates_ref.set_index("export_date"), on="export_date")
emp_changes = emp_changes[
    ["export_date", "export_date_prev", "Employee ID", "is_newest", "is_oldest"]
]



# +
# Left = Current
    # Therefore, it can not have the oldest date since it will have no previous (useless analysis)
    # If export_date_curr = export_date.min then "NA"

# Right = Previous
    # Therefore, it can not have the most recent date since it will have no next date (useless analysis)
    # If export_date_prev = export_date.max then "NA"

# +
emp_changes = pd.merge(
    left=emp_changes, # Current
    right=emp_changes, # Previous
    how="outer",
    left_on=["export_date_prev", "Employee ID"],
    right_on=["export_date", "Employee ID"],
    suffixes=("_c","_p")
)
# Could use the indicator parameter to help identify new, removed, and stable

# Left Outer is a new employee (no matches from previous month)
# Inner is an existing employee (check Cost Center for changes)
# Right Outer is an employee that left (in previous month but not in the current month)
# -



# Explanation for filtering and filling nulls with False
# ![{9FFDF494-A32A-44AC-A581-974934A0732C}.png](attachment:59efc294-a598-4589-b30c-d7b0152b623a.png)

emp_changes = emp_changes[
    (~emp_changes.is_oldest_c.fillna(0).astype('bool'))
    & (~emp_changes.is_newest_p.fillna(0).astype('bool'))
]



emp_changes.head()



added_emp_mask = emp_changes["export_date_p"].isnull()
removed_emp_mask = emp_changes["export_date_c"].isnull()

# +
emp_changes["emp_status"] = "Stable"

categorization_cascade = {
    # "Cost Center Change": changed_cc_mask, 
    "Added": added_emp_mask, 
    "Removed": removed_emp_mask
}
for l, c in categorization_cascade.items():
    emp_changes.loc[c, "emp_status"] = l
# -





# ## Consolidating the Current and Previous dates into a 2 columns only

# +
##  

# We're obtaining additional detail based on the previous export date. Specifically, the current export date.
    # Note that if the analysis was not intended to be month over month, we would need to change the fill values. 
    # Not going to lie, this analysis is kicking my butt a little bit. It's very abstract and I'll need to keep a close eye on everything. This section in particular
emp_changes = emp_changes.join(
    dates_ref.set_index("export_date_prev"), on="export_date_p"
)

emp_changes.fillna(
    {"export_date_c": emp_changes.export_date, "export_date_prev_c":emp_changes.export_date_p},
    inplace=True
)
# -



# These are the only columns that will not have nulls or values that are incorrect.
    # Incorrects and nulls occur because of very specific logic to obtain a full picture and does not indicate that the analysis was done incorrectly
emp_changes = emp_changes.loc[:, [
    "Employee ID",
    "export_date_c",
    "export_date_prev_c",
    "emp_status",
]]

emp_changes.rename(
    columns={
        "export_date_c":"export_date",
        "export_date_prev_c":"export_date_prev"
    },
    inplace=True
)

emp_changes.to_excel("330.emp_changes.xlsx", sheet_name="330.emp_changes", index=False)
emp_changes



print("***Updated 3300.emp_changes***")
# print()
# # %whos DataFrame
# print()



# +
## A 400 level table
# emp_changes.groupby(
#     ["export_date_c", "export_date_prev_c", "emp_status"],
#     dropna=False
# ).count()[["Employee ID"]].sort_values("Employee ID", ascending=False)
