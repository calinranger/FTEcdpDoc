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

raise Exception("Each upload file needs to have its own script so that we can easily offload to PBI as needed or generally control which we're using.")

raise Exception("Rename this file appropriately!")
print("***Updating _4010_monthly_headcount***")

import pandas as pd
import numpy as np
import openpyxl
import datetime

import DataDrivenBiz as bc

bc.disable_excel_exports()

from _3500_headcount_detailed import *  
from _3550_headcount_grouped import *



headcount.head()


def sum_round(a):
    return np.round(np.sum(a),4)


most_recent_date = headcount.export_date.max()
# most_recent_date = datetime.datetime(2024,9,1)

# +
## Getting the month of reporting
# now = dt.datetime.now()
# fom_now = now.replace(day=1)
# eom = fom_now - dt.timedelta(days=1)
fom = most_recent_date.replace(day=1)

## May need to manually change this by adding a string but usually the date will be the first of the previous month
fom_formatted = fom.strftime("%Y-%m-%d")
# -



# ## Filter data for most recent date only

current_headcount = headcount.copy(deep=True).loc[
    headcount.export_date==most_recent_date # Only most recent month
].reset_index(drop=True) # Reseting the index for cleanliness



# # Upload Files

# ## Creating a OneStream upload file

## Copy the needed data over to its own variable
os_upload = current_headcount.copy(deep=True).loc[:,
    [ # Only needed columns
        "entity",
        "aurora_acc_desc",
        "Aurora Account",
        "RepB",
        "Cost Center", 
        "allocation"
    ]
]

os_upload = os_upload.groupby(
    os_upload.columns.drop("allocation").to_list()
).sum().reset_index()

os_upload.allocation = os_upload.allocation.round(2)

# +
## Renaming the columns as tuples to match the format

# There are two columns representing the allocation with the same values because headcount YTD is the same as MTD
    # Headcount doesn't accumulate, it's at a point in time
os_upload["allocation2"] = os_upload["allocation"] 

os_upload.rename(
    columns={
        "entity":("Filter", "entity"),
        "aurora_acc_desc":('Account Description','DESC'),
        "Aurora Account": ('Account','ACCN'),
        "RepB":('Report Control Code B','REPB'),
        "Cost Center":('Level 6', 'LVL6'),
        "allocation":(' Current Period Value ',' PERV '),
        "allocation2":('     YTD Value     ','     YTDV     ')
    },
    inplace=True
)

# +
# raise ValueError("The date column needs to be updated to be dynamic.")

filler_cols = {
    ('Company', 'CONO'): "SD",
    ('Period', 'PPER'): fom.strftime("1%y%m"),
    ('P/B', 'PORB'): "P",
    ('Ledger Type', 'LEDT'): 4,
    ('Ledger Number', 'LEDN'): "EXP",
    ('Segment', 'SEGM'): "00",
    ('Level 5', 'LVL5'): None,
    ('Level 7', 'LVL7'): None,
    ('Level 8', 'LVL8'): None,
    ('Level 9', 'LVL9'): None,
    ('Report Control Code C', 'REPC'): None,
}
# -

bc.add_filler_cols(os_upload, filler_cols)

os_upload.columns = pd.MultiIndex.from_tuples(os_upload.columns)

# Selects only the needed columns and places them in the right order
os_upload_cols = [
    ('Company', 'CONO'),
    ('Period', 'PPER'),
    ('P/B', 'PORB'),
    ('Ledger Type', 'LEDT'),
    ('Ledger Number', 'LEDN'),
    ('Account Description', 'DESC'),
    ('Account', 'ACCN'),
    ('Segment', 'SEGM'),
    ('Level 5', 'LVL5'),
    ('Level 6', 'LVL6'),
    ('Level 7', 'LVL7'),
    ('Level 8', 'LVL8'),
    ('Level 9', 'LVL9'),
    (' Current Period Value ', ' PERV '),
    ('     YTD Value     ', '     YTDV     '),
    ('Report Control Code B', 'REPB'),
    ('Report Control Code C', 'REPC')
]

os_upload.info()

# A simple loop which creates an upload file for each (only 4782 and 4788 for now)
for e in os_upload[("Filter", "entity")].unique():
    os_upload.loc[os_upload[("Filter", "entity")]==e, os_upload_cols].to_csv(
        f"_4200_os_headcount_upload/upload_{e}.csv", index=False
    ) # Waiting on naming of file

==

# # Monthly Analysis Report

# ## R400 & R401 Report

temp_col_rename = {
    "Employee ID":"EmplId",
    "Worker Name":"Name",
    "Cost Center":"WORKDAY CC",
    "Job Classification":"Empl Class", 
    "job_class":"Job Class", 
    "entity":"ENTITY",
    "bu":"Business Unit"
}

# How much to round (if at all)?
r400_r401 = pd.pivot_table(
    data=current_headcount.rename(columns=temp_col_rename),
    index=["EmplId", "Name", "WORKDAY CC", "Empl Class", "Job Class", "ENTITY"], 
    columns="Business Unit",
    values = "allocation",
    aggfunc= sum_round,
    fill_value=0,
    margins=True,
    margins_name="TOTAL"
)

r400_r401.reset_index().to_excel(
    "400.headcount_report.xlsx",
    sheet_name="R400 & R401", 
    index=False,
    freeze_panes=(1, 6)
)





# # End of Script

print("\tCompleted")
# print()
# # %whos DataFrame
# print()
