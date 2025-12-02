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

print("***Updating _4200_onestream_headcount_upload***")

# +
# For Git chnages, look for file named _4010_monthly_headcount
# -

import pandas as pd
import numpy as np
import openpyxl
import datetime
import sys

# +
try:
    date_input = sys.most_recent_date
except:
    date_input = None

if date_input:
    try:
        date_object = datetime.datetime.strptime(date_input, "%Y-%m-%d")
    except ValueError:
        raise Exception("Invalid date format. Please use YYYY-MM-DD.")
# -

import DataDrivenBiz as bc

bc.disable_excel_exports()

from _3500_headcount_detailed import *  
from _3550_headcount_grouped import *



headcount.head()


def sum_round(a):
    return np.round(np.sum(a),4)


if not date_input:
    most_recent_date = headcount.export_date.max()
else:
    most_recent_date = date_object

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



# # End of Script

print("\tCompleted")
# print()
# # %whos DataFrame
# print()
