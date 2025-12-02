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
import datetime
import openpyxl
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






upload_file_name = "_4300_adaptive_headcount_upload.xlsx"



import DataDrivenBiz as bc

bc.disable_excel_exports()

from _3550_headcount_grouped import *



adaptive_cc_mapping = adaptive_cc_mapping.loc[
    adaptive_cc_mapping["Level Name"]!= "CR-UNKNOWN", 
    ["Cost Center", "Level Code", "Level Name"]
].drop_duplicates()
bc.verify_reference_table(adaptive_cc_mapping, ["Cost Center"])

adaptive_cc_mapping.set_index("Cost Center", inplace=True)



adaptive_upload = headcount_grouped.copy().join(
    adaptive_cc_mapping, 
    on="Cost Center"
)

bc.no_nulls(adaptive_upload, "Level Code")

adaptive_upload.fillna({"Level Code":adaptive_upload["Cost Center"]}, inplace=True)

adaptive_upload.loc[adaptive_upload["Level Code"].isnull(), "Cost Center"].unique()



if not date_input:
    most_recent_date = adaptive_upload.export_date.max()
else:
    most_recent_date = date_object

# +
# most_recent_date = adaptive_upload.export_date.max()
# most_recent_date = datetime.datetime(2024,12,31)

fom = most_recent_date.replace(day=1)

## May need to manually change this by adding a string but usually the date will be the first of the previous month
fom_formatted = fom.strftime("%Y-%m-%d")
# -

adaptive_upload = adaptive_upload[
    adaptive_upload.export_date == most_recent_date
]



adaptive_upload = adaptive_upload.loc[:,
    [   "Level Code",
        "Employee ID",
        "lname",
        "fname",
        "Job Classification",
        "job_class",
        "Gender"
    ]
]

adaptive_upload["Employee ID"] = adaptive_upload["Employee ID"].astype(str).str.zfill(5)

# +
## Renaming the columns as tuples to match the format

adaptive_upload.rename(
    columns={
        "Level Code":("Required", "Cost Center Code"),
        "Employee ID":("Required", "Employee ID"),
        "lname":('Optional','Last Name'),
        "fname": ('Optional','First Name'),
        "Job Classification":('Optional','Employee Class Code'),
        "job_class":('Optional', 'Job Class Code'),
        "Gender":('Optional','Gender')
    },
    inplace=True
)
# -

filler_cols = {
    ('Required', 'Status'): 'ACTIVE',
    ('Required', 'Hr/Yr'): 'Yr',
    ('Required', 'Cell Phone'): 60,
    ('Optional', 'Employee Status Name'): None,
    ('Optional', 'Employee Status Code'): 'FTE',
    ('Optional', 'Requisition # (for NEW)'): None,
    ('Optional', 'Requisition Mgr'): None,
    ('Optional', 'Comments'): None,
    ('Optional', 'Start Date'): fom,
    ('Optional', 'End Date'): fom,
    ('Optional', 'Hr/Week'): None,
    ('Optional', 'Pay Rate'): None,
    ('Optional', 'Bonus %'): None,
    ('Optional', 'Commission'): None,
    ('Optional', 'Pay Adjustment'): None,
    ('Optional', 'New Bonus'): None,
    ('Optional', 'Pay/Bonus Adjustment Date'): None,
    ('Optional', 'Alternate Training %'): None,
    ('Optional', 'Car Lease'): None,
    ('Optional', 'Employee Class Name'): None,
    ('Optional', 'Job Class Name'): None,
}

bc.add_filler_cols(adaptive_upload, filler_cols)

adaptive_upload.columns = pd.MultiIndex.from_tuples(adaptive_upload.columns)

# Selects only the needed columns and places them in the right order
adaptive_upload_cols = [
    ('Required', 'Cost Center Code'),
    ('Required', 'Status'),
    ('Required', 'Hr/Yr'),
    ('Required', 'Cell Phone'),
    ('Required', 'Employee ID'),
    ('Optional', 'Employee Status Name'),
    ('Optional', 'Employee Status Code'),
    ('Optional', 'Last Name'),
    ('Optional', 'First Name'),
    ('Optional', 'Requisition # (for NEW)'),
    ('Optional', 'Requisition Mgr'),
    ('Optional', 'Comments'),
    ('Optional', 'Start Date'),
    ('Optional', 'End Date'),
    ('Optional', 'Hr/Week'),
    ('Optional', 'Pay Rate'),
    ('Optional', 'Bonus %'),
    ('Optional', 'Commission'),
    ('Optional', 'Pay Adjustment'),
    ('Optional', 'New Bonus'),
    ('Optional', 'Pay/Bonus Adjustment Date'),
    ('Optional', 'Alternate Training %'),
    ('Optional', 'Car Lease'),
    ('Optional', 'Employee Class Name'),
    ('Optional', 'Employee Class Code'),
    ('Optional', 'Job Class Name'),
    ('Optional', 'Job Class Code'),
    ('Optional', 'Gender')
]

bc.disable_excel_exports(enable=True)

adaptive_upload[adaptive_upload_cols].to_excel(upload_file_name, sheet_name="Personnel", startrow=2)



# +
wb = openpyxl.load_workbook(upload_file_name)
ws = wb.active

ws_merged_cells = list(ws.merged_cells)
# -

for merged_range in ws_merged_cells:
    ws.unmerge_cells(str(merged_range))

# Step 2: Remove the first column (Column A)
ws.delete_cols(1)

# Step 3: Remove the 5th row
ws.delete_rows(5)

# Step 4: Merge cells that were previously merged plus the two rows above them
for merged_range in ws_merged_cells:
    min_col, min_row, max_col, max_row = merged_range.bounds

    merged_value = ws.cell(min_row, min_col-1).value
    
    # Check if the merged range is in a row greater than 2 (so that two rows above exist)
    if min_row > 2:
        # Merge the cells from two rows above the original merged range
        ws.merge_cells(
            start_row=min_row - 2, # To merge top 3 cells
            start_column=min_col - 1, # To account for the deleted column
            end_row=max_row, # No manipulation needed
            end_column=max_col - 1 # To account for the deleted column
        )

        ws.cell(min_row - 2, min_col - 1).value=merged_value

wb.save(upload_file_name)
wb.close()
