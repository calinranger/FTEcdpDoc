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

import DataDrivenBiz as bc

manual_reference_file = "106.manual_reference_tables.xlsx"

mr_xls = pd.ExcelFile(manual_reference_file)

# +
# Importing os_account_details (a reference table to map employee details to OneStream accounts)
os_account = pd.read_excel(mr_xls, sheet_name="106.os_account_details")
bc.verify_reference_table(os_account, "os_account_id")
os_account.set_index(["os_account_id"], inplace=True)

# Importing os_aurora_mapping (a reference table to map OneStream accounts to aurora accounts)
os_aurora = pd.read_excel(mr_xls, sheet_name="106.os_aurora_mapping")
bc.verify_reference_table(os_aurora, "OneStream Account")
os_aurora.set_index(["OneStream Account"], inplace=True)
# -

mr_xls.close()



os_aurora_ref = os_account.join(os_aurora)
os_aurora_ref.head()

os_aurora_ref.to_excel("250.os_aurora_ref.xlsx", sheet_name="250.os_aurora_ref")



print("***Updated 250.os_aurora_ref***")
# print()
# # %whos DataFrame
# print()
