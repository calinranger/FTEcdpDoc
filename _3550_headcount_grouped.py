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

print("***Updating _3550_headcount_grouped***")

import pandas as pd

import DataDrivenBiz as bc

# +
# bc.disable_excel_exports()
# -

from _3500_headcount_detailed import *

# Creating a list of columns from the dataset excluding all the columns contributing to allocation details
groupby_cols = headcount.columns.drop(["bu", "allocation"]+bu_details.columns.to_list()).to_list()

headcount_grouped = headcount.groupby(groupby_cols, dropna=False)[["allocation"]].sum().reset_index()

headcount_grouped.rename(columns={"allocation":"total_headcount"}, inplace=True)

headcount_grouped.to_excel("355.headcount_grouped.xlsx", index=False, sheet_name="355.headcount_grouped")
headcount_grouped

bc.verify_reference_table(headcount_grouped[["Employee ID", "export_date"]], ["Employee ID", "export_date"])

print("\tCompleted")
# print()
# # %whos DataFrame
# print()
