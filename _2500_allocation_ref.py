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

# # Importing Data

# ## From Headcount Report
#
# *There are multiple tables and sheets needed. These data are manually entered from a database and we are therefor at risk of reporting changes impacting the functionality of this script.*
#
# The other issue is that the location and name of the file may not be terribly consisten from month to month and we do need to account for the name of the month.

all_keys = pd.read_excel("1000.adaptive_exports.xlsx", sheet_name="1000.allocation_keys")
bc.verify_reference_table(all_keys, ["Level Code", "PA Rollup Level (allocated A&S) Code"])

all_keys

# +
#Renaming needed columns
all_keys.rename(columns={"PA Rollup Level (allocated A&S) Code":"bu"}, inplace=True)

# Adding a Cost Center column
all_keys["Cost Center"] = all_keys["Level Code"].str[:5]

# Drop these columns in next line of code and I'm not sure I can add it back. Rather than going down that rabbit hole, I'm simply copying the dataframe
# This may not be ideal but it works fairly well
adaptive_cc_mapping = all_keys.copy(deep=True)

# Dropping unnecessary column -> Need to reconsider this
all_keys.drop(columns=["Level Code", "Level Name", "PA Rollup Level (allocated A&S) Name"], inplace=True)

# Setting Cost Center and Business Unit as index to only have years as columns
all_keys.set_index(["Cost Center", "bu"], inplace=True)
# Filling all blank allocation values to 0 . Why?  
all_keys.fillna(0, inplace=True)

# Verifying that each cost center has a total allocation of 1 or 0
cc_grouped = all_keys.groupby(all_keys.index.get_level_values(0)).sum().round(3)
cc_grouped_ver = (cc_grouped==1) | (cc_grouped==0)
if (~cc_grouped_ver.all(axis=1)).sum()>0:
    raise TypeError("A column that is meant to add up to 1 has a value not equal to 1.")

# Storing all of the year keys for later use
all_years = all_keys.columns

# Setting Cost Center as only index for easy maipulation and merging
all_keys.reset_index(level=1, inplace=True)

# Adding a Cost Center and CC indicator column to merge data later
all_keys["cc_indic"] = all_keys.index.str[:2].astype(int)
# -

all_keys.head()



# ## From Manual Reference Tables
# *Creating a single Excel file which will contain all of our reference tables. **This is the wrong way to do this!** We should have a more centralized and automated way to get this data.*

manual_reference_file = "106.manual_reference_tables.xlsx"

mr_xls = pd.ExcelFile(manual_reference_file)

# Importing cc_indicator_map (a table providing context on Cost Centers based on the first 2 digits)
cc_indic = pd.read_excel(mr_xls, sheet_name="106.cc_indicator_map")
bc.verify_reference_table(cc_indic, "cc_indicator", check_nulls=True)
cc_indic.set_index("cc_indicator", inplace=True)

# Importing Service Contracts (a simple list of Cost Centers that should have the job class service contracts)
cc_sc = pd.read_excel(mr_xls, sheet_name="106.cc_service_contract")
bc.verify_reference_table(cc_sc, "cost_center", check_nulls=True)
cc_sc.set_index("cost_center",inplace=True)
cc_sc["job_class_w/serv_cont"] = "Service Contract"

# Importing cc4788 (a simple list of Cost Centers that should have a 4788 entity)
cc_4788 = pd.read_excel(mr_xls, sheet_name="106.cc4788")
bc.verify_reference_table(cc_4788, "cost_center", check_nulls=True)
cc_4788.set_index("cost_center", inplace=True)
cc_4788["entity"] = "E4788"

bu_details = pd.read_excel(mr_xls, sheet_name="106.bu_details")
bc.verify_reference_table(bu_details, "bu", check_nulls=True)
bu_details.set_index("bu", inplace=True)

# +
### Adaptive Cost Center Mapping is dirty data and is therefore excluded from the CDP

## Importing cc_mapping_adaptive (a reference table to get our cost centers to the same format as adaptive)
# cc_adaptive = pd.read_excel(mr_xls, sheet_name="106.cc_mapping_adaptive")
# verify_reference_table(cc_adaptive, "cost_center", check_nulls=True)
# cc_adaptive.set_index("cost_center", inplace=True)
# cc_adaptive.drop(columns="IGNORE_adaptive_cc_export", inplace=True)
# -

mr_xls.close()



# # Creating Reference Tables

# ## Cleaning Allocation Key Table (base of reference tables)

# ## Merging base with details

allocation_ref = all_keys.join(cc_indic, on="cc_indic")



allocation_ref = allocation_ref.join([
    cc_4788, 
    cc_sc, 
    # cc_adaptive
]).fillna(
    {
        "entity":"E4782", 
        "job_class_w/serv_cont": allocation_ref.job_class,
        # "adaptive_cc": allocation_ref.index.to_series()
    }
)
## Filling the entity with E 4782 because we merged to a table identifying 4788. All other are 4782
## Filling job class with the original job class column because we only needed to correct those that were Service Contract
## Filling adaptive cc because going forward new Cost Centers will only use the 5 alphanumeric code and we don't need to continously update the table.



allocation_ref.index.name = all_keys.index.name

# ## Creating Attribute-Value table for allocations



# +
allocation_ref = allocation_ref.melt(
    id_vars=allocation_ref.columns.drop(all_years), 
    value_vars=all_years,
    var_name="year",
    value_name="allocation",
    ignore_index=False
).reset_index()

allocation_ref.drop(
    index=allocation_ref[allocation_ref["allocation"]==0].index,
    inplace=True
)

# To reset the numbering of the index.
allocation_ref.reset_index(drop=True, inplace=True)
# -

allocation_ref.year = allocation_ref.year.astype(int)

allocation_ref = allocation_ref.join(bu_details, on="bu")

bc.verify_reference_table(allocation_ref, ["Cost Center", "bu", "year"])

allocation_ref.to_excel("250.allocation_ref.xlsx", index=False, sheet_name="250.allocation_ref")
allocation_ref

print("***Updated 250.allocation_ref***")
# print()
# # %whos DataFrame
# print()
