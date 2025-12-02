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

print("***Updating _3600_emp_changes_detailed***")

import pandas as pd

import DataDrivenBiz as bc

# +
# disable_excel_exports()
# -

from _3550_headcount_grouped import *
from _3300_emp_changes import *

# +
cat_emp_changes = pd.read_excel("106.manual_reference_tables.xlsx", sheet_name="106.emp_change_categ")

# Currently not using allocation_changed (but will in near future)
# cat_emp_changes = cat_emp_changes.loc[cat_emp_changes.allocation_changed!=0]
# cat_emp_changes = cat_emp_changes.iloc[:-1]
# -





# +
# Gets a list of rows with most up to date information for all employees
    # This information might change over time but we only want to see the most up to date info. 
    # Alternatively, I suppose I could just get this info from the left of my merge and exclude it from the right
        # Yeah I think I'll do that. But this can be used in future. 

emp_info_utd_rows = headcount_grouped[["Employee ID", "export_date"]].groupby(
    ["Employee ID"]
).idxmax().export_date
# -

emp_info_utd = headcount_grouped.loc[emp_info_utd_rows, ["Employee ID"]+emp_info_cols]

emp_changes_detailed = emp_changes.join(
    emp_info_utd.set_index("Employee ID"),
    on=["Employee ID"]
)





headcount_grouped_mth_info = headcount_grouped.drop(columns=emp_info_cols).set_index(["export_date", "Employee ID"])

# +
emp_changes_detailed = emp_changes_detailed.join(
    headcount_grouped_mth_info,
    on=["export_date", "Employee ID"]
)

emp_changes_detailed = emp_changes_detailed.join(
    headcount_grouped_mth_info,
    on=["export_date_prev", "Employee ID"],
    lsuffix="_curr",
    rsuffix="_prev"
)
# -

del headcount_grouped_mth_info

emp_changes_detailed.reset_index(drop=True, inplace=True)



emp_changes_detailed_no_all = emp_changes_detailed.copy(deep=True)



emp_allocations = headcount[["export_date", "Employee ID", "bu", "allocation"]].set_index(["export_date", "Employee ID"])

# +
# Added and Stable Employees; AKA Current Month Employees; AKA Left Table 
add_stable = emp_changes_detailed.join(
    emp_allocations,
    on=["export_date", "Employee ID"],
    how="inner"
)

# Removed and Stable Employees; AKA Previous Month Employees; AKA Right Table 
rem_stable = emp_changes_detailed.join(
    emp_allocations,
    on=["export_date_prev", "Employee ID"],
    how="inner"
)
# -

del emp_allocations



emp_changes_detailed = pd.merge(
    left=add_stable,
    right=rem_stable,
    on=emp_changes_detailed.columns.to_list()+ ["bu"],
    how="outer",
    suffixes=("_curr", "_prev"), # To specify the allocations
    indicator=True
)

del add_stable
del rem_stable



emp_changes_detailed["delta"] = emp_changes_detailed.allocation_curr.fillna(0)-emp_changes_detailed.allocation_prev.fillna(0)



# +
# Unchanged + Employee details
# Added Employee + Employee details
# Removed Employee + employee details

emp_changes_detailed["change_details"]=""
# -



# +
# Check for changes in these columns
col_change_check = {
    "entity_changed":"entity",
    "cost_center_changed":"Cost Center",
    "job_class_changed":"job_class_w/serv_cont",
    "cost_type_changed":"cost_type",
    "allocation_changed":"allocation"
}

for i, c in col_change_check.items():
    emp_changes_detailed[i] = (emp_changes_detailed[c+"_curr"]!=emp_changes_detailed[c+"_prev"])
    # *(emp_changes_detailed.emp_status=="Stable") # Taking this off cause the filter isn't useful by doing this

    if c=="allocation":
        continue
    emp_changes_detailed[i+"_desc"] = c+": "+emp_changes_detailed[c+"_prev"]+" -> "+emp_changes_detailed[c+"_curr"]+"; "
    emp_changes_detailed.loc[~emp_changes_detailed[i], i+"_desc"] = c+": "+emp_changes_detailed[c+"_curr"]+"; "
# -

# I could probably standardize this a little more
emp_changes_detailed["allocation_changed"] = emp_changes_detailed.groupby(
    ["Employee ID", "export_date", "export_date_prev"]
)["allocation_changed"].transform("max")

emp_changes_detailed["change_details"] = emp_changes_detailed["change_details"].str.cat([emp_changes_detailed["entity_changed_desc"]
                                 ,emp_changes_detailed["cost_center_changed_desc"]
                                 ,emp_changes_detailed["job_class_changed_desc"]
                                 ,emp_changes_detailed["cost_type_changed_desc"]],
                                 na_rep="",
                                )



temp_merge_keys_dict = ['emp_status']+list(col_change_check.keys())
emp_changes_detailed = emp_changes_detailed.join(
    cat_emp_changes.set_index(temp_merge_keys_dict),
    on=temp_merge_keys_dict
)

emp_changes_detailed.category_all = emp_changes_detailed.category_all.fillna(emp_changes_detailed.emp_status)



bc.verify_reference_table(
    emp_changes_detailed[["Employee ID", "export_date", "bu"]],
    [ "Employee ID", "export_date", "bu"]
)

emp_changes_detailed.to_excel("360.emp_changes_detailed.xlsx", index=False, sheet_name="360.emp_changes_detailed")
emp_changes_detailed





print("\tCompleted")
# print()
# # %whos DataFrame
# print()
