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
# import openpyxl
from numpy import nan 

date_format_for_merge = "%Y%m%d"

import DataDrivenBiz as bc

bc.disable_excel_exports()

from _3600_emp_changes_detailed import *

# This should arguably be embedded in the logic at 3100 but it's very report specific
tenure_bins = pd.read_excel("106.manual_reference_tables.xlsx", sheet_name="_1001_tenure_bin_mapping")



# # Functions for creating analysis tables

# +
# def create_sheet(df, sheet):
#     emp_changes_report_sheets[sheet] = df
# -

def prep_create_comparison_table(
    suff,
    df,
    change_filter,
    change_col,
    rows,
    new_col_name,
    value="allocation",
    # also_include_col="category_all",
    # also_include=["Added", "Removed"]
):
    if isinstance(change_col, str):
        change_col = [change_col]
        
    temp_rename = {
        value+suff:new_col_name
    }

    for col in change_col:
        temp_rename[col+suff]=col

    if isinstance(change_filter, pd.Series):
        stable_changed_mask = change_filter == 1
    else:
        stable_changed_mask = df[change_filter]==1
    
    # added_or_removed_mask = df[also_include_col].isin(also_include)
    mask = stable_changed_mask 
    # | added_or_removed_mask

    summed = df.rename(columns=temp_rename).loc[
        mask,
        rows+change_col+["bu", new_col_name]
    ]
    summed.dropna(inplace=True)
    summed.set_index(rows+change_col+["bu"], inplace=True)

    return summed


def create_comparison_table(
    df,
    change_filter,
    change_col,
    rows,
    new_col_name,
    value="allocation",
    curr_suff="_curr",
    prev_suff="_prev",
    # also_include_col="category_all",
    # also_include=["Added", "Removed"]
):
    if isinstance(change_col, str):
        change_col = [change_col]
    
    curr_sum = prep_create_comparison_table(
        curr_suff,
        df,
        change_filter,
        change_col,
        rows,
        new_col_name,
        value,
        # also_include_col,
        # also_include
    )

    prev_sum = prep_create_comparison_table(
        prev_suff,
        df,
        change_filter,
        change_col,
        rows,
        new_col_name,
        value,
        # also_include_col,
        # also_include
    )
    
    diff_df = curr_sum.sub(prev_sum, fill_value=0)
    diff_df.reset_index(level=change_col+["bu"], inplace=True)

    if diff_df.shape[0]==0:
        diff_df.loc[0, change_col] = "There are no changes to record."
        diff_df.loc[0, new_col_name] = 0

    return diff_df



# +
# def create_comparison_table_sheet(
#     sheet,
#     df,
#     change_filter,
#     change_col,
#     rows,
#     new_col_name,
#     value="allocation",
#     curr_suff="_curr",
#     prev_suff="_prev"
# ):
#     create_sheet(
#         create_comparison_table(
#             df,
#             change_filter,
#             change_col,
#             rows,
#             new_col_name,
#             value,
#             curr_suff,
#             prev_suff
#         ),
#         sheet
#     )
# -



# # Creating Analysis Tables

# +
# emp_changes_report_sheets = {"Employee Changes": emp_changes_detailed}
# -

emp_changes_detailed[
    ["Employee ID", "emp_status", "category_all", 'entity_changed', 
       'cost_center_changed', 'job_class_changed',
       'cost_type_changed', "allocation_changed"]
]



any_change_mask = emp_changes_detailed[
    col_change_check.keys() # Obtained from 360.emp_changes_detailed.ipynb
].any(axis=1)

changes_data = create_comparison_table(
    emp_changes_detailed, 
    any_change_mask,
    ["entity", "Cost Center", "job_class_w/serv_cont", "cost_type"],
    ["export_date", "export_date_prev", "Employee ID"],
    "Changes"
)



# # Creating a table for merging additional details
# Maybe this should be a 3000 Level table

emp_changes_detailed_no_all = emp_changes_detailed.drop(
    columns=["bu", "allocation_curr", "allocation_prev", "delta", "_merge"]
).drop_duplicates()

bc.verify_reference_table(emp_changes_detailed_no_all, ["Employee ID", "export_date", "export_date_prev"])



changes_data_ids = list(changes_data.index.names)
_pbi_changes_data = changes_data.join(
    emp_changes_detailed_no_all.set_index(changes_data_ids)
)
_pbi_changes_data.reset_index(inplace=True)





# ## Power BI Processing

schema_rename = {
    "export_date":"export_date",
    "export_date_prev":"export_date_prev",
    "Employee ID": "Employee ID",
    "Worker Name": "Employee Name",
    "Cost Center": "Cost Center",
    "fname": "First Name",
    "lname": "Last Name",
    "Job Classification": "Employee Type",
    "cost_type": "Cost Type",
    "job_class": "Job Class Simple",
    "job_class_w/serv_cont": "Job Class",
    "entity": "Entity",
    "bu": "Business Unit",
    "allocation": "Headcount",
    "emp_status":"Simple Change Status",
    "category_all": "Change Status",
    "cc_indic": "Cost Center Indicator",
    # "cc_indicator": "Cost Center Indicator",
    "cost_type_detailed": "Cost Type Detailed",
    "department": "Department",
    "is_serv_contr": "is_serv_contr",
    "Changes":"Changes",
    "Is Manager":"Is Manager",
    "smr_srp":"SMR/SRP",
    "division":"Division",
    "Business Title":"Business Title",
    "Job Title":"Job Title",
    "Manager ID":"Manager ID",
    "Business Email": "Email",
    "Aurora Account": "Aurora Account Id",
    "aurora_acc_desc": "Aurora Account",
    "City":"Employee City",
    "Location": "Employee Location", 
    "Hire Date": "Hire Date", 
    "Age": "Employee Age",
    "tenure": "Tenure (Days)",
    "Gender": "Gender"
}

cols_to_map = [
    "Job Classification", 
    "cost_type", 
    # "job_class", 
    "job_class_w/serv_cont", 
    "entity", 
    "bu", 
    "cost_type_detailed",
    "department",
    # "emp_status",
    "category_all",
    "Business Title",
    "Job Title"
]
cols_to_map = [schema_rename[x] for x in cols_to_map]

cols_to_map

# +
# cols_to_map = {
#     "Job Classification": {"is_id":False, "paired_col":[]},
#     "job_class_w/serv_cont": {"is_id":False, "paired_col":[]},
#     "cc_indic": {"is_id":True, "paired_col":["department"]},
#     "cost_type": {"is_id":False, "paired_col":["cost_type_detailed", ]} 
    
# }
# -



def rename_filter(df, other_removes:list=[], rename_dict=schema_rename):
    cols_needed = rename_dict.values()
    temp_df = df.rename(columns=rename_dict)

    cols_filter = temp_df.columns.isin(other_removes)
    cols_filter = temp_df.iloc[[0],cols_filter].columns.to_list()
    
    temp_df.drop(columns=cols_filter, inplace=True)
    return temp_df.loc[:, temp_df.columns.isin(cols_needed)]



pbi_utd_emp = rename_filter(emp_info_utd)
pbi_utd_emp.head()

emp_to_remove = pbi_utd_emp.columns.drop("Employee ID").to_list()



pbi_cc_ref = allocation_ref[
    ["Cost Center", "cc_indic", "entity"]
].drop_duplicates()
pbi_cc_ref = rename_filter(pbi_cc_ref)
pbi_cc_ref.head()

cc_to_remove = pbi_cc_ref.columns.drop("Cost Center").to_list()



pbi_cc_indic_ref = rename_filter(cc_indic.reset_index(drop=False).rename(columns={"cc_indicator":"cc_indic"}))
pbi_cc_indic_ref.fillna({"is_serv_contr":0}, inplace=True)
pbi_cc_indic_ref.head()

cc_indic_to_remove = pbi_cc_indic_ref.columns.to_list()



pbi_aurora_ref = rename_filter(headcount[["Aurora Account", "aurora_acc_desc"]].drop_duplicates())
pbi_aurora_ref.head()

aurora_to_remove = pbi_aurora_ref.columns.drop("Aurora Account Id").to_list()



def emp_date_id_col(df, date_format=date_format_for_merge, date_col="export_date", emp_col="Employee ID"):
    date_portion = df[date_col].dt.strftime(date_format)
    emp_portion = df[emp_col].astype(str)
    return date_portion+"-"+emp_portion


# emp_date_id_col = headcount_grouped.export_date.dt.strftime(date_format_for_merge) +"-"+ headcount_grouped["Employee ID"].astype(str)
pbi_hc_grouped = rename_filter(headcount_grouped, cc_to_remove+emp_to_remove+cc_indic_to_remove+aurora_to_remove)
pbi_hc_grouped["emp_date_id"] = emp_date_id_col(headcount_grouped)
pbi_hc_grouped.head()

hc_grouped_to_remove = pbi_hc_grouped.columns.drop(["export_date", "Employee ID", "emp_date_id"]).to_list()



pbi_allocations = rename_filter(headcount, cc_to_remove+emp_to_remove+cc_indic_to_remove+hc_grouped_to_remove+aurora_to_remove)
pbi_allocations["emp_date_id"] = emp_date_id_col(headcount)
pbi_allocations.head()

pbi_allocations.Headcount = pbi_allocations.Headcount.round(6)



pbi_changes_data = rename_filter(_pbi_changes_data.reset_index(), emp_to_remove+cc_indic_to_remove+cc_to_remove+aurora_to_remove+["Business Unit", "Changes"])
pbi_changes_data.drop_duplicates(inplace=True)
pbi_changes_data.reset_index(inplace=True, drop=True)
pbi_changes_data["emp_date_id_curr"] = emp_date_id_col(pbi_changes_data)
pbi_changes_data["emp_date_id_prev"] = emp_date_id_col(pbi_changes_data, date_col="export_date_prev")
pbi_changes_data.head()





# +
# pbi_changes_data.Changes = pbi_changes_data.Changes.round(6)
# -

pbi_changes_data.loc[
    pbi_changes_data["Change Status"]=="Added",
    "emp_date_id_prev"
] = nan

pbi_changes_data.loc[
    pbi_changes_data["Change Status"]=="Removed",
    "emp_date_id_curr"
] = nan



mappings = {}
ref_tables = {}


def factorize_and_remove(df, cm):
    codes, unique = pd.factorize(df[cm])
    col_id = cm+" ID"
    df[col_id] = codes
    temp_ref_table = df.loc[:, [col_id, cm]]
    temp_ref_table.drop_duplicates(inplace=True)
    df.drop(columns=cm, inplace=True)
    return temp_ref_table, temp_ref_table.set_index(cm)[col_id].to_dict()


for cm in cols_to_map:
    if cm in pbi_hc_grouped.columns:
        print(cm, "pbi_hc_grouped")
        ref_tables[cm], mappings[cm] = factorize_and_remove(pbi_hc_grouped, cm)
    elif cm in pbi_cc_ref.columns:
        print(cm, "pbi_cc_ref")
        ref_tables[cm], mappings[cm] = factorize_and_remove(pbi_cc_ref, cm)
    elif cm in pbi_cc_indic_ref.columns:
        print(cm, "pbi_cc_indic_ref")
        ref_tables[cm], mappings[cm] = factorize_and_remove(pbi_cc_indic_ref, cm)
    elif cm in pbi_allocations.columns:
        print(cm, "pbi_allocations")
        ref_tables[cm], mappings[cm] = factorize_and_remove(pbi_allocations, cm)
    elif cm in pbi_changes_data.columns:
        print(cm, "pbi_changes_data")
        ref_tables[cm], mappings[cm] = factorize_and_remove(pbi_changes_data, cm)





def add_ref_table_details(rt, source, col):
    rt_id = rt+" ID"
    my_map = source[[rt_id, col]].drop_duplicates().set_index(rt_id)[col].to_dict()
    ref_tables[rt][col] = ref_tables[rt][rt_id].map(my_map)
    source.drop(columns=col, inplace=True)


add_ref_table_details("Change Status", pbi_changes_data, "Simple Change Status")

add_ref_table_details("Business Unit", pbi_allocations, "SMR/SRP")

add_ref_table_details("Business Unit", pbi_allocations, "Division")



mappings[schema_rename["job_class"]] = mappings[schema_rename["job_class_w/serv_cont"]]



for t in [pbi_changes_data, pbi_cc_indic_ref]:
    for c in t:
        try:
            mappings[c]
        except:
            continue
        t[c+" ID"] = t[c].map(mappings[c])
        t.drop(columns=c, inplace=True)



sub_list = pbi_hc_grouped.groupby("export_date")[["Manager ID", "Employee ID"]].apply(bc.emp_subordinate_table).reset_index("export_date")
_sub_list = sub_list.pivot(columns="Level", values="Manager ID", index=["export_date", "Employee ID"])
_sub_list.ffill(axis=1, inplace=True)
sub_list = _sub_list.melt(value_vars=_sub_list.columns, var_name="Level", ignore_index=False, value_name="Manager ID")
sub_list.reset_index(inplace=True, drop=False)
sub_list["emp_date_id"] = emp_date_id_col(sub_list)



export_tables = {
    "Changes":pbi_changes_data,
    "Headcount Grouped":pbi_hc_grouped,
    "Headcount Details":pbi_allocations,
    "Cost Centers": pbi_cc_ref,
    "CC Indicators": pbi_cc_indic_ref,
    "Employee Info": pbi_utd_emp,
    "Aurora Accounts": pbi_aurora_ref, 
    "Subordinates List": sub_list,
    "Tenure Bins": tenure_bins,
}

for k in ref_tables:
    export_tables[k]=ref_tables[k]

export_tables["Dates Summary"] = dates_ref



export_tables.keys()



bc.disable_excel_exports(enable=True)



with pd.ExcelWriter("400.emp_changes_pbi_report.xlsx") as writer:
    for table in export_tables:
        export_tables[table].to_excel(writer, sheet_name=table, index=False)


