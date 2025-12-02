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

raise Exception("I think this is a useless script")

import pandas as pd
import openpyxl

# %run "DataDrivenBiz.ipynb"

run_notebook(["360.emp_changes_detailed.ipynb"]) # Why am I running a 4000 Level? Was it just cause it was easier?



# # Functions for creating analysis tables

def create_sheet(df, sheet):
    emp_changes_report_sheets[sheet] = df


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
    temp_rename = {
        change_col+suff:change_col, 
        value+suff:new_col_name
    }

    stable_changed_mask = df[change_filter]==1
    # added_or_removed_mask = df[also_include_col].isin(also_include)
    mask = stable_changed_mask 
    # | added_or_removed_mask

    summed = df.rename(columns=temp_rename).loc[
        mask,
        rows+[change_col, "bu", new_col_name]
    ]
    summed.dropna(inplace=True)
    summed.set_index(rows+[change_col, "bu"], inplace=True)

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
    diff_df.reset_index(level=[change_col, "bu"], inplace=True)

    if diff_df.shape[0]==0:
        diff_df.loc[0, change_col] = "There are no changes to record."
        diff_df.loc[0, new_col_name] = 0

    return diff_df



def create_comparison_table_sheet(
    sheet,
    df,
    change_filter,
    change_col,
    rows,
    new_col_name,
    value="allocation",
    curr_suff="_curr",
    prev_suff="_prev"
):
    create_sheet(
        create_comparison_table(
            df,
            change_filter,
            change_col,
            rows,
            new_col_name,
            value,
            curr_suff,
            prev_suff
        ),
        sheet
    )



# # Creating Analysis Tables

emp_changes_report_sheets = {"Employee Changes": emp_changes_detailed}

emp_changes_detailed[
    ["Employee ID", "emp_status", "category_all", 'entity_changed', 
       'cost_center_changed', 'job_class_changed',
       'cost_type_changed']
]



# Job Class Changes Data
create_comparison_table_sheet(
    "Job Class Changes Data",
    emp_changes_detailed, 
    "job_class_changed",
    "job_class_w/serv_cont",
    ["export_date", "export_date_prev", "Employee ID"],
    "Job Class Changes"
)

# Cost Type Changes Data
create_comparison_table_sheet(
    "Cost Type Changes Data",
    emp_changes_detailed, 
    "cost_type_changed",
    "cost_type",
    ["export_date", "export_date_prev", "Employee ID"],
    "Cost Type Changes"
)

# Entity Changes Data
create_comparison_table_sheet(
    "Entity Changes Data",
    emp_changes_detailed, 
    "entity_changed",
    "entity",
    ["export_date", "export_date_prev", "Employee ID"],
    "Entity Changes"
)

# Cost Center Changes Data
create_comparison_table_sheet(
    "Cost Center Changes Data",
    emp_changes_detailed, 
    "cost_center_changed",
    "Cost Center",
    ["export_date", "export_date_prev", "Employee ID"],
    "Cost Center Changes"
)





# # Creating a table for merging additional details
# Maybe this should be a 3000 Level table

emp_changes_detailed_no_all = emp_changes_detailed.drop(
    columns=["bu", "allocation_curr", "allocation_prev", "delta", "_merge"]
).drop_duplicates()

verify_reference_table(emp_changes_detailed_no_all, ["Employee ID", "export_date", "export_date_prev"])





# # Exporting tables to Excel Workbook
# They need to be exported as a table or we need to update the pivot table references. I think it's probably easier to update the table reference rather than having to keep track of all the pivot tables using the data. 

# +
# os.chdir(_dev_folder)
# -

writer = pd.ExcelWriter(
    "400.headcount_emp_changes.xlsx", 
    engine="openpyxl",
    mode="a", 
    if_sheet_exists="replace"
)



def my_data_to_sheet_format(df):
    sheet_indexes = list(df.index.names)

    # If the index is blank it's because there's no need to merge additional data on any dimension
    if sheet_indexes == [None]:
        return df
    temp_export = df.join(
        emp_changes_detailed_no_all.set_index(sheet_indexes)
    )
    return temp_export.reset_index()


default_table_style = openpyxl.worksheet.table.TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)


def my_create_excel_table(name, df):
    sheet = writer.book[name]

    start_cell = "A1"
    
    # Get the dimensions of the dataframe.
    (max_row, max_col) = df.shape
    # If ever we don't start the export at A1, we need to offste the corrdinates below
    end_cell = sheet.cell(
        row=max_row+1, # +1 for the header
        column=max_col
    ).coordinate

    tab_ref = start_cell+":"+end_cell

    table_name = name.lower().replace(" ", "_")

    table = openpyxl.worksheet.table.Table(ref=tab_ref, displayName=table_name, tableStyleInfo=default_table_style)

    sheet.add_table(table)

    sheet.sheet_state = 'hidden'




# +
for name, data in emp_changes_report_sheets.items():
    
    # Upload the data into Excel
    temp_export = my_data_to_sheet_format(data)
    temp_export.to_excel(writer, sheet_name=name, index=False)

    # Convert exported data to table
    my_create_excel_table(name, temp_export)

    # Would love to automatically refresh the pivot tables but apparently that's not so simple. 
    # Instead I'm going to enable "Refresh On Open" any time we create a Pivot Table
    

del temp_export
# -



writer.close()


