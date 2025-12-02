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
import numpy as np
import re



def verify_1_sum(df):
    """Verifies that each row in a dataset where the sum of all columns should add up to 1 actually adds up to 1."""
    count_non_zero = df.sum(axis=1).round()!=1
    if count_non_zero.sum()>0:
        raise TypeError("A column that is meant to add up to 1 has a value not equal to 1.")
        # Could add the name of the table here


def extract_columns_and_rows_from_range(excel_range):
    """
    Extracts unique column letters and the start and end row numbers from a given Excel range string.

    The function takes a string representation of an Excel range (e.g., 'A1:B10') and uses a regular expression
    to identify the individual column letters and row numbers. It returns a tuple containing:
    - A string of unique column letters in sorted order.
    - The starting row number.
    - The ending row number.

    Parameters:
    - excel_range (str): The Excel range string from which to extract columns and rows.

    Returns:
    - tuple: A tuple containing:
        - A string of unique column letters (e.g., 'A:B').
        - An integer representing the starting row number.
        - An integer representing the ending row number.

    Note:
    This function assumes that the input string follows a consistent format and that the range 
    contains at least two rows for meaningful output.
    """
    pattern = r'([A-Z]+)(\d+)'
    
    # Find all matches in the input string
    matches = re.findall(pattern, excel_range)
    
    # Extract the column letters and row numbers
    columns = [match[0] for match in matches]
    rows = [int(match[1]) for match in matches]
    
    # Return the unique columns and the row numbers
    unique_columns = ':'.join(sorted(set(columns)))
    start_row = rows[0]
    end_row = rows[1]
    
    return unique_columns, start_row, end_row



def split_series(series):
    """
    Splits a pandas Series of strings into two Series: one containing 
    the text before the first space and the other containing the text 
    after the first space. This function is particularly useful for 
    extracting first and last names from full names provided in a 
    Series.

    Parameters:
    series (pd.Series): A pandas Series containing strings, typically in 
                        the format of full names (e.g., "John Doe").

    Returns:
    Tuple[pd.Series, pd.Series]: A tuple containing two pandas Series:
                                  - The first Series contains the text 
                                    before the first space (first names).
                                  - The second Series contains the text 
                                    after the first space (last names).
    """
    # Split the series by the first space
    before_space = series.str.split(' ', n=1).str[0]
    after_space = series.str.split(' ', n=1).str[1]
    
    return before_space, after_space


def add_filler_cols(df, fillers):
    for col,val in fillers.items():
        df[col] = val


def run_notebook(notebook):
    if type(notebook)==str:
        notebook = [notebook]

    if "__executed_notebooks__" not in globals():
        global __executed_notebooks__
        __executed_notebooks__ = []

    for n in notebook:
        if n not in __executed_notebooks__:
            # %run {n}
            __executed_notebooks__.append(n)


def verify_reference_table(df, id_columns:list, check_nulls=True):
    """
    Verifies the validity of a reference table by checking for:
    1. **Uniqueness**: Ensures no duplicate entries exist in the specified identifier column(s).
    2. **Optional Null Check**: Ensures no null or missing values in the identifier column(s), if check_nulls is True.
    
    Parameters:
    - df (pandas.DataFrame): The DataFrame representing the reference table.
    - id_columns (list): A list of column names to be checked for uniqueness.
    - check_nulls (bool): A flag to indicate whether to check for null values in the identifier columns.
    
    Raises:
    - ValueError: If duplicates or null values (if check_nulls=True) are found.
    
    Notes:
    - In future improvements, data format validation (e.g., email, UUID format) will be added.
    """

    # If id_columns is a string, convert it to a list
    if isinstance(id_columns, str):
        id_columns = [id_columns]
    
    # Check if id_columns exist in the dataframe
    for col in id_columns:
        if col not in df.columns:
            raise ValueError(f"Column '{col}' not found in the DataFrame.")
    
    # Check for missing values in the specified id_columns, if check_nulls is True
    if check_nulls:
        if df[id_columns].isnull().any().any():
            raise ValueError(f"There are missing values in the identifier columns: {id_columns}.")
    
    # Check for duplicate rows based on the unique identifier(s)
    duplicate_rows = df.duplicated(id_columns, False)
    duplicated_data = df[duplicate_rows].sort_values(id_columns)
    if duplicate_rows.any():
        raise ValueError(f"Duplicate entries found in the identifier columns: \n{duplicated_data}")
    
    # Future improvement: Validate the format of the data (ex: Cost Centers are length 5)
    # This can be done by checking patterns or applying regular expressions.


def no_nulls(df, cols):
    if type(cols)==str:
        cols = [cols]

    is_null_summed = df[cols].isnull().sum()

    if is_null_summed.sum()>0:
        raise TypeError(f"Your datafram contains nulls in a column that shouldn't have any nulls. \n{is_null_summed[is_null_summed>0]}")



# +
# Function to re-enable Excel exports
def enable_excel_exports():
    # Restore the original to_excel method
    if hasattr(pd.DataFrame, '_original_to_excel'):
        pd.DataFrame.to_excel = pd.DataFrame._original_to_excel
        del pd.DataFrame._original_to_excel
        print("pandas Excel exports successfully enabled.")
    else:
        print("No original to_excel method found, nothing to restore.")

# Function to disable Excel exports
def disable_excel_exports(enable=False):
    if enable:
       enable_excel_exports()
    else:
        if not hasattr(pd.DataFrame, '_original_to_excel'):
            # Backup the original to_excel method
            pd.DataFrame._original_to_excel = pd.DataFrame.to_excel
        
        # Override to_excel to do nothing
        def do_nothing(self, *args, **kwargs):
            print("Excel export is disabled.")
        
        pd.DataFrame.to_excel = do_nothing

        print("pandas Excel exports successfully disabled.")



# -


def emp_subordinate_table(emp_man_ref):
    """
    This function generates a hierarchical table of employees and their subordinates, 
    adding a "Level" column to represent the hierarchical depth of each employee within 
    the organization. The table starts with employees at the top level (e.g., managers) 
    and progressively adds their subordinates at deeper levels, up to the lowest level 
    where there are no further subordinates. Each level is assigned an increasing integer 
    (starting from 1), indicating the depth in the organizational hierarchy.
    
    Args:
    emp_man_ref (pandas.DataFrame): A DataFrame containing employee-manager relationships.
                                      It should have columns "Employee ID" and "Manager ID", 
                                      where each row represents an employee and their manager.
    
    Returns:
    pandas.DataFrame: A DataFrame containing employees, their direct and indirect subordinates, 
                       and their respective hierarchical levels.
    """
    
    l = 1  # Initial level (starting at the top level of the hierarchy)
    
    # Create a deep copy of the input DataFrame to avoid modifying the original data
    base = emp_man_ref.copy(deep=True)
    
    # _merged is a working DataFrame for merging subordinates at each level
    _merged = base.copy()
    
    # Add the "Level" column to the base DataFrame, initially setting all values to 1
    base["Level"] = l
    
    # While loop runs as long as there are subordinates to process in the current level
    while _merged.shape[0] > 0: 
        l += 1  # Increment the level to reflect deeper levels in the hierarchy
        
        # Perform a merge to find the direct reports (subordinates) of employees
        _merged = _merged.merge(
            emp_man_ref,  # The original DataFrame containing all employee-manager relationships
            left_on="Manager ID",  # Left DataFrame's Manager ID (indicating who manages the employee)
            right_on="Employee ID",  # Right DataFrame's Employee ID (to find the employee's manager's reports)
            suffixes=("_emp", "_man")  # Add suffixes to differentiate between employee and manager columns
        )
        
        # Drop the columns that are no longer needed after the merge
        _merged.drop(columns=["Manager ID_emp", "Employee ID_man"], inplace=True)
        
        # Rename columns to standardize them for further processing
        _merged.rename(columns={"Manager ID_man": "Manager ID", "Employee ID_emp": "Employee ID"}, inplace=True)
        
        # Concatenate the new subordinates (_merged) with the base DataFrame
        base = pd.concat([base, _merged])
        
        # Fill any missing values in the "Level" column with the current level (l)
        base.fillna({"Level": l}, inplace=True)
    
    return base  # Return the final DataFrame containing all employees and their hierarchical levels


# Round values while ensuring the total sum remains 1
def minmax_round(series: pd.Series, decimals: int = 4) -> pd.Series:
    """
    Rounds a pandas Series to a fixed number of decimal places such that
    the total sums to 1 by adjusting the maximum value.
    """
    if not isinstance(series, pd.Series):
        raise TypeError("Input must be a pandas Series.")
    
    if series.empty:
        return series
    
    rounded = series.round(decimals)
    diff = 1 - rounded.sum()

    if np.isclose(diff, 0):
        return rounded

    max_idx = series.idxmax()
    rounded[max_idx] += round(diff, decimals)
    return rounded

# +
# Function for running notebook which checks if it's already been run in the series. 

# +
## Function for exporting a dataset to a specific sheet without disrupting the rest of the workbook
## Function for refreshing a workbook and all possible connections in it
## A single function that does both those things together (update data, then refresh workbook pivot tables)
