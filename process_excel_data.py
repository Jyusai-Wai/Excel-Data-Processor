import pandas as pd
import numpy as np


def load_and_combine_sheets(excel_path: str) -> pd.DataFrame | None:
    """
    Reads all worksheets from a specified Excel file and combines them into a single DataFrame.
    It assumes that all worksheets share a similar structure.

    Args:
        excel_path: The file path to the source Excel file.

    Returns:
        A pandas DataFrame containing data from all sheets, or None if an error occurs.
    """
    try:
        xls = pd.ExcelFile(excel_path)
        sheet_names = xls.sheet_names

        df_list = []
        for sheet_name in sheet_names:
            print(f"Reading worksheet: {sheet_name}...")
            # header=1 assumes the second row (index 1) is the header.
            df = pd.read_excel(xls, sheet_name=sheet_name, header=1)
            # Add a column to track the source sheet (month) for each row.
            df['Source_Month'] = sheet_name
            df_list.append(df)

        # Concatenate all DataFrames into one.
        combined_df = pd.concat(df_list, ignore_index=True)
        print("All worksheets have been successfully combined.")
        return combined_df

    except FileNotFoundError:
        print(f"Error: The file '{excel_path}' was not found. Please check the file name and path.")
        return None
    except Exception as e:
        print(f"An error occurred while reading the Excel file: {e}")
        return None


def assign_risk_level(days_overdue: float) -> str:
    """
    Assigns a risk level string based on the number of days overdue.

    Args:
        days_overdue: The number of days a contract is overdue.

    Returns:
        A string representing the risk level (e.g., 'M0', 'M1', 'M4').
    """
    if days_overdue > 90:
        return 'M4'
    elif 60 < days_overdue <= 90:
        return 'M3'
    elif 30 < days_overdue <= 60:
        return 'M2'
    elif 0 < days_overdue <= 30:
        return 'M1'
    elif days_overdue == 0:
        return 'M0'
    else:
        # Handle negative days or other unexpected values.
        return 'Unknown'


def process_data(df: pd.DataFrame) -> pd.DataFrame | None:
    """
    Performs the core data processing: VLOOKUP simulation and risk assessment.

    Note: Column names from the source Excel file are used directly as strings.

    Args:
        df: The combined DataFrame containing data from all sheets.

    Returns:
        A new DataFrame with processed data and risk ratings, or None if input is invalid.
    """
    if df is None or df.empty:
        print("Input DataFrame is empty. Terminating process.")
        return None

    # 1. Select essential columns. Using .copy() to avoid SettingWithCopyWarning.
    # The column names below are literals from your original Chinese Excel file.
    required_cols = ['合同号', '期末余额本币（不含小于0）', '合同号1', '超期天数', 'Source_Month']
    core_df = df[required_cols].copy()

    # 2. Clean data by removing rows where the primary contract ID is missing.
    core_df.dropna(subset=['合同号'], inplace=True)

    # 3. VLOOKUP Simulation: Match 'Days Overdue' based on contract IDs.
    # Create a lookup table: a unique mapping of 'Contract ID' to its 'Days Overdue'.
    lookup_table = core_df[['合同号', '超期天数']].drop_duplicates(subset=['合同号'])

    # Perform a left merge to find the 'Days Overdue' for each '合同号1' (Related Contract ID).
    # This is equivalent to VLOOKUP('合同号1', lookup_table, 2, FALSE) in Excel.
    merged_df = pd.merge(
        core_df,
        lookup_table,
        left_on='合同号1',  # Column from the left table (core_df)
        right_on='合同号',  # Column from the right table (lookup_table)
        how='left',  # Keep all rows from the left table
        suffixes=('', '_lookup')  # Suffix for overlapping column names ('超期天数')
    )

    # 4. Determine the final 'Days Overdue'.
    # If a match was found ('超期天数_lookup' is not null), use the matched value.
    # Otherwise, keep the original '超期天数' for that row.
    merged_df['Final_Days_Overdue'] = np.where(
        merged_df['超期天数_lookup'].notna(),
        merged_df['超期天数_lookup'],
        merged_df['超期天数']
    )

    # 5. Apply the risk assessment function to the final overdue days.
    merged_df['Risk_Level'] = merged_df['Final_Days_Overdue'].apply(assign_risk_level)

    # 6. Clean up the DataFrame by dropping intermediate helper columns.
    final_df = merged_df.drop(columns=['合同号_lookup', '超期天数_lookup'])

    print("Data processing and risk assessment complete.")
    return final_df


def main():
    """
    Main function to orchestrate the entire data processing pipeline.
    """
    input_filename = '一般案件参数表.xlsx'
    output_filename = 'risk_analysis_output.xlsx'

    # Step 1: Load and combine data from all sheets.
    all_data = load_and_combine_sheets(input_filename)

    # Step 2: Process the combined data.
    processed_data = process_data(all_data)

    # Step 3: Save the final results to a new Excel file.
    if processed_data is not None:
        try:
            processed_data.to_excel(output_filename, index=False, engine='openpyxl')
            print(f"Success! The processed data has been saved to '{output_filename}'")
        except Exception as e:
            print(f"An error occurred while saving the output file: {e}")


# This ensures that main() is called only when the script is executed directly.
if __name__ == '__main__':
    main()