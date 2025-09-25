# Excel Data Processing and Risk Analysis Tool

This project provides a Python script for automating the processing and analysis of contract data from an Excel file. The script is designed to consolidate data from multiple monthly worksheets, perform VLOOKUP-like operations to match related records, and assign a risk rating based on "days overdue" criteria.

## Key Features

- **Data Consolidation**: Automatically reads all worksheets from a single Excel file and merges them into a unified dataset.
- **Information Matching**: Emulates the `VLOOKUP` functionality of Excel by matching `合同号` (Contract ID) with `合同号1` (Related Contract ID) to update `超期天数` (Days Overdue) for relevant records.
- **Risk Assessment**: Assigns a risk level (M0-M4) to each contract based on the calculated "Days Overdue."
- **Result Export**: Exports the final, processed data into a new, clean Excel file for review and further analysis.

## Tech Stack

- **Python 3**
- **Pandas**: For core data manipulation and analysis.
- **Openpyxl**: Required by Pandas to read and write `.xlsx` files.

## How to Use

1.  **Set Up Environment**:
    Ensure you have Python installed. Then, install the necessary libraries using pip:
    ```bash
    pip install pandas openpyxl
    ```

2.  **Prepare Data File**:
    Place your source Excel file, named `一般案件参数表.xlsx`, in the same directory as the `process_excel_data.py` script.

3.  **Run the Script**:
    Open your terminal or command prompt, navigate to the project directory, and execute the script:
    ```bash
    python process_excel_data.py
    ```

4.  **Check the Output**:
    Upon successful execution, the script will generate a new file named `risk_analysis_output.xlsx` in the same directory. This file contains the complete, processed dataset.
