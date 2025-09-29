# QA Automation

The purpose of this group of Python programs is to automate the Fee Schedule Quality Check done by the Specialty Program Management team each month to ensure the rates and fee schedules are accurate. All of these programs are user run. The scripts interact with Google BigQuery for data retrieval and manipulation, and use Excel files for input and output.

Author: Amy Carlson  
Create Date: 05/20/2024

Owner: Dan Rossmann  
New Owner Date: 01/30/2025

## Files

### `QA_CHECK_HISTORY.PY`

This script performs historical QA checks on fee schedules. It retrieves data from BigQuery, processes it, and compares it with provided Excel files. The results are saved in a new Excel file.

#### Key Functions:
- **Clean_columns(df)**: Cleans and formats the columns of a DataFrame.
- **Get_columns(file_name, sheet_name)**: Retrieves columns based on file and sheet names.
- **LD_check(df, dfld)**: Merges and checks data for discrepancies.
- **rate_check(df, dfpu)**: Compares rate columns between DataFrames.
- **ld_rate_check(dfldr, ldrate)**: Checks and compares LD rates.

### `QA_LDD_PREP_APPEND.PY`

This script prepares and appends new LDD (Long-Duration Drug) agreements to the existing dataset. It cleans and formats the data, uploads it to BigQuery, and updates the main dataset.

#### Key Functions:
- **clean_drug_name(drug_name)**: Cleans up drug names by removing unnecessary keywords.
- **format_rate(rate)**: Formats rate values as percentages.

### `QA_PRICE_UPDATE_PREP_APPEND.PY`

This script prepares and appends new price updates to the existing dataset. It processes the data, uploads it to BigQuery, and updates the main dataset.

#### Key Functions:
- **format_rate(rate)**: Formats rate values as percentages.

## Usage

1. Ensure you have the necessary dependencies installed, including `pandas`, `tkinter`, `google-cloud-bigquery`, `openpyxl`, and `dateutil`.
2. Run the scripts from the command line or by dragging and dropping the input Excel files onto the executable.
3. Follow the prompts to select files if not provided as command line arguments.
4. The scripts will process the data, update BigQuery tables, and save the results to specified output paths.

## Dependencies

- pandas
- tkinter
- google-cloud-bigquery
- openpyxl
- dateutil

## Updating the Scripts

When updated the python script needs to be compiled using pyinstaller using the following commands

```sh
cd "the directory the python file is located"
pyinstaller --onefile QA_Check_History.py
```

The compiled exe file is found in the dist folder. 

