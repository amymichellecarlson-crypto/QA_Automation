import pandas as pd
from google.cloud import bigquery
from datetime import datetime 
from dateutil.relativedelta import relativedelta
import shutil
from openpyxl import load_workbook

# # Check if a file path is provided as a command line argument
# if len(sys.argv) > 1:
#   # A file was dragged and dropped onto the exe, get the file path
#   file_path = sys.argv[1]
# else:
#   # No file was dragged and dropped, open a file dialog
#   root = Tk()
#   root.withdraw()  # Hide the main window
#   file_path = filedialog.askopenfilename(title='Select a file...')

file_path = r'J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\Access Data\\QA Automation\\LDD_TRACKER.xlsx'

# Combine the directory and the new file name to get the output path
output_path = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\\Access Data\\QA Automation\\LDD_TRACKER.xlsx"

# Calculate the first day of the next month
today = datetime.today()
next_month = today + relativedelta(months=1, day=1)
formatted_date = next_month.strftime('%Y%m%d')

# Create output_path2 by inserting formatted_date
output_path2 = output_path.replace("LDD_TRACKER.xlsx", f"Archive\\LDD_TRACKER_{formatted_date}.xlsx")

dfaa = pd.read_excel(file_path, sheet_name='NEW AGREEMENTS')
dfaa['NDC'] = dfaa['NDC'].astype(str)
dfaa['NDC'] = dfaa['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
dfaa.rename(columns={'Drug_Name_Form_Strength_Not_Included': 'Drug_Name_Strength_Not_Included'}, inplace=True)

# Convert all string values to uppercase
dfaa = dfaa.applymap(lambda x: x.upper() if isinstance(x, str) else x)

dfaa['Load_date'] = datetime.today().strftime('%Y-%m-%d')
dfaa.replace('NaN', None, inplace=True)
dfaa.replace('nan', None, inplace=True)

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_aa = 'LDD_Active_Agreements'
table_aa = client.dataset(dataset_id).table(table_id_aa)

# appends new agreements to active agreements table
job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfaa, table_aa, job_config=job_config)
job.result()  # Wait for the job to complete

dfar = pd.read_excel(file_path, sheet_name='ARxWP')
# dfar = dfar.astype(str)
dfar['NDC'] = dfar['NDC'].astype(str)
dfar['NDC'] = dfar['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
dfar['Load_date'] = datetime.today().strftime('%Y-%m-%d')
dfar.replace('NaN', None, inplace=True)
dfar.replace('nan', None, inplace=True)

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_ar = 'LDD_Arxwp'
table_ar = client.dataset(dataset_id).table(table_id_ar)

# overwrites Arxwp table each month
job_config = bigquery.LoadJobConfig(write_disposition="WRITE_TRUNCATE")
job = client.load_table_from_dataframe(dfar, table_ar, job_config=job_config)
job.result()  # Wait for the job to complete


queryall = """
        SELECT DISTINCT * FROM `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Active_Agreements`

"""
# Run the queryar and convert to a Pandas DataFrame
resultall = client.query(queryall).to_dataframe()

# Load the existing workbook
book = load_workbook(output_path)

with pd.ExcelWriter(output_path, engine='openpyxl', mode='a', if_sheet_exists='new') as writer:
    
    # Write the DataFrame to a new sheet
    resultall.to_excel(writer, sheet_name='ALL AGREEMENTS HISTORY', index=False)

shutil.copy(output_path, output_path2)

input("Processing complete. Press any key to close...")