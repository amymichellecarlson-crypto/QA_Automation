import pandas as pd
from google.cloud import bigquery
from datetime import datetime
import sys

# Check if a file path is provided as a command line argument
if len(sys.argv) > 1:
  # A file was dragged and dropped onto the exe, get the file path
  file_path = sys.argv[1]
else:
  # No file was dragged and dropped, open a file dialog
  file_path = r'J:\Department\ERA\Specialty Fee Schedule Maintenance Reporting\Specialty Automation Solution\Package ID Grid\Access Data\QA Automation\Price_Updates.xlsx'

dfac = pd.read_excel(file_path, sheet_name='ACCREDO DATA')
# dfac = dfac.astype(str)
dfac['GPI_ID_Number'] = dfac['GPI_ID_Number'].astype(str)
dfac['NDC'] = dfac['NDC'].astype(str)
dfac['NDC'] = dfac['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
dfac['Rate_Effective_Date'] = pd.to_datetime(dfac['Rate_Effective_Date']).dt.date
dfac['Peff'] = pd.to_datetime(dfac['Peff']).dt.date
dfac['PThru'] = pd.to_datetime(dfac['PThru']).dt.date
dfac['Load_date'] = datetime.today().strftime('%Y-%m-%d')
dfac.replace('NaN', None, inplace=True)
dfac.replace('nan', None, inplace=True)
# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_ac = 'Accredo_Price_Updates'
table_ac = client.dataset(dataset_id).table(table_id_ac)

job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfac, table_ac, job_config=job_config)
job.result()  # Wait for the job to complete

dfar = pd.read_excel(file_path, sheet_name='ALLIANCE DATA')
# dfar = dfar.astype(str) 
dfar['GPI_ID_Number'] = dfar['GPI_ID_Number'].astype(str)
dfar['NDC'] = dfar['NDC'].astype(str)
dfar['NDC'] = dfar['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
dfar['Rate_Effective_Date'] = pd.to_datetime(dfar['Rate_Effective_Date']).dt.date
dfar['Peff'] = pd.to_datetime(dfar['Peff']).dt.date
dfar['PThru'] = pd.to_datetime(dfar['PThru']).dt.date
dfar['Load_date'] = datetime.today().strftime('%Y-%m-%d')
dfar.replace('NaN', None, inplace=True)
dfar.replace('nan', None, inplace=True)

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_ar = 'Arxwp_Price_Updates'
table_ar = client.dataset(dataset_id).table(table_id_ar)

job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfar, table_ar, job_config=job_config)
job.result()  # Wait for the job to complete

input("Processing complete. Press any key to close...")