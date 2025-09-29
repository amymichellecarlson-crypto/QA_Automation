import pandas as pd
import sys
from tkinter import Tk, filedialog
from google.cloud import bigquery
from openpyxl import writer
import datetime
import shutil
import re
from datetime import datetime
from dateutil.relativedelta import relativedelta

# Check if a file path is provided as a command line argument
if len(sys.argv) > 1:
  # A file was dragged and dropped onto the exe, get the file path
  file_path = sys.argv[1]
else:
  # No file was dragged and dropped, open a file dialog
  root = Tk()
  root.withdraw()  # Hide the main window
  file_path = filedialog.askopenfilename(title='Select a file...')
# file_path = r'J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\QA Automation\LDD TRACKER by Drug Name.xlsx'

# Calculate the first day of the next month
today = datetime.today()
next_month = today + relativedelta(months=1, day=1)
formatted_date = next_month.strftime('%Y%m%d')

# Combine the directory and the new file name to get the output path
output_path = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\\Access Data\\QA Automation\\LDD_TRACKER.xlsx"
output_path2 = output_path.replace("LDD_TRACKER.xlsx", f"Archive\\LDD_TRACKER_{formatted_date}.xlsx")

# Funtion to clean up drug names (ie: "TALTZ        INJ 80MG/ML" becomes "TALTZ")
def clean_drug_name(drug_name):
    # Define the keywords to remove
    keywords = [' CAP', ' PT   PAK', ' INJ', ' SPRKL', ' TAB', ' PAK', ' KIT', ' SOL', ' GEL', ' SUS', ' LIQ', ' POW', ' NEB', ' CON', ' IMP', ' MIS', ' GRA', 
                ' PKG', ' INT', ' INH', ' IUD', ' OIN', ' CHW', ' WAF', ' SUB', ' 1PN', ' 1PEN', ' 1SYR', ' 2PN', ' 2PEN', ' 2SYR', ' 2-SYR', ' 2-DAY', ' 2-PEN',
                ' 7DAY', ' PREFL', ' START', ' PEN', ' UNO', ' PSOR', ' MINI', ' SRCLK', ' PUSH', ' PEDIA', ' SENS', '-CROH', '-PED', '-PLAQ', ' CROHN', ' PLAQU', 
                ' PACK', ' REFIL', ' TITRTN']

    # Remove the keywords and everything after them
    for keyword in keywords:
        drug_name = re.sub(rf'\s*{keyword}.*', '', drug_name)
    
    return drug_name.strip()

def format_rate(rate):
    if isinstance(rate, float):
        return f"{rate * 100:.2f}%"
    elif isinstance(rate, str) and rate.endswith('%'):
        return f"{float(rate[:-1]):.2f}%"
    else:
        return rate

dfna = pd.read_excel(file_path, sheet_name='New Agreements', skiprows=1)
dfna.columns = dfna.columns.str.replace(' ', '_').str.replace('#', '_Num').str.replace('\n', '_').str.replace('(', '').str.replace(')', '').str.replace('\\', '_').str.replace('/', '_').str.replace('-', '_').str.replace('?', '').str.replace('.', '').str.replace('&', 'and')
columns = ['Pharmacy_Name','Drug_Name_Form_Strength_Not_Included','Contract_Effective_Date','Contracted_Rate']
dfna = dfna[columns]
dfna['Contracted_Rate'] = dfna['Contracted_Rate'].apply(format_rate)
dfna['Drug_Name'] = dfna.apply(lambda row: clean_drug_name(row['Drug_Name_Form_Strength_Not_Included']), axis=1)
dfna = dfna.astype(str)
dfna.replace('NaN', None, inplace=True)
dfna.replace('nan', None, inplace=True)
dfna.replace('nan%', None, inplace=True)

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_na = 'LDD_Tracker_NA_Temp'
table_na = client.dataset(dataset_id).table(table_id_na)

try:
        client.delete_table(table_na)
except:
        pass

job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfna, table_na, job_config=job_config)
job.result()  # Wait for the job to complete

queryna = """
        INSERT INTO `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Active_Agreements` (NDC, PRD_Label_Desc, GPI_ID_Number, PRD_MultiSource, PRD_NameName_Ext, Pharmacy_Name, Drug_Name_Strength_Not_Included, Drug_Name, Contract_Effective_Date, Contracted_Rate, Load_date)
        SELECT DISTINCT
        PID.PID_Product_ID as NDC,
        PRD.PRD_Description_Abbrev as PRD_Label_Desc,
        PRD.GPI_ID_Number as GPI_ID_Number,
        PRD.PRD_Multi_Source as PRD_MultiSource,
        PRD.PRD_Name_Name_Ext as PRD_NameName_Ext,
        Pharmacy_Name,Drug_Name_Form_Strength_Not_Included as Drug_Name_Strength_Not_Included,Drug_Name,
        Cast(Contract_Effective_Date as STRING) as Contract_Effective_Date,
        Cast(Contracted_Rate as STRING) as Contracted_Rate, 
        Cast(Cast(current_date() as date) as STRING) as Load_date
        FROM `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Tracker_NA_Temp` na
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	on PRD.PRD_Name_Name_Ext like concat(trim(upper(na.Drug_Name)),'%') 
                and (PRD.PRD_Status = 'A' or (PRD.PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID on PID.PRD_Key = PRD.PRD_Key
"""

# Run the queryna
query_jobna = client.query(queryna)
query_jobna.result()

dfar = pd.read_excel(file_path, sheet_name='ARxWP LDD Rates', skiprows=1)
dfar.columns = dfar.columns.str.replace(' ', '_').str.replace('#', '_Num').str.replace('\n', '_').str.replace('(', '').str.replace(')', '').str.replace('\\', '_').str.replace('/', '_').str.replace('-', '_').str.replace('?', '').str.replace('.', '').str.replace('&', 'and')
columns = ['Pharmacy_Name','Drug_Name','Drug_Name_Form_Strength','GPI_Number','NDC','Effective_Date','Rate']
dfar = dfar[columns]
dfar['Rate'] = dfar['Rate'].apply(format_rate)
dfar['Drug_Name_trimmed'] = dfar.apply(lambda row: clean_drug_name(row['Drug_Name']), axis=1)
dfar = dfar.astype(str)
dfar['NDC'] = dfar['NDC'].str.replace('.0', '')
dfar['NDC'] = dfar['NDC'].str.zfill(11)
dfar.replace('NaN', None, inplace=True)
dfar.replace('nan', None, inplace=True)
dfar.replace('nan%', None, inplace=True)

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_ar = 'LDD_Tracker_ARxWP_Temp'
table_ar = client.dataset(dataset_id).table(table_id_ar)

try:
        client.delete_table(table_ar)
except:
        pass
job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfar, table_ar, job_config=job_config)
job.result()  # Wait for the job to complete

queryar = """
        INSERT INTO `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Arxwp` (NDC, PRD_Label_Desc, GPI_ID_Number, PRD_MultiSource, PRD_NameName_Ext, Pharmacy_Name, Drug_Name, Drug_Name_trimmed, Drug_Name_Form_Strength, Effective_Date, Rate, Load_date)
        SELECT DISTINCT
        PID.PID_Product_ID as NDC,
        PRD.PRD_Description_Abbrev as PRD_Label_Desc,
        PRD.GPI_ID_Number as GPI_ID_Number,
        PRD.PRD_Multi_Source as PRD_MultiSource,
        PRD.PRD_Name_Name_Ext as PRD_NameName_Ext,
        Pharmacy_Name, Drug_Name, Drug_Name_trimmed, Drug_Name_Form_Strength, 
        Cast(Effective_Date as STRING) as Effective_Date, 
        Cast(Rate as STRING) as Rate, 
        Cast(Cast(current_date() as date) as STRING) as Load_date
        FROM `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Tracker_ARxWP_Temp` na
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	on PRD.PRD_Name_Name_Ext like concat(trim(upper(na.Drug_Name_trimmed)),'%') 
                and (PRD.PRD_Status = 'A' or (PRD.PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID on PID.PRD_Key = PRD.PRD_Key
"""
# Run the queryar
query_jobar = client.query(queryar)
query_jobar.result()

client.delete_table(table_na)
client.delete_table(table_ar)

qaa = """SELECT DISTINCT * FROM `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Active_Agreements`"""
resultna = client.query(qaa).to_dataframe()

qar = """SELECT DISTINCT * FROM `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Arxwp`"""
resultar = client.query(qar).to_dataframe()

# Export to Excel
with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
        resultna.to_excel(writer, sheet_name='ACTIVE AGREEMENTS', index=False)
        worksheet = writer.sheets['ACTIVE AGREEMENTS']
        for i, col in enumerate(resultna.columns):
                column_len = max(resultna[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)

        resultar.to_excel(writer, sheet_name='ARxWP', index=False)
        worksheet = writer.sheets['ARxWP']
        for i, col in enumerate(resultar.columns):
                column_len = max(resultar[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)       

# Copy the file from output_path to output_path2
shutil.copy(output_path, output_path2)

input("Processing complete. Press any key to close...")