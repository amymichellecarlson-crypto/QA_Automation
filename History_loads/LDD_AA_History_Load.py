import pandas as pd
from google.cloud import bigquery
from datetime import datetime

file_path = r'J:\\Department\\ERA\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\Access Data\\QA Automation\\LDD_Active_Agreements_History.xlsx'

dfaa = pd.read_excel(file_path, sheet_name='ACTIVE AGREEMENTS')
dfaa['NDC'] = dfaa['NDC'].astype(str)
dfaa['NDC'] = dfaa['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
dfaa['Load_date'] = datetime.today().strftime('%Y-%m-%d')
dfaa.replace('NaN', None, inplace=True)
dfaa.replace('nan', None, inplace=True)

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_aa = 'LDD_Active_Agreements'
table_aa = client.dataset(dataset_id).table(table_id_aa)

job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfaa, table_aa, job_config=job_config)
job.result()  # Wait for the job to complete

input("Processing complete. Press any key to close...")

# import pandas as pd
# import sys
# from tkinter import Tk, filedialog
# from google.cloud import bigquery
# from openpyxl import writer
# import datetime
# import shutil
# import re

# # Check if a file path is provided as a command line argument
# # if len(sys.argv) > 1:
# #   # A file was dragged and dropped onto the exe, get the file path
# #   file_path = sys.argv[1]
# # else:
# #   # No file was dragged and dropped, open a file dialog
# #   root = Tk()
# #   root.withdraw()  # Hide the main window
# #   file_path = filedialog.askopenfilename(title='Select a file...')
# file_path = r'J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\QA Automation\LDD TRACKER by Drug Name.xlsx'

# # Combine the directory and the new file name to get the output path
# output_path = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\\Access Data\\QA Automation\\LDD_Active_Agreements_History.xlsx"

# # Funtion to clean up drug names (ie: "TALTZ        INJ 80MG/ML" becomes "TALTZ")
# def clean_drug_name(drug_name):
#     # Define the keywords to remove
#     keywords = [' CAP', ' PT   PAK', ' INJ', ' SPRKL', ' TAB', ' PAK', ' KIT', ' SOL', ' GEL', ' SUS', ' LIQ', ' POW', ' NEB', ' CON', ' IMP', ' MIS', ' GRA', 
#                 ' PKG', ' INT', ' INH', ' IUD', ' OIN', ' CHW', ' WAF', ' SUB', ' 1PN', ' 1PEN', ' 1SYR', ' 2PN', ' 2PEN', ' 2SYR', ' 2-SYR', ' 2-DAY', ' 2-PEN',
#                 ' 7DAY', ' PREFL', ' START', ' PEN', ' UNO', ' PSOR', ' MINI', ' SRCLK', ' PUSH', ' PEDIA', ' IV', ' SENS', '-CROH', '-PED', '-PLAQ', ' CROHN', ' PLAQU', 
#                 ' PACK', ' REFIL', ' TITRTN', ' SODIUM', 'N C']

#     # Remove the keywords and everything after them
#     for keyword in keywords:
#         drug_name = re.sub(rf'\s*{keyword}.*', '', drug_name)
    
#     return drug_name.strip()

# def format_rate(rate):
#     if isinstance(rate, float):
#         return f"{rate * 100:.2f}%"
#     elif isinstance(rate, str) and rate.endswith('%'):
#         return f"{float(rate[:-1]):.2f}%"
#     else:
#         return rate

# dfaa = pd.read_excel(file_path, sheet_name='Active Agreements')
# dfaa.columns = dfaa.columns.str.replace(' ', '_').str.replace('#', '_Num').str.replace('\n', '_').str.replace('(', '').str.replace(')', '').str.replace('\\', '_').str.replace('/', '_').str.replace('-', '_').str.replace('?', '').str.replace('.', '').str.replace('&', 'and')
# columns = ['Pharmacy_Name','Drug_Name_Strength_not_Included','Contract_Effective_Date','Contracted_Rate']
# dfaa = dfaa[columns]
# dfaa['Drug_Name_Strength_not_Included'] = dfaa['Drug_Name_Strength_not_Included'].str.upper()
# dfaa['Contracted_Rate'] = dfaa['Contracted_Rate'].apply(format_rate)
# dfaa['Drug_Name'] = dfaa.apply(lambda row: clean_drug_name(row['Drug_Name_Strength_not_Included']), axis=1)

# dfaa = dfaa.astype(str)
# dfaa.replace('NaN', None, inplace=True)
# dfaa.replace('nan', None, inplace=True)
# dfaa.replace('nan%', None, inplace=True)

# # Initialize the BigQuery client
# client = bigquery.Client(project='prod-edap-ws-ae')

# # Define the dataset and table name
# dataset_id = 'Fee_Schedule_QA'
# table_id_aa = 'LDD_Tracker_AA_Temp'
# table_aa = client.dataset(dataset_id).table(table_id_aa)

# try:
#         client.delete_table(table_aa)
# except:
#         pass
# job_config = bigquery.LoadJobConfig()
# job = client.load_table_from_dataframe(dfaa, table_aa, job_config=job_config)
# job.result()  # Wait for the job to complete

# queryaa = """
#         SELECT DISTINCT
#         PID.PID_Product_ID as NDC,
#         PRD.PRD_Description_Abbrev as PRD_Label_Desc,
#         PRD.GPI_ID_Number as GPI_ID_Number,
#         PRD.PRD_Multi_Source as PRD_MultiSource,
#         PRD.PRD_Name_Name_Ext as PRD_NameName_Ext,
#         Pharmacy_Name,Drug_Name_Strength_Not_Included,Drug_Name,Contract_Effective_Date,Contracted_Rate
#         FROM `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Tracker_AA_Temp` na
#         LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	on (PRD.PRD_Name_Name_Ext like concat(trim(upper(na.Drug_Name)),'%') or PRD.PRD_Description_Abbrev like concat(trim(upper(na.Drug_Name)),'%'))
#             and (PRD.PRD_Status = 'A' or (PRD.PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
#         LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID on PID.PRD_Key = PRD.PRD_Key  
# """

# # Run the queryna and convert to a Pandas DataFrame
# resultaa = client.query(queryaa).to_dataframe()

# # Export to Excel
# with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
#         resultaa.to_excel(writer, sheet_name='ACTIVE AGREEMENTS', index=False)
#         worksheet = writer.sheets['ACTIVE AGREEMENTS']
#         for i, col in enumerate(resultaa.columns):
#                 column_len = max(resultaa[col].astype(str).map(len).max(), len(col))
#                 worksheet.set_column(i, i, column_len + 2)        

# client.delete_table(table_aa)

