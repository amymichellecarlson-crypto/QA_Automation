import pandas as pd
import sys
from tkinter import Tk, filedialog
from google.cloud import bigquery
from openpyxl import writer
import datetime
import shutil

# Check if a file path is provided as a command line argument
if len(sys.argv) > 1:
  # A file was dragged and dropped onto the exe, get the file path
  file_path = sys.argv[1]
else:
  # No file was dragged and dropped, open a file dialog
  root = Tk()
  root.withdraw()  # Hide the main window
  file_path = filedialog.askopenfilename(title='Select a file...')
# file_path = r'J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\QA Automation\Price Updates_7.1.24.xlsx'

# Combine the directory and the new file name to get the output path
output_path = r"J:\Department\ERA\Specialty Fee Schedule Maintenance Reporting\Specialty Automation Solution\Package ID Grid\Access Data\QA Automation\Price_Updates.xlsx"

# Calculate the first day of the next month
next_month = datetime.date.today().replace(day=1, month=datetime.date.today().month + 1)

# Format it as "YYYYMM01"
formatted_date = next_month.strftime("%Y%m01")

# Create output_path2 by inserting formatted_date
output_path2 = output_path.replace("Price_Updates.xlsx", f"Archive\\Price_Updates_{formatted_date}.xlsx")

dfac = pd.read_excel(file_path, sheet_name='Accredo')
dfac.columns = ['Direction','DrugNote','PRDNameNameExt','Core','BRAND_GENERIC','NDCs','LD_Flag_for_Irx_Network','Accredo_PDL','Accredo_Med_D_PDL','Cambia','FL',
              'HCSC_Exclusive','HCSC_Non_Exclusive','HCSC_OK','MN','MN_Medicaid','NC_Exclusive','NC_Non_Exclusive','ND_Exclusive','ND_Limited','WY_Exclusive',
              'KS_Exclusive','KS_Non_Exclusive','NE_Exclusive','NE_Non_Exclusive','NE_ASO','HZ_Exclusive','Prime_Standard_Exclusive','Prime_Standard_Open',
              'AL_Exclusive','AL_Non_Exclusive','RI_Exclusive','RI_Non_Exclusive','CBC_Exclusive','CBC_Open']

dfac = dfac[~dfac['Direction'].isin(['Add', 'Other', 'Held'])]
word_to_exclude = 'Hold'
dfac = dfac[dfac['Direction'].apply(lambda x: word_to_exclude.lower() not in x.lower())]
dfac = dfac[dfac['Accredo_PDL'].notnull() | dfac['Accredo_Med_D_PDL'].notnull() | dfac['Cambia'].notnull() | dfac['FL'].notnull() | dfac['HCSC_Exclusive'].notnull() | dfac['HCSC_Non_Exclusive'].notnull() | dfac['HCSC_OK'].notnull() | dfac['MN'].notnull() | dfac['MN_Medicaid'].notnull() | dfac['NC_Exclusive'].notnull() | dfac['NC_Non_Exclusive'].notnull() | dfac['ND_Exclusive'].notnull() | dfac['ND_Limited'].notnull() | dfac['WY_Exclusive'].notnull() | dfac['KS_Exclusive'].notnull() | dfac['KS_Non_Exclusive'].notnull() | dfac['NE_Exclusive'].notnull() | dfac['NE_Non_Exclusive'].notnull() | dfac['NE_ASO'].notnull() | dfac['HZ_Exclusive'].notnull() | dfac['Prime_Standard_Exclusive'].notnull() | dfac['Prime_Standard_Open'].notnull() | dfac['AL_Exclusive'].notnull() | dfac['AL_Non_Exclusive'].notnull() | dfac['RI_Exclusive'].notnull() | dfac['RI_Non_Exclusive'].notnull() | dfac['CBC_Exclusive'].notnull() | dfac['CBC_Open'].notnull()]
dfac = dfac.astype(str)
dfac.replace('NaN', None, inplace=True)
dfac.replace('nan', None, inplace=True)
# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_ac = 'Price_Update_Accredo_Temp'
table_ac = client.dataset(dataset_id).table(table_id_ac)

try:
        client.delete_table(table_ac)
except:
        pass
job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfac, table_ac, job_config=job_config)
job.result()  # Wait for the job to complete

queryac = """
        SELECT DISTINCT
        DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH) as Rate_Effective_Date,
        PID.PID_Product_ID as NDC,
        PRD.PRD_Effective_Date as Peff,
        PRD.PRD_Termination_Date as PThru,
        PRD_Status as PRD_Sts,	
        PRD.PRD_Description_Abbrev as PRD_Label_Desc,
        PRD.GPI_ID_Number as GPI_ID_Number,
        PRD.PRD_Multi_Source as PRD_MultiSource,
        PRD.PRD_Name_Name_Ext as PRD_NameName_Ext,
        PRD.RAD_Route_of_Admin_Code as RAD_Route_of_Admin_Code,
        Accredo_PDL, Accredo_Med_D_PDL, Cambia, FL, HCSC_Exclusive, HCSC_Non_Exclusive, HCSC_OK, MN, MN_Medicaid, NC_Exclusive, NC_Non_Exclusive, ND_Exclusive, ND_Limited, WY_Exclusive, KS_Exclusive, KS_Non_Exclusive, NE_Exclusive, NE_Non_Exclusive, NE_ASO, HZ_Exclusive, Prime_Standard_Exclusive, Prime_Standard_Open, AL_Exclusive, AL_Non_Exclusive, RI_Exclusive, RI_Non_Exclusive, CBC_Exclusive, CBC_Open
        FROM `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	ON PID.PRD_Key = PRD.PRD_Key
        join `prod-edap-ws-ae.Fee_Schedule_QA.Price_Update_Accredo_Temp` pu on PRD.PRD_Name_Name_Ext like concat(trim(pu.PRDNameNameExt),'%')
        where (PRD_Status = 'A' or (PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
"""

# Run the queryac and convert to a Pandas DataFrame
resultac = client.query(queryac).to_dataframe()

dfar = pd.read_excel(file_path, sheet_name='Arxwp')
dfar.columns = ['Direction','Drug_Note','PRDNameNameExt','Core_Cateogry','BRAND_GENERIC','NDC','GPI','ARxWP_PDL','Med_D_PDL','HCSC_Exclusive','HCSC_Non_Exclusive',
              'HCSCFI','HCSC_OK','MN','MNFI','Prime_Exclusive','Prime_Non_Exclusive','PrimeFI','AL','CBC','Boeing','Cambia']

dfar = dfar[~dfar['Direction'].isin(['Add', 'Other', 'Held'])]
word_to_exclude = 'Hold'
dfar = dfar[dfar['Direction'].apply(lambda x: word_to_exclude.lower() not in x.lower())]
dfar = dfar[dfar['ARxWP_PDL'].notnull() | dfar['Med_D_PDL'].notnull() | dfar['HCSC_Exclusive'].notnull() | dfar['HCSC_Non_Exclusive'].notnull() | dfar['HCSCFI'].notnull() | dfar['HCSC_OK'].notnull() | dfar['MN'].notnull() | dfar['MNFI'].notnull() | dfar['Prime_Exclusive'].notnull() | dfar['Prime_Non_Exclusive'].notnull() | dfar['PrimeFI'].notnull() | dfar['AL'].notnull() | dfar['CBC'].notnull() | dfar['Boeing'].notnull() | dfar['Cambia'].notnull()]
dfar = dfar.astype(str)
dfar.replace('NaN', None, inplace=True)
dfar.replace('nan', None, inplace=True)

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

# Define the dataset and table name
dataset_id = 'Fee_Schedule_QA'
table_id_ar = 'Price_Update_Arxwp_Temp'
table_ar = client.dataset(dataset_id).table(table_id_ar)

try:
        client.delete_table(table_ar)
except:
        pass
job_config = bigquery.LoadJobConfig()
job = client.load_table_from_dataframe(dfar, table_ar, job_config=job_config)
job.result()  # Wait for the job to complete

queryar = """
        SELECT DISTINCT
        DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH) as Rate_Effective_Date,
        PID.PID_Product_ID as NDC,
        PRD.PRD_Effective_Date as Peff,
        PRD.PRD_Termination_Date as PThru,
        PRD_Status as PRD_Sts,	
        PRD.PRD_Description_Abbrev as PRD_Label_Desc,
        PRD.GPI_ID_Number as GPI_ID_Number,
        PRD.PRD_Multi_Source as PRD_MultiSource,
        PRD.PRD_Name_Name_Ext as PRD_NameName_Ext,
        PRD.RAD_Route_of_Admin_Code as RAD_Route_of_Admin_Code,
        ARxWP_PDL, Med_D_PDL, HCSC_Exclusive, HCSC_Non_Exclusive, HCSCFI, HCSC_OK, MN, MNFI, Prime_Exclusive, Prime_Non_Exclusive, PrimeFI, AL, CBC, Boeing, Cambia
        FROM `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	ON PID.PRD_Key = PRD.PRD_Key
        join `prod-edap-ws-ae.Fee_Schedule_QA.Price_Update_Arxwp_Temp`pu on PRD.PRD_Name_Name_Ext like concat(trim(pu.PRDNameNameExt),'%')
        where (PRD_Status = 'A' or (PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
"""
# Run the queryar and convert to a Pandas DataFrame
resultar = client.query(queryar).to_dataframe()

queryach = """SELECT * From `prod-edap-ws-ae.Fee_Schedule_QA.Accredo_Price_Updates`"""
resultach = client.query(queryach).to_dataframe()

queryarh = """SELECT * From `prod-edap-ws-ae.Fee_Schedule_QA.Arxwp_Price_Updates`"""
resultarh = client.query(queryarh).to_dataframe()

# Export to Excel
with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
        resultac.to_excel(writer, sheet_name='ACCREDO DATA', index=False)
        worksheet = writer.sheets['ACCREDO DATA']
        for i, col in enumerate(resultac.columns):
                column_len = max(resultac[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)

        resultar.to_excel(writer, sheet_name='ALLIANCE DATA', index=False)
        worksheet = writer.sheets['ALLIANCE DATA']
        for i, col in enumerate(resultar.columns):
                column_len = max(resultar[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)

        resultach.to_excel(writer, sheet_name='HISTORICAL ACCREDO DATA', index=False)
        worksheet = writer.sheets['HISTORICAL ACCREDO DATA']
        for i, col in enumerate(resultach.columns):
                column_len = max(resultach[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)

        resultarh.to_excel(writer, sheet_name='HISTORICAL ALLIANCE DATA', index=False)
        worksheet = writer.sheets['HISTORICAL ALLIANCE DATA']
        for i, col in enumerate(resultarh.columns):
                column_len = max(resultarh[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)
        

client.delete_table(table_ac)
client.delete_table(table_ar)

# Copy the file from output_path to output_path2
shutil.copy(output_path, output_path2)

input("Processing complete. Press any key to close...")