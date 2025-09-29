import pandas as pd
import sys
from tkinter import Tk, filedialog
from google.cloud import bigquery
from openpyxl import writer
import shutil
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
# file_path = r'J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\QA Automation\Price Updates_7.1.24.xlsx'

# Calculate the first day of the next month
current_date = datetime.now()
next_month = current_date + relativedelta(months=1)
next_month = next_month.replace(day=1)

formatted_date = next_month.strftime("%Y%m01")

output_path = r"J:\Department\ERA\Specialty Fee Schedule Maintenance Reporting\Specialty Automation Solution\Package ID Grid\Access Data\QA Automation\Price_Updates.xlsx"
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
        INSERT INTO `prod-edap-ws-ae.Fee_Schedule_QA.Accredo_Price_Updates` (Rate_Effective_Date,NDC, Peff, PThru, PRD_Sts, PRD_Label_Desc, GPI_ID_Number, PRD_MultiSource, PRD_NameName_Ext, RAD_Route_of_Admin_Code, Accredo_PDL, Accredo_Med_D_PDL, Cambia, FL, HCSC_Exclusive, HCSC_Non_Exclusive, HCSC_OK, MN, MN_Medicaid, NC_Exclusive, NC_Non_Exclusive, ND_Exclusive, ND_Limited, WY_Exclusive, KS_Exclusive, KS_Non_Exclusive, NE_Exclusive, NE_Non_Exclusive, NE_ASO, HZ_Exclusive, Prime_Standard_Exclusive, Prime_Standard_Open, AL_Exclusive, AL_Non_Exclusive, RI_Exclusive, RI_Non_Exclusive, CBC_Exclusive, CBC_Open, Load_date)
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
        Cast(Accredo_PDL as FLOAT64) as Accredo_PDL,
        Cast(Accredo_Med_D_PDL as FLOAT64) as Accredo_Med_D_PDL, 
        Cast(Cambia as FLOAT64) as Cambia,
        Cast(FL as FLOAT64) as FL,
        Cast(HCSC_Exclusive as FLOAT64) as HCSC_Exclusive,
        Cast(HCSC_Non_Exclusive as FLOAT64) as HCSC_Non_Exclusive,
        Cast(HCSC_OK as FLOAT64) as HCSC_OK,
        Cast(MN as FLOAT64) as MN,
        Cast(MN_Medicaid as FLOAT64) as MN_Medicaid,
        Cast(NC_Exclusive as FLOAT64) as NC_Exclusive,
        Cast(NC_Non_Exclusive as FLOAT64) as NC_Non_Exclusive,
        Cast(ND_Exclusive as FLOAT64) as ND_Exclusive,
        Cast(ND_Limited as FLOAT64) as ND_Limited,
        Cast(WY_Exclusive as FLOAT64) as WY_Exclusive,
        Cast(KS_Exclusive as FLOAT64) as KS_Exclusive,
        Cast(KS_Non_Exclusive as FLOAT64) as KS_Non_Exclusive,
        Cast(NE_Exclusive as FLOAT64) as NE_Exclusive,
        Cast(NE_Non_Exclusive as FLOAT64) as NE_Non_Exclusive,
        Cast(NE_ASO as FLOAT64) as NE_ASO,
        Cast(HZ_Exclusive as FLOAT64) as HZ_Exclusive,
        Cast(Prime_Standard_Exclusive as FLOAT64) as Prime_Standard_Exclusive,
        Cast(Prime_Standard_Open as FLOAT64) as Prime_Standard_Open,
        Cast(AL_Exclusive as FLOAT64) as AL_Exclusive,
        Cast(AL_Non_Exclusive as FLOAT64) as AL_Non_Exclusive,
        Cast(RI_Exclusive as FLOAT64) as RI_Exclusive,
        Cast(RI_Non_Exclusive as FLOAT64) as RI_Non_Exclusive,
        Cast(CBC_Exclusive as FLOAT64) as CBC_Exclusive,
        Cast(CBC_Open as FLOAT64) as CBC_Open,
        Cast(Cast(current_date() as date) as STRING) as Load_date
        FROM `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	ON PID.PRD_Key = PRD.PRD_Key
        join `prod-edap-ws-ae.Fee_Schedule_QA.Price_Update_Accredo_Temp` pu on PRD.PRD_Name_Name_Ext like concat(trim(pu.PRDNameNameExt),'%')
        where (PRD_Status = 'A' or (PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
"""

# Run the queryarc
query_jobac = client.query(queryac)
query_jobac.result()

dfar = pd.read_excel(file_path, sheet_name='Arxwp')
dfar.columns = ['Direction','Drug_Note','PRDNameNameExt','Core_Cateogry','BRAND_GENERIC','NDC','GPI','ARxWP_PDL','Med_D_PDL','HCSC_Exclusive','HCSC_Non_Exclusive',
              'HCSCFI','HCSC_OK','MN','MNFI','Prime_Exclusive','Prime_Non_Exclusive','PrimeFI','AL','CBC','Boeing','Cambia']
print(dfar.dtypes)
dfar = dfar[~dfar['Direction'].isin(['Add', 'Other', 'Held'])]
word_to_exclude = 'Hold'
dfar = dfar[dfar['Direction'].apply(lambda x: word_to_exclude.lower() not in x.lower())]
dfar = dfar[dfar['ARxWP_PDL'].notnull() | dfar['Med_D_PDL'].notnull() | dfar['HCSC_Exclusive'].notnull() | dfar['HCSC_Non_Exclusive'].notnull() | dfar['HCSCFI'].notnull() | dfar['HCSC_OK'].notnull() | dfar['MN'].notnull() | dfar['MNFI'].notnull() | dfar['Prime_Exclusive'].notnull() | dfar['Prime_Non_Exclusive'].notnull() | dfar['PrimeFI'].notnull() | dfar['AL'].notnull() | dfar['CBC'].notnull() | dfar['Boeing'].notnull() | dfar['Cambia'].notnull()]
dfar = dfar.astype(str)
dfar.replace('NaN', None, inplace=True)
dfar.replace('nan', None, inplace=True)


# Define the table name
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
        INSERT INTO `prod-edap-ws-ae.Fee_Schedule_QA.Arxwp_Price_Updates` (Rate_Effective_Date, NDC, Peff, PThru, PRD_Sts, PRD_Label_Desc, GPI_ID_Number, PRD_MultiSource, PRD_NameName_Ext, RAD_Route_of_Admin_Code, ARxWP_PDL, Med_D_PDL, HCSC_Exclusive, HCSC_Non_Exclusive, HCSCFI, HCSC_OK, MN, MNFI, Prime_Exclusive, Prime_Non_Exclusive, PrimeFI, AL, CBC, Boeing, Cambia, Load_date)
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
        Cast(ARxWP_PDL as FLOAT64) as ARxWP_PDL,
        Cast(Med_D_PDL as FLOAT64) as  Med_D_PDL,
        Cast(HCSC_Exclusive as FLOAT64) as  HCSC_Exclusive,
        Cast(HCSC_Non_Exclusive as FLOAT64) as  HCSC_Non_Exclusive,
        Cast(HCSCFI as FLOAT64) as  HCSCFI,
        Cast(HCSC_OK as FLOAT64) as  HCSC_OK,
        Cast(MN as FLOAT64) as  MN,
        Cast(MNFI as FLOAT64) as  MNFI,
        Cast(Prime_Exclusive as FLOAT64) as  Prime_Exclusive,
        Cast(Prime_Non_Exclusive as FLOAT64) as  Prime_Non_Exclusive,
        Cast(PrimeFI as FLOAT64) as  PrimeFI,
        Cast(AL as FLOAT64) as  AL,
        Cast(CBC as FLOAT64) as  CBC,
        Cast(Boeing as FLOAT64) as  Boeing,
        Cast(Cambia as FLOAT64) as  Cambia,
        Cast(Cast(current_date() as date) as STRING) as Load_Date
        FROM `prod-edap-c-internal.PRIMERX_LEGACY.PID_Product_ID` PID
        LEFT JOIN `prod-edap-c-internal.PRIMERX_LEGACY.PRD_Product` PRD	ON PID.PRD_Key = PRD.PRD_Key
        join `prod-edap-ws-ae.Fee_Schedule_QA.Price_Update_Arxwp_Temp`pu on PRD.PRD_Name_Name_Ext like concat(trim(pu.PRDNameNameExt),'%')
        where (PRD_Status = 'A' or (PRD_Status = 'I' and PRD.PRD_Termination_Date > DATE_TRUNC(DATE_ADD(CURRENT_DATE(), INTERVAL 1 MONTH), MONTH)))
"""

# Run the queryar and convert to a Pandas DataFrame
query_jobar = client.query(queryar)
query_jobar.result()

client.delete_table(table_ac)
client.delete_table(table_ar)

queryach = """SELECT * From `prod-edap-ws-ae.Fee_Schedule_QA.Accredo_Price_Updates`"""
resultach = client.query(queryach).to_dataframe()

queryarh = """SELECT * From `prod-edap-ws-ae.Fee_Schedule_QA.Arxwp_Price_Updates`"""
resultarh = client.query(queryarh).to_dataframe()

# Export to Excel
with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
        resultach.to_excel(writer, sheet_name='ACCREDO DATA', index=False)
        worksheet = writer.sheets['ACCREDO DATA']
        for i, col in enumerate(resultach.columns):
                column_len = max(resultach[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)

        resultarh.to_excel(writer, sheet_name='ALLIANCE DATA', index=False)
        worksheet = writer.sheets['ALLIANCE DATA']
        for i, col in enumerate(resultarh.columns):
                column_len = max(resultarh[col].astype(str).map(len).max(), len(col))
                worksheet.set_column(i, i, column_len + 2)

# Copy the file from output_path to output_path2
shutil.copy(output_path, output_path2)

input("Processing complete. Press any key to close...")