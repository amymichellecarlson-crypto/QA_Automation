import pandas as pd
import sys
import os
from tkinter import Tk, filedialog
from google.cloud import bigquery
from openpyxl import writer
from datetime import datetime
from datetime import date
from dateutil.relativedelta import relativedelta
from openpyxl.workbook import Workbook
import sys
import numpy as np

if not sys.warnoptions:
    import warnings
    warnings.simplefilter("ignore")

# Check if file paths are provided as command line arguments
if len(sys.argv) > 1:
    # Multiple files were dragged and dropped onto the exe, get the file paths
    file_paths = sys.argv[1:]
else:
    # No files were dragged and dropped, open a file dialog
    root = Tk()
    root.withdraw()  # Hide the main window
    file_paths = filedialog.askopenfilenames(title='Select files...')  # Note the 's' in 'askopenfilenames' for multiple files
    
# file_paths = [
                # r'J:\Department\Specialty Fee Schedules\Commercial\BCBS Alabama\BCBSAL_ACCREDO_FS_20240910.xlsx',
                # r'J:\Department\Specialty Fee Schedules\Commercial\BCBS Alabama\BCBSAL_FS_20240910.xlsx',
        # ]

# year = date.today().year
current_date = datetime.now()
next_month_date = current_date + relativedelta(months=1)
year = next_month_date.year
month = f"{next_month_date.month} - {next_month_date.strftime('%B')} Effective"
output_path = f"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\\Access Data\\QA Automation\\QA Reports\\{year}\\{month}"
pu_file_path = r'J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\\Access Data\\QA Automation\\Price_Updates.xlsx'
ld_file_path = r'J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\Specialty Automation Solution\\Package ID Grid\\Access Data\\QA Automation\\LDD_TRACKER.xlsx'

# Initialize the BigQuery client
client = bigquery.Client(project='prod-edap-ws-ae')

queryach = """
        with latest as (select NDC,Rate_Effective_Date
        ,Last_value(Accredo_PDL IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Accredo_PDL
        ,Last_value(Accredo_Med_D_PDL IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Accredo_Med_D_PDL
        ,Last_value(Cambia IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Cambia
        ,Last_value(FL IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as FL
        ,Last_value(HCSC_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSC_Exclusive
        ,Last_value(HCSC_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSC_Non_Exclusive
        ,Last_value(HCSC_OK IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSC_OK
        ,Last_value(MN IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as MN
        ,Last_value(MN_Medicaid IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as MN_Medicaid
        ,Last_value(NC_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as NC_Exclusive
        ,Last_value(NC_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as NC_Non_Exclusive
        ,Last_value(ND_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as ND_Exclusive
        ,Last_value(ND_Limited IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as ND_Limited
        ,Last_value(WY_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as WY_Exclusive
        ,Last_value(KS_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as KS_Exclusive
        ,Last_value(KS_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as KS_Non_Exclusive
        ,Last_value(NE_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as NE_Exclusive
        ,Last_value(NE_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as NE_Non_Exclusive
        ,Last_value(NE_ASO IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as NE_ASO
        ,Last_value(HZ_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HZ_Exclusive
        ,Last_value(Prime_Standard_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Prime_Standard_Exclusive
        ,Last_value(Prime_Standard_Open IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Prime_Standard_Open
        ,Last_value(AL_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as AL_Exclusive
        ,Last_value(AL_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as AL_Non_Exclusive
        ,Last_value(RI_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as RI_Exclusive
        ,Last_value(RI_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as RI_Non_Exclusive
        ,Last_value(CBC_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as CBC_Exclusive
        ,Last_value(CBC_Open IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as CBC_Open
        from `prod-edap-ws-ae.Fee_Schedule_QA.Accredo_Price_Updates`
        )
        select distinct a.*
        from latest a
        QUALIFY Max(Rate_Effective_Date) OVER (PARTITION BY NDC) = Rate_Effective_Date
"""
accredohx = client.query(queryach).to_dataframe()

queryarh = """
        with latest as (select NDC,Rate_Effective_Date
        ,Last_value(ARxWP_PDL IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as ARxWP_PDL
        ,Last_value(Med_D_PDL IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Med_D_PDL
        ,Last_value(HCSC_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSC_Exclusive
        ,Last_value(HCSC_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSC_Non_Exclusive
        ,Last_value(HCSCFI IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSCFI
        ,Last_value(HCSC_OK IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as HCSC_OK
        ,Last_value(MN IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as MN
        ,Last_value(MNFI IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as MNFI
        ,Last_value(Prime_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Prime_Exclusive
        ,Last_value(Prime_Non_Exclusive IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Prime_Non_Exclusive
        ,Last_value(PrimeFI IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as PrimeFI
        ,Last_value(AL IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as AL
        ,Last_value(CBC IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as CBC
        ,Last_value(Boeing IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Boeing
        ,Last_value(Cambia IGNORE NULLS) OVER( PARTITION BY NDC ORDER BY Rate_Effective_Date) as Cambia
        from `prod-edap-ws-ae.Fee_Schedule_QA.Arxwp_Price_Updates`
        )
        select distinct a.*
        from latest a
        QUALIFY Max(Rate_Effective_Date) OVER (PARTITION BY NDC) = Rate_Effective_Date
"""
arxwphx = client.query(queryarh).to_dataframe()

queryldd = """
        with ldd as (
                select NDC,'WSP' as Pharmacy_Name, Case When upper(Effective_Date) in ('ADDED IN 2022') Then cast('1900-01-01' as date) else cast(substr(Effective_Date,1,10) as date) end as Contract_Effective_Date
                ,Last_value(Rate IGNORE NULLS) OVER(PARTITION BY NDC, Pharmacy_Name ORDER BY Case When upper(Effective_Date) in ('ADDED IN 2022') Then cast('1900-01-01' as date) else cast(substr(Effective_Date,1,10) as date) end) as Contracted_Rate
                from `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Arxwp`
        union all 
                select NDC,Pharmacy_Name, Case When upper(Contract_Effective_Date) in ('TBD','NOT KNOWN') Then cast('1900-01-01' as date) else cast(substr(Contract_Effective_Date,1,10) as date) end as Contract_Effective_Date
                ,Last_value(Contracted_Rate IGNORE NULLS) OVER(PARTITION BY NDC, Pharmacy_Name ORDER BY Case When upper(Contract_Effective_Date) in ('TBD','NOT KNOWN') Then cast('1900-01-01' as date) else cast(substr(Contract_Effective_Date,1,10) as date) end) as Contracted_Rate
                from `prod-edap-ws-ae.Fee_Schedule_QA.LDD_Active_Agreements`
        )
        select distinct NDC, Pharmacy_Name, Contracted_Rate, Contract_Effective_Date
        from ldd
        QUALIFY Max(Contract_Effective_Date) OVER (PARTITION BY NDC,Pharmacy_Name) = Contract_Effective_Date
"""
ldrate = client.query(queryldd).to_dataframe()
ldrate['Contract_Effective_Date'] = pd.to_datetime(ldrate['Contract_Effective_Date'])

def Clean_columns(df):
        df['NDC'] = df['NDC'].astype(str)
        df['NDC'] = df['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
        df.columns = df.columns.str.replace(' ', '_').str.replace('#', '').str.replace('(', '').str.replace(')', '').str.replace('\\', '_').str.replace('/', '_').str.replace('-', '_').str.replace('?', '').str.replace('.', '').str.replace('&', 'and')
        return df

def Get_columns(file_name,sheet_name):
        file_namegc = file_name.replace(' ', '_')
        sheet_namegc = sheet_name.replace(' ', '_')
        if '_LD' in sheet_namegc:
                if 'CAMBIA' in sheet_namegc or 'CBC_LD_Med_D' in sheet_namegc:
                        columns = ['NDC','Drug_Name','Change_Flag','Change_Field_1','Change_Field_2']
                elif 'PRIME_CF_PDL' in sheet_namegc or 'MED_CF_PDL' in sheet_namegc:
                        columns = ['NDC','Drug_Brand_Name','Change_Flag','Change_Field_1','Change_Field_2']
                elif 'BCBSAL' in file_namegc:
                        columns = ['NDC','Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2']
                else:
                        columns = ['NDC','Brand_Name','Change_Flag','Change_Field_1','Change_Field_2']
                columnspu = ['']
        elif '_LD' not in sheet_namegc and 'Detail' not in sheet_namegc:
                if 'BCBSAL_ACCREDO_FS' in file_namegc and 'BCBSAL_ACCREDO_Medical' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Drug_Type_Brand_Generic','ROA','List','Accredo_Exclusive_Rate','Accredo_Non_Exclusive_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','AL_Exclusive', 'AL_Non_Exclusive']
                elif 'BCBSAL_ACCREDO_FS' in file_namegc and 'BCBSAL_ACCREDO_Pharmacy' in sheet_namegc:
                        columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','List','Accredo_Exclusive_Rate','Accredo_Non_Exclusive','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','AL_Exclusive', 'AL_Non_Exclusive','Accredo_PDL']
                elif 'BCBSAL_FS' in file_namegc and 'BCBSAL_Medical' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Drug_Type_Brand_Generic','ROA','List','Exclusive_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','AL']
                elif 'BCBSAL_FS' in file_namegc and 'BCBSAL_Pharmacy' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Drug_Type_Brand_Generic','ROA','List','Exclusive_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','AL']
                elif 'BCBSKS_Accredo_FS' in file_namegc and 'BCBSKS_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Accredo_Limited_Non_Exclusive_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','KS_Exclusive','KS_Non_Exclusive','Accredo_PDL']
                elif 'BCBSKS_Hemo_Network_FS' in file_namegc and 'BCBSKS_Hemo_Network':
                        columns = ['NDC','Brand_Name','Hemo_Network_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Accredo_Limited_Non_Exclusive_Rate']
                elif 'BCBSMN_Accredo_FS' in file_namegc and 'BCBSMN_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Rate','Accredo_Medicaid_Rate_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','MN','MN_Medicaid','Accredo_PDL']
                elif 'BCBSMN_Carveout_Accredo_FS' in file_namegc and 'BCBSMN_Carveout_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Prime_Standard_Exclusive','Accredo_PDL']
                elif 'BCBSNC_Accredo_FS' in file_namegc and 'BCBSNC_Accredo' in sheet_namegc:
                        columns = ['Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Accredo_Non_Exclusive_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','NC_Exclusive','NC_Non_Exclusive','Accredo_PDL']
                elif 'BCBSND_Accredo_FS' in file_namegc and 'BCBSND_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Accredo_Limited_Non_Exclusive_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','ND_Exclusive','ND_Limited','Accredo_PDL']
                elif 'BCBSND_FS' in file_namegc and 'BCBSND' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Exclusive_Rate','Non_Exclusive_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Prime_Exclusive','Prime_Non_Exclusive']
                elif 'BCBSNE_Accredo_FS' in file_namegc and 'BCBSNE_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Accredo_Limited_Non_Exclusive_Rate','ASO_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','NE_Exclusive','NE_Non_Exclusive','NE_ASO','Accredo_PDL']
                elif 'BCBSNE_FS' in file_namegc and 'BCBSNE' in sheet_namegc:
                        columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Exclusive_Rate','Non_Exclusive_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Prime_Exclusive','Prime_Non_Exclusive']
                elif 'BCBSRI_ACCREDO_FS' in file_namegc and 'BCBSRI_ACCREDO' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','Accredo_Exclusive_Rate','Accredo_Non_Exclusive','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','RI_Exclusive', 'RI_Non_Exclusive','Accredo_PDL']
                elif 'BCBSRI_ACCREDO_FS' in file_namegc and 'BCBSRI_CNE' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['']
                elif 'BCBSRI_ACCREDO_FS' in file_namegc and 'BCBSRI_Lifespan' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['']
                elif 'BCBSWY_Accredo_FS' in file_namegc and 'BCBSWY_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','WY_Exclusive','Accredo_PDL']
                elif 'BOEING_FS' in file_namegc and 'BOEING' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Discount_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Boeing']
                elif 'CAMBIA_FS' in file_namegc and 'CAMBIA' in sheet_namegc and '_Accredo' not in sheet_namegc:
                        columns = ['Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','Discount_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Cambia']
                elif 'CAMBIA_FS' in file_namegc and 'CAMBIA_Accredo' in sheet_namegc:
                        columns = ['Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','Accredo_Discount_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Cambia']
                elif 'CAPITALBC_Accredo_FS' in file_namegc and 'CAPITALBC_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Open_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','CBC_Exclusive','CBC_Open','Accredo_PDL']
                elif 'CAPITALBC_Accredo_FS' in file_namegc and 'CAPITALBC_Weis' in sheet_namegc:
                        columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Exclusive_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['']
                elif 'CBC_Med_D_FS' in file_namegc and 'CBC_Med_D' in sheet_namegc:
                        columns = ['Core_Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','Discount_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','CBC']
                elif 'FL_Blue_Accredo_FS' in file_namegc and 'FL_Blue_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','FL','Accredo_PDL']
                elif 'FL_Blue_Accredo_Hemo_FS' in file_namegc and 'FL_Blue_Accredo_Hemo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','FL','Accredo_PDL']
                elif 'HCSC_Accredo_FS' in file_namegc and 'HCSC_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Accredo_Open_Rate','OK_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','HCSC_Exclusive','HCSC_Non_Exclusive','HCSC_OK','Accredo_PDL']
                elif 'HCSC_FS' in file_namegc and 'HCSC' in sheet_namegc:
                        columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Exclusive_Rate','Non_Exclusive_Rate','OK_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','HCSC_Exclusive','HCSC_Non_Exclusive','HCSC_OK']
                elif 'Horizon_Accredo_FS' in file_namegc and 'Horizon_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Accredo_Exclusive_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','HZ_Exclusive','Accredo_PDL']
                elif 'PRIME_Central_Fill_Accredo_FS' in file_namegc and 'PRIME_CF_Accredo' in sheet_namegc:
                        columns = ['Core_Category','Drug_Brand_Name','GPI','NDC','Brand_Generic','ROA','Commercial_PDL_Rate','Medicaid_OK_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Accredo_PDL','Accredo_Med_D_PDL']
                elif 'PRIME_COMM_CF_PDL_FS' in file_namegc and 'PRIME_CF_PDL' in sheet_namegc:
                        columns = ['Core_Category','GPI','Drug_Brand_Name','NDC','PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','ARxWP_PDL']
                elif 'Prime_Med_D_Accredo_FS' in file_namegc and 'PRIMESTD_Med_D_Accredo' in sheet_namegc:
                        columns = ['Core_Category','Drug_Brand_Name','NDC','Med_D_Accredo_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Accredo_Med_D_PDL']
                elif 'Prime_MED_D_CF_PDL_FS' in file_namegc and 'MED_CF_PDL' in sheet_namegc:
                        columns = ['Core_Category','GPI','Drug_Brand_Name','NDC','Med_D_CF_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Med_D_PDL']
                elif 'Prime_Standard_Accredo_FS' in file_namegc and 'Prime_Standard_Accredo' in sheet_namegc:
                        columns = ['Core_Category','GPI_Number','Brand_Name','NDC','Accredo_Exclusive_Rate','Accredo_Open_Rate','Accredo_PDL_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Prime_Standard_Exclusive','Prime_Standard_Open','Accredo_PDL']
                elif 'Prime_Specialty_FS' in file_namegc and 'PRIMESTD' in sheet_namegc:
                        columns = ['Core_Category','GPI','Brand_Name','NDC','Exclusive_Rate','Non_Exclusive_Rate','Non_ASO_and_Med_Billing_Price_Rate','Change_Flag','Change_Field_1','Change_Field_2']
                        columnspu = ['NDC','Prime_Exclusive','Prime_Non_Exclusive','PrimeFI']
        return columns,columnspu

def Get_LD_columns(file_name,sheet_name):
        file_namegc = file_name.replace(' ', '_')
        sheet_namegc = sheet_name.replace(' ', '_')
        if 'BCBSAL_ACCREDO_FS' in file_namegc and 'BCBSAL_ACCREDO_LD' in sheet_namegc:
                columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','List','Exclusive_Rate','Pharmacy_Name']
        elif 'BCBSAL_FS' in file_namegc and 'BCBSAL_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Drug_Type_Brand_Generic','ROA','List','Exclusive_Rate','Limited_Distribution_Pharmacy']
        elif 'BCBSKS_Accredo_FS' in file_namegc and 'BCBSKS_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'BCBSMN_Accredo_FS' in file_namegc and 'BCBSMN_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'BCBSMN_Carveout_Accredo_FS' in file_namegc and 'BCBSMN_Carveout_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'BCBSNE_Accredo_FS' in file_namegc and 'BCBSNE_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'BCBSNC_Accredo_FS' in file_namegc and 'BCBSNC_Accredo_LD' in sheet_namegc:
                columns = ['Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Discount_Rate','Dispensing_Pharmacy']
        elif 'BCBSND_Accredo_FS' in file_namegc and 'BCBSND_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','LD_Rate','Dispensing_Pharmacy']
        elif 'BCBSRI_ACCREDO_FS' in file_namegc and 'BCBSRI_ACCREDO_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','Discount_Rate','Pharmacy_Name']
        elif 'BCBSWY_Accredo_FS' in file_namegc and 'BCBSWY_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'BOEING_FS' in file_namegc and 'BOEING_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'CAMBIA_FS' in file_namegc and 'CAMBIA_LD' in sheet_namegc:
                columns = ['Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','Discount_Rate','Pharmacy_Name']
        elif 'CAMBIA_FS' in file_namegc and 'CAMBIA_Accredo_LD' in sheet_namegc:
                columns = ['Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','Discount_Rate','Pharmacy_Name']
        elif 'CAMBIA_FS' in file_namegc and 'CAMBIA_ID_LD' in sheet_namegc:
                columns = ['Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','Discount_Rate','Pharmacy_Name']
        elif 'CAPITALBC_Accredo_FS' in file_namegc and 'CAPITALBC_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LDD_Rate','Pharmacy_Name']
        elif 'FL_Blue_Accredo_FS' in file_namegc and 'FL_Blue_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'HCSC_Accredo_FS' in file_namegc and 'HCSC_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'HCSC_FS' in file_namegc and 'HCSC_LD' in sheet_namegc:
                columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Exclusive_Rate','Pharmacy_Name']
        elif 'Horizon_Accredo_FS' in file_namegc and 'Horizon_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','Discount_Rate','Pharmacy']
        elif 'PRIME_Central_Fill_Accredo_FS' in file_namegc and 'PRIME_CF_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Generic_Name','NDC','Brand_Name','Brand_Generic','ROA','LD_Rate','Dispensing_Pharmacy']
        elif 'Prime_Standard_Accredo_FS' in file_namegc and 'PRIME_CF_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','GPI_Number','Brand_Name','NDC','LD_Rate','Dispensing_Pharmacy']
        elif 'Prime_Specialty_FS' in file_namegc and 'PRIMESTD_LD' in sheet_namegc:
                columns = ['Core_Category','GPI','Brand_Name','NDC','Exclusive_Rate','Pharmacy_Name_Network_Name']
        elif 'CBC_Med_D_FS' in file_namegc and 'CBC_LD_Med_D' in sheet_namegc:
                columns = ['Core_Category','GPI','Label_Name','NDC','Drug_Name','Brand_Generic','ROA','LD_Rate','Pharmacy_Name']
        elif 'Prime_Med_D_Accredo_FS' in file_namegc and 'PRIMESTD_Med_D_Accredo_LD' in sheet_namegc:
                columns = ['Core_Category','Brand_Name','NDC','Rate','Pharmacy_Name']
        return columns

def LD_check(df,dfld):
        ldcheck = df.merge(dfld, on="NDC")
        ldcheck.columns = ldcheck.columns.str.replace('_x', '').str.replace('_y', '_ld')
        if 'List' not in ldcheck.columns:
                if 'Brand_Name' in ldcheck.columns and 'Brand_Name_ld' in ldcheck.columns:
                        columns = ['NDC','Brand_Name','Change_Flag','Change_Field_1','Change_Field_2','Brand_Name_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Brand_Name' in ldcheck.columns and 'Drug_Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Brand_Name','Change_Flag','Change_Field_1','Change_Field_2','Drug_Brand_Name','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Brand_Name' in ldcheck.columns and 'Drug_Name' in ldcheck.columns:
                        columns = ['NDC','Brand_Name','Change_Flag','Change_Field_1','Change_Field_2','Drug_Name','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Brand_Name' in ldcheck.columns and 'Drug_Brand_Name_ld' in ldcheck.columns:
                        columns = ['NDC','Drug_Brand_Name','Change_Flag','Change_Field_1','Change_Field_2','Drug_Brand_Name_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Brand_Name' in ldcheck.columns and 'Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Brand_Name','Change_Flag','Change_Field_1','Change_Field_2','Brand_Name','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Brand_Name' in ldcheck.columns and 'Drug_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Brand_Name','Change_Flag','Change_Field_1','Change_Field_2','Drug_Name','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Name' in ldcheck.columns and 'Drug_Name_ld' in ldcheck.columns:
                        columns = ['NDC','Drug_Name','Change_Flag','Change_Field_1','Change_Field_2','Drug_Name_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Name' in ldcheck.columns and 'Drug_Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Name','Change_Flag','Change_Field_1','Change_Field_2','Drug_Brand_Name','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Name' in ldcheck.columns and 'Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Name','Change_Flag','Change_Field_1','Change_Field_2','Brand_Name','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
        elif 'List' in ldcheck.columns:
                if 'Brand_Name' in ldcheck.columns and 'Brand_Name_ld' in ldcheck.columns:
                        columns = ['NDC','Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Brand_Name_ld','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Brand_Name' in ldcheck.columns and 'Drug_Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Drug_Brand_Name','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Brand_Name' in ldcheck.columns and 'Drug_Name' in ldcheck.columns:
                        columns = ['NDC','Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Drug_Name','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Brand_Name' in ldcheck.columns and 'Drug_Brand_Name_ld' in ldcheck.columns:
                        columns = ['NDC','Drug_Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Drug_Brand_Name_ld','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Brand_Name' in ldcheck.columns and 'Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Brand_Name','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Brand_Name' in ldcheck.columns and 'Drug_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Brand_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Drug_Name','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Name' in ldcheck.columns and 'Drug_Name_ld' in ldcheck.columns:
                        columns = ['NDC','Drug_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Drug_Name_ld','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Name' in ldcheck.columns and 'Drug_Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Drug_Brand_Name','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
                elif 'Drug_Name' in ldcheck.columns and 'Brand_Name' in ldcheck.columns:
                        columns = ['NDC','Drug_Name','List','Change_Flag','Change_Field_1','Change_Field_2','Brand_Name','List_ld','Change_Flag_ld','Change_Field_1_ld','Change_Field_2_ld']
        ldcheck = ldcheck[columns]
        return ldcheck

def rate_check(df,dfpu):
        # drops last three columns
        df = df.iloc[:, :-3]
        # identify rate columns for comparison
        rate_columns = [col for col in df.columns if 'Rate' in col or 'Non_Exclusive' in col]
        # rate columns to compare to
        rate_columnspu = [col for col in dfpu.columns if 'NDC' not in col]
        # formats rate columns in dfpu for easy comparison
        for col in dfpu.columns[1:]:
                if dfpu[col].dtype != 'object':
                        dfpu.loc[:, col] = dfpu.loc[:, col].astype(float) * 100
                        dfpu.loc[:, col] = dfpu.loc[:, col].map('{:.2f}%'.format)
                else:
                        pass

        non_rate_columns = [col for col in df.columns if col not in rate_columns]
                
        ratecheck = df.merge(dfpu, on="NDC")
        fsrate1 = rate_columns[0]
        purate1 = rate_columnspu[0]
        ratecheck['Rate_Check1'] = ratecheck[fsrate1] == ratecheck[purate1]
        rate_order = [fsrate1, purate1, 'Rate_Check1']
        if len(rate_columns) > 1:
                fsrate2 = rate_columns[1]
                purate2 = rate_columnspu[1]
                ratecheck['Rate_Check2'] = ratecheck[fsrate2] == ratecheck[purate2]
                rate_order = [fsrate1, purate1, 'Rate_Check1', fsrate2, purate2, 'Rate_Check2']
        if len(rate_columns) > 2:
                fsrate3 = rate_columns[2]
                purate3 = rate_columnspu[2]
                ratecheck['Rate_Check3'] = ratecheck[fsrate3] == ratecheck[purate3]
                rate_order = [fsrate1, purate1, 'Rate_Check1', fsrate2, purate2, 'Rate_Check2', fsrate3, purate3, 'Rate_Check3']
        if len(rate_columns) > 3:
                fsrate4 = rate_columns[3]
                purate4 = rate_columnspu[3]
                ratecheck['Rate_Check4'] = ratecheck[fsrate4] == ratecheck[purate4]
                rate_order = [fsrate1, purate1, 'Rate_Check1', fsrate2, purate2, 'Rate_Check2', fsrate3, purate3, 'Rate_Check3',fsrate4, purate4, 'Rate_Check4']
        
        column_order = non_rate_columns + rate_order

        ratecheck = ratecheck[column_order]
        return ratecheck

def ld_rate_check(dfldr,ldrate):
        # Find the column that contains 'Pharmacy' in its name
        pharmacy_col = [col for col in dfldr.columns if 'Pharmacy' in col or 'Available_At' in col][0]
        # Replace the values in the identified column with the substring after the last hyphen
        dfldr[pharmacy_col] = dfldr[pharmacy_col].apply(lambda x: x.split(' - ')[-1])
        # identify rate columns for comparison
        rate_columns = [col for col in dfldr.columns if 'Rate' in col]
        # rate columns to compare to
        rate_columnsld = [col for col in ldrate.columns if 'Rate' in col]
        # formats rate columns in ldrate for easy comparison
        for col in ldrate.columns[1:]:
                if ldrate[col].dtype != 'object' and ldrate[col].dtype != 'datetime64[ns]':
                        ldrate.loc[:, col] = ldrate.loc[:, col].astype(float) * 100
                        ldrate.loc[:, col] = ldrate.loc[:, col].map('{:.2f}%'.format)
                else:
                        pass

        non_rate_columns = [col for col in dfldr.columns if col not in rate_columns]
        date_column = [col for col in ldrate.columns if 'Date' in col]
                
        ratecheck = dfldr.merge(ldrate, left_on=['NDC', pharmacy_col], right_on=['NDC', 'Pharmacy_Name'])
        fsrate1 = rate_columns[0]
        ldrate1 = rate_columnsld[0]
        ratecheck['Rate_Check1'] = ratecheck[fsrate1] == ratecheck[ldrate1]
        rate_order = [fsrate1, ldrate1, 'Rate_Check1']
        if len(rate_columns) > 1:
                fsrate2 = rate_columns[1]
                ldrate2 = rate_columnsld[1]
                ratecheck['Rate_Check2'] = ratecheck[fsrate2] == ratecheck[ldrate2]
                rate_order = [fsrate1, ldrate1, 'Rate_Check1', fsrate2, ldrate2, 'Rate_Check2']
        
        column_order = non_rate_columns + rate_order + date_column

        ratecheck = ratecheck[column_order]
        return ratecheck

for file_path in file_paths:
        file_base_name = os.path.basename(file_path).split('.')[0]
        file_name = file_base_name[:-9]
        output_file_path = f"{output_path}\\{file_name}_QAcheckHistorical.xlsx"

        xls = pd.ExcelFile(file_path) 
        ld_sheets = [sheet_name for sheet_name in xls.sheet_names if "detail" not in sheet_name.lower() and "_ld" in sheet_name.lower()]
        nonld_sheets = [sheet_name for sheet_name in xls.sheet_names if "detail" not in sheet_name.lower() and "_ld" not in sheet_name.lower()]
        wb = Workbook()

        for sheet_name in ld_sheets: 
                dfld = xls.parse(sheet_name)
                dfld = Clean_columns(dfld)
                dfldr = Clean_columns(dfld)
                columns_result, _ = Get_columns(file_name, sheet_name)
                if "CAMBIA_Accredo" in sheet_name:
                        dflda = dfld[columns_result]
                else :
                        dfld = dfld[columns_result]
                
                ldcolumns = Get_LD_columns(file_name, sheet_name)
                dfldr = dfldr[ldcolumns]
                # LD Rate check
                if 'dfldr' in locals() or 'dfldr' in globals():
                        ldratecheck = ld_rate_check(dfldr,ldrate)
                        ldratecheck = ldratecheck.astype(str)
                        ldratecheck.replace('NaN', '', inplace=True)
                        ldratecheck.replace('nan', '', inplace=True)

                        # Export to Excel
                        ws = wb.create_sheet(f"LD_RateQA_{sheet_name[:21]}")
                        if 'Sheet' in wb.sheetnames:
                                wb.remove(wb['Sheet'])
                        r = 1  # start at first row
                        c = 1  # column 'A'
                        headers = ldratecheck.columns.tolist()
                        for header in headers:
                                ws.cell(row=r, column=c).value = header
                                c += 1
                        for l in ldratecheck.values.tolist():
                                r += 1
                                c = 1
                                for item in l:
                                        ws.cell(row=r, column=c).value = item
                                        c += 1 
                        for i, col in enumerate(ldratecheck.columns):
                                column_len = max(ldratecheck[col].astype(str).map(len).max(), len(col))
                                ws.column_dimensions[chr(65 + i)].width = column_len + 2
                else:
                        pass
        
        for sheet_name in nonld_sheets: 
                df = xls.parse(sheet_name)
                df = Clean_columns(df)
                columns_result, _ = Get_columns(file_name, sheet_name)
                
                if "CAMBIA_Accredo" in sheet_name:
                        dfa = df[columns_result]
                        if 'dflda' in locals() or 'dflda' in globals():
                                # LD check
                                ldcheck = LD_check(dfa,dflda)
                                ldcheck = ldcheck.astype(str)                
                                ldcheck.replace('NaN', '', inplace=True)
                                ldcheck.replace('nan', '', inplace=True)

                                # Export to Excel
                                ws = wb.create_sheet(f"LD Check_{sheet_name[:22]}")
                                if 'Sheet' in wb.sheetnames:
                                        wb.remove(wb['Sheet'])
                                r = 1  # start at first row
                                c = 1  # column 'A'
                                headers = ldcheck.columns.tolist()
                                for header in headers:
                                        ws.cell(row=r, column=c).value = header
                                        c += 1
                                for l in ldcheck.values.tolist():
                                        r += 1
                                        c = 1
                                        for item in l:
                                                ws.cell(row=r, column=c).value = item
                                                c += 1 
                                for i, col in enumerate(ldcheck.columns):
                                        column_len = max(ldcheck[col].astype(str).map(len).max(), len(col))
                                        ws.column_dimensions[chr(65 + i)].width = column_len + 2
                                else:
                                        pass

                if "CAMBIA_Accredo" not in sheet_name:
                        df = df[columns_result]

                        if 'dfld' in locals() or 'dfld' in globals():
                                # LD check
                                ldcheck = LD_check(df,dfld)
                                ldcheck = ldcheck.astype(str)                
                                ldcheck.replace('NaN', '', inplace=True)
                                ldcheck.replace('nan', '', inplace=True)
                
                                # Export to Excel
                                ws = wb.create_sheet(f"LD Check_{sheet_name[:22]}")
                                if 'Sheet' in wb.sheetnames:
                                        wb.remove(wb['Sheet'])
                                r = 1  # start at first row
                                c = 1  # column 'A'
                                headers = ldcheck.columns.tolist()
                                for header in headers:
                                        ws.cell(row=r, column=c).value = header
                                        c += 1
                                for l in ldcheck.values.tolist():
                                        r += 1
                                        c = 1
                                        for item in l:
                                                ws.cell(row=r, column=c).value = item
                                                c += 1 
                                for i, col in enumerate(ldcheck.columns):
                                        column_len = max(ldcheck[col].astype(str).map(len).max(), len(col))
                                        ws.column_dimensions[chr(65 + i)].width = column_len + 2
                                else:
                                        pass

                # Rate check
                if 'dfa' in locals() or 'dfa' in globals():
                        df = dfa
                columns_result, columnspu_result = Get_columns(file_name, sheet_name)
                if "bcbsks_hemo" in sheet_name.lower():
                        root = Tk()
                        root.withdraw()  # Hide the main window
                        ksfile_path = filedialog.askopenfilename(initialdir="J:\\Department\\Specialty Fee Schedules\\Commercial\\BCBS Kansas", title="Select a file")
                        dfpu = pd.ExcelFile(ksfile_path) 
                        dfpu = dfpu.parse('BCBSKS_Accredo')
                        dfpu = Clean_columns(dfpu)
                        dfpu = dfpu[columnspu_result]
                elif "accredo" in sheet_name.lower() and 'Weis' not in sheet_name and 'BCBSRI_CNE' not in sheet_name and 'BCBSRI_Lifespan' not in sheet_name:
                        dfpu = accredohx[columnspu_result]
                elif "accredo" not in sheet_name.lower() and 'Weis' not in sheet_name and 'BCBSRI_CNE' not in sheet_name and 'BCBSRI_Lifespan' not in sheet_name:
                        dfpu = arxwphx[columnspu_result]
                else:
                        pass

                if 'Weis' not in sheet_name and 'BCBSRI_CNE' not in sheet_name and 'BCBSRI_Lifespan' not in sheet_name:
                        ratecheck = rate_check(df,dfpu)
                        ratecheck = ratecheck.astype(str)
                        ratecheck.replace('NaN', '', inplace=True)
                        ratecheck.replace('nan', '', inplace=True)

                        # Export to Excel
                        ws = wb.create_sheet(f"RateQA_{sheet_name[:24]}")
                        if 'Sheet' in wb.sheetnames:
                                wb.remove(wb['Sheet'])
                        r = 1  # start at first row
                        c = 1  # column 'A'
                        headers = ratecheck.columns.tolist()
                        for header in headers:
                                ws.cell(row=r, column=c).value = header
                                c += 1
                        for l in ratecheck.values.tolist():
                                r += 1
                                c = 1
                                for item in l:
                                        ws.cell(row=r, column=c).value = item
                                        c += 1 
                        for i, col in enumerate(ratecheck.columns):
                                column_len = max(ratecheck[col].astype(str).map(len).max(), len(col))
                                ws.column_dimensions[chr(65 + i)].width = column_len + 2
                else:
                        pass
        # Save the updated workbook
        wb.save(output_file_path)