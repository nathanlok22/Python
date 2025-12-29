# -*- coding: utf-8 -*-
r"""
Created: May-2024
Purpose: Read in latest transaction excel files and check Group, LRP and GSIPP %s 
Input: extract of transactions
Output: records with an issue with GSIPP, Group, or LRP discount, including required laoding/discount and new total payable

To use:
    Save the latest extract into: TAS - TAS\Actuarial\Pricing\Book_Rates\2024\Optimus\July\03_Rates_Testing\Monitoring
    Move prior extract into "archive" directory if not needed
    Update the "path" string in the code below to reference your user name (FIND "stephanie.magnuson" REPLACE "yourfirstname.yourlastname")
    Run this script
    Results will be stored in clipboard
    Paste results into an Excel file for further analysis (ex. cross reference with existing known records) or distribution for remediation

"""
#%% Environment Set Up 
import pandas as pd
import numpy as np
import os
from pathlib import Path

#path = r'C:\Users\manish.paida\Avant Insurance\TAS - TAS\Actuarial\Pricing\Book_Rates\2024\Optimus\July\03_Rates_Testing\Monitoring'
path = r'C:\Users\nathan.lok\Avant Insurance\TAS - TAS\Actuarial\Pricing\Book_Rates\2026\Optimus\Jan\02_Rates_Testing\Monitoring'
#path = r'C:\Users\Size.Liu\Avant Insurance\TAS - Pricing\Book_Rates\2025\Optimus\Jan\02_Rates_Testing\Monitoring'
print(os.path.exists(path))
os.chdir(path)
#cwd = os.getcwd() 
#files = os.listdir(cwd)  # Get all the files in that directory
#print("Files in %r: %s" % (cwd, files))

#%% Functions
def zero_division(x,y):
    return y and round(x/y, 4) or 0

def classify_issue(row):
    
    if row['GSIPP_Actual'] == 0 and row['GSIPP_Expected'] < 0 and row['GSIPP_Allowed'] == 0:
        val = 'Member opted into both GSIPP and group'
      
    elif (row['GSIPP_Actual'] > row['GSIPP_Expected'] or row['GSIPP_Actual'] < row['GSIPP_Expected'] ) and row['PrimarySpecialisation'] in ['SpecNoGSIPP']  :
        val = 'GSIPP Not Matching, Referral Specialisation'   
    elif row['GSIPP_Actual'] > row['GSIPP_Expected'] or row['GSIPP_Actual'] < row['GSIPP_Expected']:
          val = 'GSIPP Not Matching'
          
    elif row['Group_Actual'] == 2*row['Group_Discount_Expected'] and row['Group_Discount_Expected']!=0:
          val = 'Group Discount Not Matching, Doubling'        
    elif row['Group_Actual'] > row['Group_Discount_Expected'] or row['Group_Actual'] < row['Group_Discount_Expected']:
          val = 'Group Discount Not Matching'
           
    elif pd.isna(row['TenureDate']):
        val = 'Missing Tenure Date'   
    elif (row['LRP_Actual']==2*row['LRP_Expected'] and row['LRP_Expected']!=0):
        val = 'LRP Not Matching, Doubling'
    elif (row['LRP_Actual']==3*row['LRP_Expected'] and row['LRP_Expected']!=0):
        val = 'LRP Not Matching, Tripling'
    elif (row['LRP_Actual']==0 and row['LRP_Expected']!=0):
        val = 'LRP Not Matching, 0%'
    elif row['LRP_Actual'] > row['LRP_Expected'] or row['LRP_Actual'] < row['LRP_Expected']:
        val = 'LRP Not Matching, Other'  
    else:
        val = 'n/a'
    return val


#v2 changed logic to rely on the implied manual adjustment to indicate charge direction
def classify_impact(row):
    if row['Estimated_Adjustment'] > 0:
        val = 'Under charge'
    elif row['Estimated_Adjustment'] < 0:
         val = 'Over charge' 
    else:
        val = 'n/a'
    return val


def est_adj(row):
    return round(-1 + (((1+row['GSIPP_Expected'])*(1+row['Group_Discount_Expected'])*(1+row['LRP_Expected']))
                         /((1+row['GSIPP_Actual'])*(1+row['Group_Actual'])*(1+row['LRP_Actual']))), 4)
 
def reprice(row):
    return round(row['Total_Including_GST']*(1 + row['Estimated_Adjustment']) - row['Estimated_Adjustment']*row['Membership_Subscription']*(1 + row['Stamp_Duty'])-row['Estimated_Adjustment']*row['Indemnity_Optional_Cover']*(1 + row['Stamp_Duty'])*(1 + row['GST']), 2)


#%% Mappings

xls = pd.ExcelFile(r'Mappings.xlsx')
df_GSIPP = pd.read_excel(xls, 'GSIPP', keep_default_na=False)
df_LRP = pd.read_excel(xls, 'LRP', keep_default_na=False)
df_CTT = pd.read_excel(xls, 'CTT', keep_default_na=False)
df_Tax = pd.read_excel(xls, 'Taxes', keep_default_na=False)

#%% latest extract

files = Path(path + r'\extracts').glob('*.xlsx')  
dfs = list()
for f in files:
    data = pd.read_excel(f, thousands=',', na_values=['0001-01-01']) # na_values=['0001-01-01'], converters= {'MembershipOutputTenureDate': pd.to_datetime}
    data['SourceFile'] = f.stem # .stem is method for pathlib objects to get the filename w/o the extension
    dfs.append(data)

df = pd.concat(dfs, ignore_index=True)


#%% create trimmed dataset
final_columns = ['SourceFile'
                
                ,'UCID'
                ,'MemberID'
                ,'CustomerStatus'
                ,'Career_Segment'
                
                ,'OrganisationName'
                ,'OrganisationDesc'
                
                ,'MembershipOutputTenureDate'
                
                ,'GSIPPSuspend'
                ,'GSIPP_Type'
                
                ,'PolicyNumber'
                ,'PolicyStatus'
                ,'PIRO'
                ,'ROCS'
                
                ,'PolicyEffectiveDate'
                ,'PrimarySpecialisation'
                ,'PrimarySpecialisationState'
                
                ,'TransactionEffectiveDate'
                ,'Transaction_Type'
                ,'TransactionStatus'
                
                ,'Indemnity_Base_Premium'
                ,'Indemnity_PIRO_Premium'
                ,'Indemnity_Loading'
                ,'Indemnity_Discount'
                ,'Indemnity_Risk_Surcharge'
                ,'Indemnity_GSIPP'
                ,'Indemnity_Run_Off_Loading'
                ,'Indemnity_Retro_Loading'
                ,'Indemnity_Group_Discount'
                ,'Indemnity_LRP'
                
                ,'Indemnity_Optional_Cover'

                ,'Total_Including_GST'
                ,'Membership_Subscription'
                
                ,'MI_RAMID_DISCOUNTPERCENTAGE'	
                ,'MI_RAMIL_LOADINGPERCENTAGE'
                ,'MI_AMID_DISCOUNTPERCENTAGE'
                ,'MI_AMIL_LOADINGPERCENTAGE'

                ]

df = df[final_columns]

#Delete if don't meet criteria: 
hold = len(df.index)  
df.drop(df[df['CustomerStatus'] == 'TST'].index, inplace = True)
df.drop(df[ df['PolicyStatus'].isin(['Expired'])].index, inplace = True) 
df.drop(df[ ~df['Career_Segment'].isin(['Mature', 'Practitioner', 'DIT'])].index, inplace = True) 

print('Dropped records: ' + (str( hold - len(df.index))))

#%% for type recon with dates
df.dtypes

#ensure date fields are datetime for .dt access
for col in ['MembershipOutputTenureDate', 'PolicyEffectiveDate', 'TransactionEffectiveDate']:
    df[col] = pd.to_datetime(df[col], errors='coerce')

#set nan dates to 1900
#df['MembershipOutputTenureDate'].fillna('1900-01-01')
#df['PolicyEffectiveDate'].fillna('1900-01-01')


#%% Add helper fields (1 of 2)
df['TenureDate'] = df['MembershipOutputTenureDate']

#df['TenureYears'] = np.floor((df['PolicyEffectiveDate']-df['TenureDate']).dt.days/365.25)
df['TenureYears'] = (
    df['PolicyEffectiveDate'].dt.year - df['TenureDate'].dt.year -
    np.where(
        (df['PolicyEffectiveDate'].dt.month < df['TenureDate'].dt.month) | 
        ((df['PolicyEffectiveDate'].dt.month == df['TenureDate'].dt.month) & 
         (df['PolicyEffectiveDate'].dt.day < df['TenureDate'].dt.day)), 
        1,  # Subtract 1 year if the anniversary has NOT yet occurred in the policy year
        0   # Do not subtract if the anniversary has passed or is today
    )
)


df['TenureYears'] = df.TenureYears.clip(upper=16)
df.GSIPPSuspend.replace(('Y', 'N'), (0, 1), inplace=True) #backwards from normal logic for multaplicative maths

SpecNoGSIPP = ['CAREER/HOSPITAL MEDICAL OFFICER','SURGICAL ASSISTANT','SURGEON GENERAL INCLUDING BARIATRIC','SURGEON ORTHOPAEDIC INCLUDING SPINAL','SURGEON NEUROSURGERY','COSMETIC PRACTICE']
df['GSIPP_Referral_Specialisation'] = df['PrimarySpecialisation'].isin(SpecNoGSIPP) 
df['GSIPP_Referral_Specialisation'] = df.GSIPP_Referral_Specialisation.replace({True: 0, False: 1}) #True should be false, where we want 0

df['MI_RAMID_DISCOUNTPERCENTAGE'] = -df['MI_RAMID_DISCOUNTPERCENTAGE'].fillna(0)/100
df['MI_RAMIL_LOADINGPERCENTAGE'] = df['MI_RAMIL_LOADINGPERCENTAGE'].fillna(0)/100
df['MI_AMID_DISCOUNTPERCENTAGE'] = -df['MI_AMID_DISCOUNTPERCENTAGE'].fillna(0)/100
df['MI_AMIL_LOADINGPERCENTAGE'] = df['MI_AMIL_LOADINGPERCENTAGE'].fillna(0)/100
df['Manual_Adjustment_Applied'] = -1 + (1+df['MI_RAMID_DISCOUNTPERCENTAGE']) *(1+df['MI_RAMIL_LOADINGPERCENTAGE']) *(1+df['MI_AMID_DISCOUNTPERCENTAGE']) *(1+df['MI_AMIL_LOADINGPERCENTAGE'])


#%% merge in extra data
df['OrganisationName'] = df['OrganisationName'].astype('str')
df = pd.merge(df, df_CTT, how='left', left_on = ['OrganisationName'], right_on = ['Group_Code'] )
df = pd.merge(df, df_GSIPP, how='left', left_on = ['GSIPP_Type'], right_on = ['Type'] )
df = pd.merge(df, df_LRP, how='left', left_on = ['TenureYears'], right_on = ['Tenure_Years'] )
df = pd.merge(df, df_Tax, how='left', left_on = ['PrimarySpecialisationState'], right_on = ['State'] )

#%% Add helper fields (2 of 2)
#If no match found in CTT (because not in group) set to default.  "Yes" = 1 to indicate that the discount is allowed.
df['GSIPP_Allowed'] = df['GSIPP_Allowed'].fillna(1)
df['LRP_Allowed'] = df['LRP_Allowed'].fillna(1)
df['GSIPP_Expected'] = df['GSIPP_Expected'].fillna(0)
df['Group_Discount_Expected'] = df['Group_Discount_Expected'].fillna(0)

df['GSIPP_Allowed'] = df['GSIPP_Allowed'] + df['GSIPP_Expected'].apply(lambda x: 0 if x > 0 else 1)   + df['GSIPPSuspend'].apply(lambda x:1 if x == 0 else 0)
df['GSIPP_Allowed'] = df['GSIPP_Allowed'].apply(lambda x: min(1,x))

#Base value that discounts apply to
#Indemnity loading includes PIRO, take out of Base amounts
df['GSIPP_Base'] = df['Indemnity_Base_Premium'] + df['Indemnity_Loading'] + df['Indemnity_Discount'] - df['Indemnity_GSIPP'] - df['Indemnity_Run_Off_Loading'] - df['Indemnity_Retro_Loading'] - df['Indemnity_Group_Discount'] - df['Indemnity_LRP'] - df['Indemnity_PIRO_Premium']
df['Group_Base'] = df['Indemnity_Base_Premium'] + df['Indemnity_Loading'] + df['Indemnity_Discount'] - df['Indemnity_Group_Discount'] - df['Indemnity_LRP'] - df['Indemnity_PIRO_Premium']
df['LRP_Base'] = df['Indemnity_Base_Premium'] + df['Indemnity_Loading'] + df['Indemnity_Discount'] - df['Indemnity_LRP'] - df['Indemnity_PIRO_Premium']

#%% Generate results
df['GSIPP_Actual'] = round(df.apply(lambda x: zero_division(x['Indemnity_GSIPP'], x['GSIPP_Base']), axis=1), 2)
df['Group_Actual'] = round(df.apply(lambda x: zero_division(x['Indemnity_Group_Discount'], x['Group_Base']), axis=1), 2)
df['LRP_Actual'] = round(df.apply(lambda x: zero_division(x['Indemnity_LRP'], x['LRP_Base']), axis=1), 2)

#final logic check to Corporate Treatment Table. 0s = No will set expected value to 0
df['GSIPP_Expected'] = round(-df['GSIPP_Expected']*df['GSIPPSuspend']*np.sign(df['GSIPP_Base'])*df['GSIPP_Referral_Specialisation'], 2)
df['Group_Discount_Expected'] = round(-df['Group_Discount_Expected']*df['GSIPP_Allowed']*np.sign(df['Group_Base']), 2)
df['LRP_Expected'] = round(-df['LRP_Expected']*df['LRP_Allowed']*np.sign(df['LRP_Base']), 2)

df['Issue_Desc'] = df.apply(classify_issue, axis=1)
df['Estimated_Adjustment'] = df.apply(est_adj, axis=1)
df['Estimated_Total_Payable'] = df.apply(reprice, axis=1)

#classify_impact relies on est_adj results, so move below
df['Member_Impact_Desc'] = df.apply(classify_impact, axis=1)


#%% copy exceptions
#df_Error = df.loc[~( ( (df['GSIPP_Actual'] == df['GSIPP_Expected']) & (df['LRP_Actual'] == df['LRP_Expected']) & (df['Group_Actual'] == df['Group_Discount_Expected'])) Or df['Issue_Desc'] =='n/a')]
df_Error = df.loc[~( df['Issue_Desc'] == 'n/a')]

df_Error.sort_values(by=['UCID'])

final_columns = [
                'SourceFile'
                ,'UCID'
                ,'MemberID'
                ,'PolicyNumber'
                ,'PolicyStatus'
                ,'PIRO' #no GSIPP, group or LRP for PIRO adj ?
                ,'ROCS'
                
                ,'Transaction_Type'
                ,'TransactionStatus'
                ,'MembershipOutputTenureDate'
                ,'PolicyEffectiveDate'
                ,'PrimarySpecialisation'
                #,'TenureDate'
                #,'TenureYears'
                
                ,'CustomerStatus'
                ,'Career_Segment'
                ,'OrganisationName'
                ,'GSIPPSuspend'
                ,'GSIPP_Type'
                ,'GSIPP_Referral_Specialisation'
                ,'GSIPP_Actual'
                ,'GSIPP_Expected'
                ,'LRP_Actual'
                ,'LRP_Expected'
                ,'Group_Actual'
                ,'Group_Discount_Expected'
                ,'Manual_Adjustment_Applied'
                ,'Estimated_Adjustment'
                ,'Estimated_Total_Payable'
                ,'Issue_Desc'
                ,'Member_Impact_Desc'             
                ]
print('Error count: ' + str(len(df_Error.index)))
df_Error[final_columns].to_clipboard()
print('Done.  Final list in clipboard.')


# outstanding:   way to tell if new of existing issue ??




