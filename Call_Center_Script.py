import pandas as pd
import chardet
import sys
sys.stdout.reconfigure(encoding='utf-8')

weekly_data= pd.read_excel(r"C:\Users\karim.elmasri\OneDrive - World Food Programme\Desktop\WFP work\Karim'stuff\Training and Courses\Python_DataCamp\Python Projects\WFP\Call_Center\July_data\July_27_31.xlsx")

weekly_data['Date Created'] = pd.to_datetime(weekly_data['Date Created'],format='%d/%m/%Y %I:%M%p')

print(weekly_data.shape)
print(weekly_data.info())
print(weekly_data.columns)
#print(weekly_data.head())
pd.set_option('display.max_columns', None)
pd.set_option('display.max_rows', None)
#print(weekly_data)

# with open(r"C:\Users\karim.elmasri\OneDrive - World Food Programme\Desktop\WFP work\Karim'stuff\Training and Courses\Python_DataCamp\Python Projects\WFP\Weekly_data.csv", 'rb') as f:
#     result = chardet.detect(f.read())
# print(result['encoding'])

#print(weekly_data['Case Categorization'].unique())

#Splitting Locations
weekly_data[['Country','Governorate','District','Other']]= weekly_data['Location'].str.split('>',expand=True)

#Analyzing "Description" column to extract some required keywords
weekly_data['Matched_words']= weekly_data['Description'].str.contains(r'\b(Call Dropped|Silent Call|call silent|chat droppd|call droppd|Call droppd|call  dropped|Call dropped|silent call|لم يتم الحصول| less than|no answer|call dropped|CALL DROPPED)\b')
#print(weekly_data['Matched_words'].head(20))

#rule: interaction issue cases (activity-transfer modality and delivery mechanism should be N/A)
check_activity_interaction_Transfer_Modality= weekly_data[(weekly_data['Case Categorization']=='Interaction Issues > Interrupted interaction') & ((weekly_data['Activity'].notna()) | (weekly_data['Transfer Modality'].notna())| (weekly_data['Delivery Mechanism'].notna()))]

#rule: Request for non-WFP services (activity-transfer modality and delivery mechanism should be N/A)
check_Request_non_wfp_cat= weekly_data[(weekly_data['Case Categorization'].str.contains('Request for non-WFP services >')) & ((weekly_data['Activity'].notna()) | (weekly_data['Transfer Modality'].notna()) | (weekly_data['Delivery Mechanism'].notna()))]

#rule: checking the required words in the "Description" column to be filtered
check_description= weekly_data[(weekly_data['Case Categorization']=='Interaction Issues > Interrupted interaction') & (weekly_data['Matched_words']==False)]
#print(check_description.head(20))

#rule: N/A is not alllowed in locations seconed and third level
check_missing_location= weekly_data[(weekly_data['Case Categorization']!='Interaction Issues > Interrupted interaction') & 
(
(weekly_data['Governorate'].str.strip()=='N/A') |
((weekly_data['Governorate'].str.strip()!='N/A') & (weekly_data['District'].str.strip()=='N/A'))
)]
#print(check_activity_interaction_Transfer_Modality[['Case Categorization','Activity','Transfer Modality']])

#print(weekly_data['Location'].unique())

#print(check_missing_location[['Case Categorization','Governorate','District']])

#check_missing_location.to_excel(r"C:\Users\karim.elmasri\OneDrive - World Food Programme\Desktop\WFP work\Karim'stuff\Training and Courses\Python_DataCamp\Python Projects\WFP\missing_location.xlsx", index=False)

# fourth rule: delivery mechnism rule:

print(weekly_data['Activity'].unique())
#print(weekly_data['Delivery Mechanism'].unique())

#rule: Extract anything in the CFM channel column not to Call Center or Chat bot
#print(weekly_data['CFM channel'].unique())
check_CFM= weekly_data[~weekly_data['CFM channel'].isin(['Call Centre/Hotline/Toll free line','Chatbot'])]
print(check_CFM['CFM channel'])

# GFA: prepaid card and E-voucher
check_GFA=  weekly_data[(weekly_data['Activity']=='URT - General food assistance (gfa)') & (~weekly_data['Delivery Mechanism'].isin(['Prepaid card','E-voucher']))]

# PBW: prepaid card only
check_PBW= weekly_data[(weekly_data['Activity']=='URT - Pregnant and breastfeeding women (PBW)') & (~weekly_data['Delivery Mechanism'].isin(['Prepaid card']))]

# FFT: E-voucher only
check_FFT= weekly_data[(weekly_data['Activity']=='URT - Food for training (FFT)') & (~weekly_data['Delivery Mechanism'].isin(['E-voucher']))]

# School feeding: E-voucher only
check_SF=weekly_data[(weekly_data['Activity']=='SMP - School feeding (SF)') & (~weekly_data['Delivery Mechanism'].isin(['E-voucher']))]

# 1,000 Days: Immediate cash only
check_1000_Days= weekly_data[(weekly_data['Activity']=='NPA - 1000 days') & (~weekly_data['Delivery Mechanism'].isin(['Immediate cash']))]

#print(check_1000_Days[['Activity','Delivery Mechanism']])

#Merged_issues= pd.concat([check_activity_interaction_Transfer_Modality,check_description,check_missing_location,check_GFA,check_FFT,check_PBW,check_SF,check_1000_Days,check_CFM], ignore_index=True)
#Merged_issues.to_excel(r"C:\Users\karim.elmasri\OneDrive - World Food Programme\Desktop\WFP work\Karim'stuff\Training and Courses\Python_DataCamp\Python Projects\WFP\Merged_issues.xlsx",index=False)

#print(weekly_data.columns)
#Exporting all issues from a raw data in seperate tabs in an Excel sheet
with pd.ExcelWriter(r"C:\Users\karim.elmasri\OneDrive - World Food Programme\Desktop\WFP work\Karim'stuff\Training and Courses\Python_DataCamp\Python Projects\WFP\Call_Center\July_data\Result_27_31.xlsx") as writer:
    check_activity_interaction_Transfer_Modality.to_excel(writer, sheet_name='Interrupted_interaction', index=False)
    check_description.to_excel(writer, sheet_name='check_description', index=False)
    check_missing_location.to_excel(writer, sheet_name='check_location', index=False)
    check_GFA.to_excel(writer, sheet_name='check_GFA', index=False)
    check_FFT.to_excel(writer, sheet_name='check_FFT', index=False)
    check_PBW.to_excel(writer, sheet_name='check_PBW', index=False)
    check_SF.to_excel(writer, sheet_name='check_SF', index=False)
    check_1000_Days.to_excel(writer, sheet_name='check_1000_Days', index=False)
    check_CFM.to_excel(writer, sheet_name='check_CFM', index=False)
    check_Request_non_wfp_cat.to_excel(writer, sheet_name='Request for non-WFP services', index= False)

#Creating Pivot tables
df_Interrupted_interaction= check_activity_interaction_Transfer_Modality.groupby(['Created User']).size().reset_index(name='count')
df_check_description= check_description.groupby(['Created User']).size().reset_index(name='count')
df_check_missing_location= check_missing_location.groupby(['Created User']).size().reset_index(name='count')
df_check_GFA= check_GFA.groupby(['Created User']).size().reset_index(name='count')
df_check_FFT= check_FFT.groupby(['Created User']).size().reset_index(name='count')
df_check_PBW= check_PBW.groupby(['Created User']).size().reset_index(name='count')
df_check_SF= check_SF.groupby(['Created User']).size().reset_index(name='count')
df_check_1000_Days= check_1000_Days.groupby(['Created User']).size().reset_index(name='count')
df_check_CFM= check_CFM.groupby('Created User').size().reset_index(name='count')
df_check_Request_non_wfp_cat= check_Request_non_wfp_cat.groupby(['Created User']).size().reset_index(name='count')

#Exporting all aggregate and grouping data required for analysis in seperate tabs into one compiled Excel sheet
with pd.ExcelWriter(r"C:\Users\karim.elmasri\OneDrive - World Food Programme\Desktop\WFP work\Karim'stuff\Training and Courses\Python_DataCamp\Python Projects\WFP\Call_Center\July_data\Analysis_27_31.xlsx") as writer:
    df_Interrupted_interaction.to_excel(writer, sheet_name='Interrupted_interaction', index=False)
    df_check_description.to_excel(writer, sheet_name='check_description', index=False)
    df_check_missing_location.to_excel(writer, sheet_name='check_location', index=False)
    df_check_GFA.to_excel(writer, sheet_name='check_GFA', index=False)
    df_check_FFT.to_excel(writer, sheet_name='check_FFT', index=False)
    df_check_PBW.to_excel(writer, sheet_name='check_PBW', index=False)
    df_check_SF.to_excel(writer, sheet_name='check_SF', index=False)
    df_check_1000_Days.to_excel(writer, sheet_name='check_1000_Days', index=False)
    df_check_CFM.to_excel(writer, sheet_name='check_CFM', index=False)
    df_check_Request_non_wfp_cat.to_excel(writer, sheet_name='Request for non-WFP services', index=False)
      
