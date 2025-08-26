import pandas as pd
import numpy as np
from fuzzywuzzy import fuzz
from difflib import SequenceMatcher
import re 

# Load Data from Excel Files
survey_data = pd.read_excel('Data.xlsx', sheet_name='Sheet1', header=[0, 1])
highschool_list = pd.read_excel('Highschool list.xlsx', sheet_name='List')

# Clean data
new_columns = [ #Assign new names for data columns for data manipulation purpose
    'Respondent ID', 'language', 'Event City', 'Role', 'DOB_Self', 'DOB_Child', 'DOB_PostGrad',
    'English_Certificate_None', 'English_Certificate_IELTS_6.5+', 
    'English_Certificate_TOEFL_92+', 'English_Certificate_Other', 
    'English_Exam_Plan','Post_Highschool_Plan', 'Post_Grad_Plan',
    'Future_Major_SCM', 'Future_Major_Digital_Marketing',
    'Future_Major_Accounting', 'Future_Major_Business_Technology',
    'Future_Major_Blockchain', 'Future_Major_Global_Business',
    'Future_Major_Economics', 'Future_Major_HR',
    'Future_Major_Tourism_Hospitality', 'Future_Major_Management_Change',
    'Future_Major_Entrepreneurship', 'Future_Major_Finance',
    'Future_Major_Architecture', 'Future_Major_Languages',
    'Future_Major_Fashion_Mgmt', 'Future_Major_Digital_Filmmaking',
    'Future_Major_Digital_Media_Design', 'Future_Major_Industrial_Design',
    'Future_Major_Game_Design', 'Future_Major_Interior_Design',
    'Future_Major_Creative_Design', 'Future_Major_Professional_Comm',
    'Future_Major_IT', 'Future_Major_Food_Tech',
    'Future_Major_Biotech', 'Future_Major_Aviation',
    'Future_Major_Elec_Eng', 'Future_Major_Software_Eng',
    'Future_Major_Robotics_Eng', 'Future_Major_Psychology',
    'Future_Major_Other', 'Future_Major_Other_Specify',
    'Double_Degree_Interest', 'Double_Degree_Partner_Major', 'Double_Degree_Partner_Major_Other',
    'Overall_Event_Satisfaction', 'Activities_Attended_HCM_Workshop', 'Activities_Attended_HCM_Global_Experience',
    'Activities_Attended_HCM_Teaching_Methods', 'Activities_Attended_HCM_RMIT_Overview',
    'Activities_Attended_HCM_Success_Formula', 'Activities_Attended_HCM_Coffee_Talk', 'Activities_Attended_HCM_Career_Guidance',
    'Activities_Attended_HCM_Psychological_Prep', 'Activities_Attended_HCM_Parent_Session', 'Activities_Attended_HCM_Q&A_Session',
    'Activities_Attended_HCM_Consultation', 'Activities_Attended_HCM_Clubs_Info_Booth',
    'Activities_Attended_HCM_Performances', 'Activities_Attended_HCM_Alumni_Talk', 'Activities_Attended_HCM_Student_Talk',
    'Activities_Attended_HCM_Exhibition', 'Activities_Attended_HCM_Campus_Tour', 'Activities_Attended_HCM_Academic_Exhibition',
    'Activities_Attended_HN_Workshop', 'Activities_Attended_HN_Introduction', 'Activities_Attended_HN_Major_Guidance',
    'Activities_Attended_HN_Parent_Session', 'Activities_Attended_HN_Q&A_Session', 'Activities_Attended_HN_Academic_Exhibition',
    'Activities_Attended_HN_Library_Tour', 'Activities_Attended_HN_Consultation', 'Activities_Attended_HN_Student_Talk',
    'Activities_Attended_HN_Interactive_Booth', 'Activities_Attended_HN_CLubs_Info_Booth',
    'Activities_Attended_HN_Alumni_Talk', 'Activities_Attended_HN_Career_Guidance',
    'Activities_Liked_HCM_None', 'Activities_Liked_HCM_Workshop', 'Activities_Liked_HCM_Global_Experience',
    'Activities_Liked_HCM_Teaching_Methods', 'Activities_Liked_HCM_RMIT_Overview',
    'Activities_Liked_HCM_Success_Formula', 'Activities_Liked_HCM_Coffee_Talk', 'Activities_Liked_HCM_Career_Guidance',
    'Activities_Liked_HCM_Psychological_Prep', 'Activities_Liked_HCM_Parent_Session', 'Activities_Liked_HCM_Q&A_Session',
    'Activities_Liked_HCM_Consultation', 'Activities_Liked_HCM_Clubs_Info_Booth',
    'Activities_Liked_HCM_Performances', 'Activities_Liked_HCM_Alumni_Talk', 'Activities_Liked_HCM_Student_Talk',
    'Activities_Liked_HCM_Exhibition', 'Activities_Liked_HCM_Campus_Tour', 'Activities_Liked_HCM_Academic_Exhibition',
    'Activities_Liked_HN_None', 'Activities_Liked_HN_Workshop', 'Activities_Liked_HN_Introduction', 'Activities_Liked_HN_Major_Guidance',
    'Activities_Liked_HN_Parent_Session', 'Activities_Liked_HN_Q&A_Session', 'Activities_Liked_HN_Academic_Exhibition',
    'Activities_Liked_HN_Library_Tour', 'Activities_Liked_HN_Consultation', 'Activities_Liked_HN_Student_Talk',
    'Activities_Liked_HN_Interactive_Booth', 'Activities_Liked_HN_CLubs_Info_Booth',
    'Activities_Liked_HN_Alumni_Talk', 'Activities_Liked_HN_Career_Guidance',
    'Workshop_Attended_HCM_Name', 'Workshop_Attended_HN_Name',
    'Workshop_Satisfaction_Overall', 'Workshop_Satisfaction_Content', 'Workshop_Satisfaction_Teaching_Method',
    'Activities_Satisfaction_HCM_Workshop', 'Activities_Satisfaction_HCM_Global_Experience',
    'Activities_Satisfaction_HCM_Teaching_Methods', 'Activities_Satisfaction_HCM_RMIT_Overview',
    'Activities_Satisfaction_HCM_Success_Formula', 'Activities_Satisfaction_HCM_Coffee_Talk',
    'Activities_Satisfaction_HCM_Career_Guidance', 'Activities_Satisfaction_HCM_Psychological_Prep',
    'Activities_Satisfaction_HCM_Parent_Session', 'Activities_Satisfaction_HCM_Q&A_Session',
    'Activities_Satisfaction_HCM_Consultation', 'Activities_Satisfaction_HCM_Clubs_Info_Booth',
    'Activities_Satisfaction_HCM_Performances', 'Activities_Satisfaction_HCM_Alumni_Talk', 'Activities_Satisfaction_HCM_Student_Talk',
    'Activities_Satisfaction_HCM_Exhibition', 'Activities_Satisfaction_HCM_Campus_Tour', 'Activities_Satisfaction_HCM_Academic_Exhibition',
    'Activities_Satisfaction_HN_Workshop', 'Activities_Satisfaction_HN_Introduction', 'Activities_Satisfaction_HN_Major_Guidance',
    'Activities_Satisfaction_HN_Parent_Session', 'Activities_Satisfaction_HN_Q&A_Session', 'Activities_Satisfaction_HN_Academic_Exhibition',
    'Activities_Satisfaction_HN_Library_Tour', 'Activities_Satisfaction_HN_Consultation', 'Activities_Satisfaction_HN_Student_Talk',
    'Activities_Satisfaction_HN_Interactive_Booth', 'Activities_Satisfaction_HN_CLubs_Info_Booth',
    'Activities_Satisfaction_HN_Alumni_Talk', 'Activities_Satisfaction_HN_Career_Guidance',
    'Academic_Exhibition_Attended_Business', 'Academic_Exhibition_Attended_Communication_Design',
    'Academic_Exhibition_Attended_Science_Tech_Engineering', 'Academic_Exhibition_Satisfaction_Business',
    'Academic_Exhibition_Satisfaction_Communication_Design', 'Academic_Exhibition_Satisfaction_Science_Tech_Engineering',
    'Impressions_Before_Facility', 'Impressions_Before_Intl_Standards', 'Impressions_Before_Study_Abroad',
    'Impressions_Before_Practical_Learning', 'Impressions_Before_Difficult',
    'Impressions_Before_Talented_Students', 'Impressions_Before_High_Tuition',
    'Impressions_Before_English_Only', 'Impressions_Before_High_Entry',
    'Impressions_Before_High_Employability', 'Impressions_Before_Strong_Business',
    'Impressions_Before_Strong_Design', 'Impressions_Before_Strong_Engineering',
    'Impressions_Before_Strong_Science', 'Impressions_Before_Strong_Comm', 'Impressions_Before_Other',
    'Impressions_After_Facility', 'Impressions_After_Intl_Standards', 'Impressions_After_Study_Abroad',
    'Impressions_After_Practical_Learning', 'Impressions_After_Difficult',
    'Impressions_After_Talented_Students', 'Impressions_After_High_Tuition',
    'Impressions_After_English_Only', 'Impressions_After_High_Entry',
    'Impressions_After_High_Employability', 'Impressions_After_Strong_Business',
    'Impressions_After_Strong_Design', 'Impressions_After_Strong_Engineering',
    'Impressions_After_Strong_Science', 'Impressions_After_Strong_Comm', 'Impressions_After_Other',
    'RMIT_Enrollment_Intention', 'Highschool_City_Self', 'Highschool_Name_Self',
    'Highschool_City_Child', 'Highschool_Name_Child'
]

survey_data.columns = new_columns

# Standardize values in key columns
survey_data['Event City'] = survey_data['Event City'].replace(
    {'TPHCM': 'HCMC', 'Hà Nội': 'Hanoi'}
)
survey_data['Role'] = survey_data['Role'].replace(
    {
        'Học sinh (THCS, THPT, chưa vào đại học)': 'High school students and younger',
        'Sinh viên': 'University students & Working people',
        'Phụ huynh': 'Parents',
        'Người đi làm có nhu cầu học cao học': 'University students & Working people'
    }
)
survey_data['Highschool_City_Self'] = survey_data['Highschool_City_Self'].replace(
    {'TP Hồ Chí Minh': 'HCMC', 'TPHCM': 'HCMC', 'TP. Hồ Chí Minh': 'HCMC', 'HO CHI MINH': 'HCMC', 'HA NOI': 'Hanoi', 'Hà Nội': 'Hanoi'}
)
survey_data['Highschool_City_Child'] = survey_data['Highschool_City_Child'].replace(
    {'TP Hồ Chí Minh': 'HCMC', 'TPHCM': 'HCMC', 'TP. Hồ Chí Minh': 'HCMC', 'HO CHI MINH': 'HCMC', 'HA NOI': 'Hanoi', 'Hà Nội': 'Hanoi'}
)

# Create role-based groups for the data banner
def create_group(row):
    if row['Role'] == 'Parents':
        return 'Parents'
    elif row['DOB_Self'] is not np.nan and row['DOB_Self'] >= 2007:
        return 'High school students and younger'
    elif row['Role'] == 'High school students and younger':
        return 'High school students and younger'
    elif row['Role'] == 'University students & Working people':
        return 'University students & Working people'
    else:
        return 'Other'

survey_data['Group'] = survey_data.apply(create_group, axis=1)

# City standardization map
city_map = {
    'Hanoi': 'HA NOI',
    'HCMC': 'HO CHI MINH',
}

# Create a dictionary for fuzzy matching
highschool_name_map = {}
for index, row in highschool_list.dropna(subset=['SCHOOL NAME']).iterrows():
    official_full_name = row['SCHOOL NAME'].strip()
    official_city = row['CITY'].strip()

    # Map the full name and abbreviated names (if exists)
    highschool_name_map[official_full_name.lower()] = (official_full_name, official_city)
    
    if 'NAME_ABBRE' in row and pd.notna(row['NAME_ABBRE']):
        abbreviated_name = row['NAME_ABBRE'].strip()
        highschool_name_map[abbreviated_name.lower()] = (official_full_name, official_city)

# A function to pre-process strings
def preprocess_string(s):
    if not isinstance(s, str):
        return ""
    s = s.lower()
    s = s.replace('trường', '').replace('thpt', '').replace('pt', '').strip()
    s = re.sub(r'[^a-z0-9\s]', '', s).strip()
    return s

def standardize_highschool_name_with_city(name, city, threshold=0.65):
    if pd.isna(name) or pd.isna(city) or not isinstance(name, str):
        return ('Other', 'Other')
    
    preprocessed_name = preprocess_string(name)
    standardized_city = city_map.get(city, 'Other')

    if not preprocessed_name or standardized_city == 'Other':
        return ('Other', 'Other')

    best_match_name = 'Other'
    best_match_score = 0.0

    for official_name_key, (official_full_name, official_city) in highschool_name_map.items():
        if official_city != standardized_city:
            continue
        
        preprocessed_official_name = preprocess_string(official_name_key)
        score = SequenceMatcher(None, preprocessed_name, preprocessed_official_name).ratio()

        if score > best_match_score:
            best_match_score = score
            best_match_name = official_full_name

    if best_match_score >= threshold:
        return (best_match_name, standardized_city)
    else:
        return ('Other', 'Other')

# Apply the function to school name columns
survey_data[['Matched_Highschool_Self', 'Matched_City_Self']] = survey_data.apply(
    lambda row: standardize_highschool_name_with_city(row['Highschool_Name_Self'], row['Event City']), 
    axis=1, result_type='expand'
)
survey_data[['Matched_Highschool_Child', 'Matched_City_Child']] = survey_data.apply(
    lambda row: standardize_highschool_name_with_city(row['Highschool_Name_Child'], row['Event City']),
    axis=1, result_type='expand'
)

# Combine the results from both student and parent responses
combined_hanoi = pd.concat([
    survey_data.loc[survey_data['Matched_City_Self'] == 'HA NOI', 'Matched_Highschool_Self'],
    survey_data.loc[survey_data['Matched_City_Child'] == 'HA NOI', 'Matched_Highschool_Child']
])

combined_hcm = pd.concat([
    survey_data.loc[survey_data['Matched_City_Self'] == 'HO CHI MINH', 'Matched_Highschool_Self'],
    survey_data.loc[survey_data['Matched_City_Child'] == 'HO CHI MINH', 'Matched_Highschool_Child']
])

# Get the top 10 for HA NOI
hanoi_schools = combined_hanoi.value_counts().head(10)
print("Top 10 High Schools in HA NOI:")
print(hanoi_schools)

# Get the top 10 for HO CHI MINH
hcm_schools = combined_hcm.value_counts().head(10)
print("\nTop 10 High Schools in HO CHI MINH:")
print(hcm_schools)

# Handle other open-ended 'Other_Specify' columns by merging them into their respective main columns
survey_data['Future_Major_Other'] = survey_data['Future_Major_Other'].fillna(
    survey_data['Future_Major_Other_Specify']
)
survey_data['Double_Degree_Partner_Major'] = survey_data['Double_Degree_Partner_Major'].fillna(
    survey_data['Double_Degree_Partner_Major_Other']
)

# Turn all satisfaction scores to number
satisfaction_columns = [
    'Overall_Event_Satisfaction', 'Workshop_Satisfaction_Overall',
    'Workshop_Satisfaction_Content', 'Workshop_Satisfaction_Teaching_Method',
    'Activities_Satisfaction_HCM_Workshop', 'Activities_Satisfaction_HCM_Global_Experience',
    'Activities_Satisfaction_HCM_Teaching_Methods', 'Activities_Satisfaction_HCM_RMIT_Overview',
    'Activities_Satisfaction_HCM_Success_Formula', 'Activities_Satisfaction_HCM_Coffee_Talk',
    'Activities_Satisfaction_HCM_Career_Guidance', 'Activities_Satisfaction_HCM_Psychological_Prep',
    'Activities_Satisfaction_HCM_Parent_Session', 'Activities_Satisfaction_HCM_Q&A_Session',
    'Activities_Satisfaction_HCM_Consultation', 'Activities_Satisfaction_HCM_Clubs_Info_Booth',
    'Activities_Satisfaction_HCM_Performances', 'Activities_Satisfaction_HCM_Alumni_Talk', 'Activities_Satisfaction_HCM_Student_Talk',
    'Activities_Satisfaction_HCM_Exhibition', 'Activities_Satisfaction_HCM_Campus_Tour', 'Activities_Satisfaction_HCM_Academic_Exhibition',
    'Activities_Satisfaction_HN_Workshop', 'Activities_Satisfaction_HN_Introduction', 'Activities_Satisfaction_HN_Major_Guidance',
    'Activities_Satisfaction_HN_Parent_Session', 'Activities_Satisfaction_HN_Q&A_Session', 'Activities_Satisfaction_HN_Academic_Exhibition',
    'Activities_Satisfaction_HN_Library_Tour', 'Activities_Satisfaction_HN_Consultation', 'Activities_Satisfaction_HN_Student_Talk',
    'Activities_Satisfaction_HN_Interactive_Booth', 'Activities_Satisfaction_HN_CLubs_Info_Booth',
    'Activities_Satisfaction_HN_Alumni_Talk', 'Activities_Satisfaction_HN_Career_Guidance',
    'Exhibition_Satisfaction_Business', 'Exhibition_Satisfaction_Communication_Design', 'Exhibition_Satisfaction_Science_Tech_Engineering'
]

for col in satisfaction_columns:
    if col in survey_data.columns:
        # Extract the number at the beginning of the string using a regex
        survey_data[col] = survey_data[col].astype(str).str.extract(r'^(\d+)', expand=False)
        
        # Convert the extracted string to a numeric type, coercing errors to NaN
        survey_data[col] = pd.to_numeric(survey_data[col], errors='coerce')

# _____________________Data Tabulation____________________________________________

# Define the banner groups for tabulation
banner_groups = {
    'Total': survey_data.index,
    'HCMC': survey_data[survey_data['Event City'] == 'HCMC'].index,
    'Hanoi': survey_data[survey_data['Event City'] == 'Hanoi'].index,
    'High school students and younger': survey_data[survey_data['Group'] == 'High school students and younger'].index,
    'University students & Working people': survey_data[survey_data['Group'] == 'University students & Working people'].index,
    'Parents': survey_data[survey_data['Group'] == 'Parents'].index
}

# Define a list of columns for analysis
analysis_columns = [
    'English_Certificate_None',
    'English_Certificate_IELTS_6.5+',
    'English_Certificate_TOEFL_92+', 
    'English_Certificate_Other',
    'English_Exam_Plan',
    'Post_Highschool_Plan',
    'Post_Grad_Plan',
    'Double_Degree_Interest',
    'Overall_Event_Satisfaction',
    'Workshop_Satisfaction_Overall',
    'RMIT_Enrollment_Intention'
]

# Create a function to generate a cross-tabulation table for a given column
def create_tabulation(df, column, groups):
    results = pd.DataFrame()
    for name, indices in groups.items():
        subset = df.loc[indices]
        if column in subset.columns and subset[column].notna().any():
            # Special handling for English_Certificate_Other
            if column == 'English_Certificate_Other':
                total_count = subset[column].count()
                counts = pd.Series([total_count], index=['Khác'])
            else:
                counts = subset[column].value_counts()
            
            results = pd.concat([results, counts.rename(name)], axis=1)
    return results

# Generate the tabulation for key questions
print("\n--- Data Tabulation Results ---")
for col in analysis_columns:
    print(f"\nTabulation for: {col}")
    tabulation = create_tabulation(survey_data, col, banner_groups)
    print(tabulation)
    print("-" * 50)

# Combine all tables into 1 DataFrame
all_tabulations = []

for col in analysis_columns:
    tabulation_df = create_tabulation(survey_data, col, banner_groups)
    # Header row
    header_row = pd.DataFrame({'Categories': [f'Tabulation for: {col}']})

    # Reset the index of the tabulation DataFrame so the response names become a column
    tabulation_with_category = tabulation_df.reset_index()
    # Rename the new index column to 'Categories'
    tabulation_with_category = tabulation_with_category.rename(columns={'index': 'Categories'})
    
    # Order the columns to format output table
    columns_to_keep = ['Categories'] + list(banner_groups.keys())
    tabulation_with_category = tabulation_with_category.reindex(columns=columns_to_keep)

    # Append the header row and then the tabulation data to our list
    all_tabulations.append(header_row)
    all_tabulations.append(tabulation_with_category)

# Stack all the dataframes vertically into a single large DataFrame
df_combined = pd.concat(all_tabulations, ignore_index=True)

# Tabulation for Top Majors Favored
print("\n--- Top Majors Favored Tabulation ---")

# Define the Vietnamese names for the majors based on the survey
major_vietnamese_names = {
    'Future_Major_SCM': 'Quản lý chuỗi cung ứng',
    'Future_Major_Digital_Marketing': 'Digital Marketing',
    'Future_Major_Accounting': 'Kế toán',
    'Future_Major_Business_Technology': 'Công nghệ kinh doanh',
    'Future_Major_Blockchain': 'Blockchain',
    'Future_Major_Global_Business': 'Kinh doanh quốc tế',
    'Future_Major_Economics': 'Kinh tế',
    'Future_Major_HR': 'Quản trị Nguồn nhân lực',
    'Future_Major_Tourism_Hospitality': 'Du lịch và Khách sạn',
    'Future_Major_Management_Change': 'Quản lý và thay đổi',
    'Future_Major_Entrepreneurship': 'Khởi nghiệp',
    'Future_Major_Finance': 'Tài chính',
    'Future_Major_Architecture': 'Kiến trúc',
    'Future_Major_Languages': 'Ngôn ngữ',
    'Future_Major_Fashion_Mgmt': 'Quản lý thời trang',
    'Future_Major_Digital_Filmmaking': 'Làm phim kỹ thuật số',
    'Future_Major_Digital_Media_Design': 'Thiết kế truyền thông kỹ thuật số',
    'Future_Major_Industrial_Design': 'Thiết kế công nghiệp',
    'Future_Major_Game_Design': 'Thiết kế trò chơi',
    'Future_Major_Interior_Design': 'Thiết kế nội thất',
    'Future_Major_Creative_Design': 'Thiết kế sáng tạo',
    'Future_Major_Professional_Comm': 'Truyền thông chuyên nghiệp',
    'Future_Major_IT': 'Công nghệ thông tin',
    'Future_Major_Food_Tech': 'Công nghệ thực phẩm',
    'Future_Major_Biotech': 'Công nghệ sinh học',
    'Future_Major_Aviation': 'Hàng không',
    'Future_Major_Elec_Eng': 'Kỹ thuật điện tử',
    'Future_Major_Software_Eng': 'Kỹ thuật phần mềm',
    'Future_Major_Robotics_Eng': 'Kỹ thuật Robot',
    'Future_Major_Psychology': 'Tâm lý học',
    'Future_Major_Other': 'Khác'
}

# Map majors to full names
major_preference_cols = [col for col in survey_data.columns if col.startswith('Future_Major_') and col != 'Future_Major_Other_Blank']
majors_to_tabulate = {major_vietnamese_names.get(col, col): col for col in major_preference_cols}

# Standardize open-ended major answers
def clean_major_other(major_text):
    if pd.isna(major_text) or not isinstance(major_text, str):
        return None
    
    lower_text = major_text.strip().lower()
    major_keywords = {
        'scm': 'Quản lý chuỗi cung ứng',
        'marketing': 'Digital Marketing',
        'kế toán': 'Kế toán',
        'kinh doanh': 'Kinh doanh quốc tế',
        'kinh tế': 'Kinh tế',
        'hr': 'Quản trị Nguồn nhân lực',
        'tài chính': 'Tài chính',
        'kiến trúc': 'Kiến trúc',
        'ngôn ngữ': 'Ngôn ngữ',
        'thời trang': 'Quản lý thời trang',
        'phim': 'Làm phim kỹ thuật số',
        'thiết kế': 'Thiết kế truyền thông kỹ thuật số',
        'trò chơi': 'Thiết kế trò chơi',
        'nội thất': 'Thiết kế nội thất',
        'truyền thông': 'Truyền thông chuyên nghiệp',
        'it': 'Công nghệ thông tin',
        'kỹ thuật': 'Kỹ thuật điện tử',
        'phần mềm': 'Kỹ thuật phần mềm',
        'robot': 'Kỹ thuật Robot',
        'tâm lý': 'Tâm lý học',
    }
    
    for key, value in major_keywords.items():
        if key in lower_text:
            return value
    return 'Khác'

# Process the open-ended major column and add to a new list
survey_data['Future_Major_Other_Clean'] = survey_data['Future_Major_Other_Specify'].apply(clean_major_other)

major_tabulation = pd.DataFrame(index=majors_to_tabulate.keys())

# Perform the count for each banner group
for name, indices in banner_groups.items():
    subset = survey_data.loc[indices]
    counts = {}
    for major_name, col in majors_to_tabulate.items():
        # Count checked boxes
        count_from_checkbox = subset[col].count()
        
        # Check for open-ended answers that match this major
        count_from_other = (subset['Future_Major_Other_Clean'] == major_name).sum()
        
        counts[major_name] = count_from_checkbox + count_from_other
    
    counts_series = pd.Series(counts)
    major_tabulation[name] = counts_series

# Sort the results by the 'Total' column in descending order to show the top majors
major_tabulation = major_tabulation.sort_values(by='Total', ascending=False)
print(major_tabulation)
print("-" * 50)

# Tabulation for Double Degree Majors
print("\n--- Top Majors Favored in Double Degree Tabulation ---")

# Define the major labels for mapping Vietnamese to Vietnamese
double_degree_labels = {
    'quản lý chuỗi cung ứng': 'Quản lý chuỗi cung ứng',
    'kinh doanh quốc tế': 'Kinh doanh quốc tế',
    'kinh tế': 'Kinh tế',
    'kinh doanh kỹ thuật số': 'Công nghệ kinh doanh',
    'marketing kỹ thuật số': 'Digital Marketing',
    'kế toán': 'Kế toán',
    'ngân hàng': 'Tài chính',
    'tài chính': 'Tài chính',
    'quản trị': 'Quản lý và thay đổi',
    'truyền thông': 'Truyền thông chuyên nghiệp',
    'thiết kế': 'Thiết kế',
    'công nghệ thông tin': 'Công nghệ thông tin',
    'khoa học': 'Khoa học',
    'kỹ thuật phần mềm': 'Kỹ thuật phần mềm',
    'tiếng anh': 'Ngôn ngữ',
    'marketing': 'Digital Marketing',
    'truyền thông chuyên nghiệp': 'Truyền thông chuyên nghiệp',
    'phân tích kinh doanh': 'Công nghệ kinh doanh',
    'thương mại điện tử': 'Digital Marketing',
    'thời trang': 'Quản lý thời trang',
    'robot': 'Kỹ thuật Robot',
    'kinh doanh': 'Kinh doanh quốc tế',
    'pháp luật': 'Pháp luật',
}

# Standardize the open-ended text input for Double_Degree_Partner_Major
def clean_double_degree_major(major_text):
    if pd.isna(major_text) or not isinstance(major_text, str):
        return np.nan
    
    lower_text = major_text.strip().lower()
    for key, value in double_degree_labels.items():
        if key in lower_text:
            return value
    return 'Khác' 

survey_data['Double_Degree_Partner_Major_Clean'] = survey_data['Double_Degree_Partner_Major'].apply(clean_double_degree_major)

# Use the create_tabulation function
double_degree_majors_tabulation = create_tabulation(survey_data, 'Double_Degree_Partner_Major_Clean', banner_groups)
if 'Total' in double_degree_majors_tabulation.columns:
    double_degree_majors_tabulation = double_degree_majors_tabulation.sort_values(by='Total', ascending=False)
print(double_degree_majors_tabulation)
print("-" * 50)

# Tabulation for Top Activities Attended
print("\n--- Top Activities Attended Tabulation ---")

# Define names for HCMC activities
activities_hcm_map = {
    'Activities_Attended_HCM_Workshop': 'Lớp học thử',
    'Activities_Attended_HCM_Global_Experience': 'Từ RMIT đến trải nghiệm học tập toàn cầu',
    'Activities_Attended_HCM_Teaching_Methods': 'Phương pháp dạy và học tại RMIT',
    'Activities_Attended_HCM_RMIT_Overview': 'Tổng quan về RMIT',
    'Activities_Attended_HCM_Success_Formula': 'Công thức thành công ở đại học quốc tế',
    'Activities_Attended_HCM_Coffee_Talk': 'Tâm sự trà sữa với sinh viên RMIT',
    'Activities_Attended_HCM_Career_Guidance': 'Hiểu đúng mình, chọn đúng ngành',
    'Activities_Attended_HCM_Psychological_Prep': 'Chuẩn bị tâm lý cho hành trình đại học',
    'Activities_Attended_HCM_Parent_Session': 'Nghe con để thấu hiểu',
    'Activities_Attended_HCM_Q&A_Session': 'Hỏi đáp về ngành học cùng giảng viên RMIT',
    'Activities_Attended_HCM_Consultation': 'Tư vấn ngành học, học bổng và tuyển sinh',
    'Activities_Attended_HCM_Clubs_Info_Booth': 'Các CLB sinh viên, quầy thông tin dịch vụ & trò chơi sôi động',
    'Activities_Attended_HCM_Performances': 'Các tiết mục biểu diễn từ sinh viên',
    'Activities_Attended_HCM_Alumni_Talk': 'Giao lưu 1-1 cùng cựu sinh viên RMIT',
    'Activities_Attended_HCM_Student_Talk': 'Giao lưu 1-1 cùng sinh viên RMIT',
    'Activities_Attended_HCM_Exhibition': 'Tham quan triển lãm thiết bị âm thanh ánh sáng',
    'Activities_Attended_HCM_Campus_Tour': 'Tour tham quan trường',
    'Activities_Attended_HCM_Academic_Exhibition': 'Triển lãm ngành học & Dự án sinh viên'
}

# Define names for HN activities
activities_hn_map = {
    'Activities_Attended_HN_Workshop': 'Lớp học thử',
    'Activities_Attended_HN_Introduction': 'Giới thiệu về RMIT và Trải nghiệm sinh viên RMIT',
    'Activities_Attended_HN_Major_Guidance': 'Hướng nghiệp và Chọn ngành học',
    'Activities_Attended_HN_Parent_Session': 'Kết nối cha mẹ và con',
    'Activities_Attended_HN_Q&A_Session': 'Hỏi đáp về Nhóm ngành Kinh doanh - cùng giảng viên RMIT',
    'Activities_Attended_HN_Academic_Exhibition': 'Triển lãm ngành học & Dự án sinh viên',
    'Activities_Attended_HN_Library_Tour': 'Tour tham quan Thư viện',
    'Activities_Attended_HN_Consultation': 'Tư vấn 1-1 với giảng viên & chuyên viên tuyển sinh về ngành học, hồ sơ, du học và học bổng',
    'Activities_Attended_HN_Student_Talk': 'Giao lưu 1-1 cùng sinh viên & quán quân học bổng RMIT',
    'Activities_Attended_HN_Interactive_Booth': 'Các quầy hoạt động tư vấn và tương tác',
    'Activities_Attended_HN_CLubs_Info_Booth': 'Giao lưu các câu lạc bộ sinh viên & thưởng thức các màn trình diễn sống động',
    'Activities_Attended_HN_Alumni_Talk': 'Giao lưu 1-1 cùng cựu sinh viên RMIT',
    'Activities_Attended_HN_Career_Guidance': 'Tư vấn hướng nghiệp cùng chuyên gia Khám phá Dịch vụ Hướng nghiệp & Việc làm'
}

# Consolidate all activities into a single dictionary mapping unique Vietnamese names to source columns
all_activities_attended_map = {}
for col, name in activities_hcm_map.items():
    if name not in all_activities_attended_map:
        all_activities_attended_map[name] = []
    all_activities_attended_map[name].append(col)
for col, name in activities_hn_map.items():
    if name not in all_activities_attended_map:
        all_activities_attended_map[name] = []
    all_activities_attended_map[name].append(col)

activities_tabulation = pd.DataFrame(index=list(all_activities_attended_map.keys()))

for name, indices in banner_groups.items():
    subset = survey_data.loc[indices]
    counts = {}
    for viet_name, col_list in all_activities_attended_map.items():
        # Count non-null values across all columns for this unique activity
        total_count = subset[col_list].count().sum()
        counts[viet_name] = total_count
    
    counts_series = pd.Series(counts)
    activities_tabulation[name] = counts_series

if 'Total' in activities_tabulation.columns:
    activities_tabulation = activities_tabulation.sort_values(by='Total', ascending=False)
print(activities_tabulation.fillna(0))
print("-" * 50)

# Tabulation for most liked activities

# Identify columns for liked activities
liked_activities_cols = [
    'Activities_Liked_HCM_None', 'Activities_Liked_HCM_Workshop', 'Activities_Liked_HCM_Global_Experience',
    'Activities_Liked_HCM_Teaching_Methods', 'Activities_Liked_HCM_RMIT_Overview',
    'Activities_Liked_HCM_Success_Formula', 'Activities_Liked_HCM_Coffee_Talk', 'Activities_Liked_HCM_Career_Guidance',
    'Activities_Liked_HCM_Psychological_Prep', 'Activities_Liked_HCM_Parent_Session', 'Activities_Liked_HCM_Q&A_Session',
    'Activities_Liked_HCM_Consultation', 'Activities_Liked_HCM_Clubs_Info_Booth',
    'Activities_Liked_HCM_Performances', 'Activities_Liked_HCM_Alumni_Talk', 'Activities_Liked_HCM_Student_Talk',
    'Activities_Liked_HCM_Exhibition', 'Activities_Liked_HCM_Campus_Tour', 'Activities_Liked_HCM_Academic_Exhibition',
    'Activities_Liked_HN_None', 'Activities_Liked_HN_Workshop', 'Activities_Liked_HN_Introduction', 'Activities_Liked_HN_Major_Guidance',
    'Activities_Liked_HN_Parent_Session', 'Activities_Liked_HN_Q&A_Session', 'Activities_Liked_HN_Academic_Exhibition',
    'Activities_Liked_HN_Library_Tour', 'Activities_Liked_HN_Consultation', 'Activities_Liked_HN_Student_Talk',
    'Activities_Liked_HN_Interactive_Booth', 'Activities_Liked_HN_CLubs_Info_Booth',
    'Activities_Liked_HN_Alumni_Talk', 'Activities_Liked_HN_Career_Guidance',
]

# Create a single series of all liked activities by stacking the columns
liked_activities_series = pd.concat([
    survey_data[col].astype(str).str.split(';').explode() for col in liked_activities_cols
])

# Clean the activity names by stripping whitespace and filtering out NaN
cleaned_activities = liked_activities_series.str.strip().replace('nan', np.nan).dropna()

# Count the occurrences of each liked activity
most_liked_activities = cleaned_activities.value_counts().head(10)

print("Top 10 Most Liked Activities by Respondent Count:")
print(most_liked_activities)
print("\n" + "-"*50 + "\n")

# Most Favored Activities by Average Satisfaction
print("\n--- Most Favored Activities by Average Satisfaction ---")
# Define specific names for HCMC activity satisfaction scores
activities_satisfaction_hcm_cols = {
    'Activities_Satisfaction_HCM_Workshop': 'Lớp học thử',
    'Activities_Satisfaction_HCM_Global_Experience': 'Từ RMIT đến trải nghiệm học tập toàn cầu',
    'Activities_Satisfaction_HCM_Teaching_Methods': 'Phương pháp dạy và học tại RMIT',
    'Activities_Satisfaction_HCM_RMIT_Overview': 'Tổng quan về RMIT',
    'Activities_Satisfaction_HCM_Success_Formula': 'Công thức thành công ở đại học quốc tế',
    'Activities_Satisfaction_HCM_Coffee_Talk': 'Tâm sự trà sữa với sinh viên RMIT',
    'Activities_Satisfaction_HCM_Career_Guidance': 'Hiểu đúng mình, chọn đúng ngành',
    'Activities_Satisfaction_HCM_Psychological_Prep': 'Chuẩn bị tâm lý cho hành trình đại học',
    'Activities_Satisfaction_HCM_Parent_Session': 'Nghe con để thấu hiểu',
    'Activities_Satisfaction_HCM_Q&A_Session': 'Hỏi đáp về ngành học cùng giảng viên RMIT',
    'Activities_Satisfaction_HCM_Consultation': 'Tư vấn ngành học, học bổng và tuyển sinh',
    'Activities_Satisfaction_HCM_Clubs_Info_Booth': 'Các CLB sinh viên, quầy thông tin dịch vụ & trò chơi sôi động',
    'Activities_Satisfaction_HCM_Performances': 'Các tiết mục biểu diễn từ sinh viên',
    'Activities_Satisfaction_HCM_Alumni_Talk': 'Giao lưu 1-1 cùng cựu sinh viên RMIT',
    'Activities_Satisfaction_HCM_Student_Talk': 'Giao lưu 1-1 cùng sinh viên RMIT',
    'Activities_Satisfaction_HCM_Exhibition': 'Tham quan triển lãm thiết bị âm thanh ánh sáng',
    'Activities_Satisfaction_HCM_Campus_Tour': 'Tour tham quan trường',
    'Activities_Satisfaction_HCM_Academic_Exhibition': 'Triển lãm ngành học & Dự án sinh viên'
}

# Define names for HN activity satisfaction scores
activities_satisfaction_hn_cols = {
    'Activities_Satisfaction_HN_Workshop': 'Lớp học thử',
    'Activities_Satisfaction_HN_Introduction': 'Giới thiệu về RMIT và Trải nghiệm sinh viên RMIT',
    'Activities_Satisfaction_HN_Major_Guidance': 'Hướng nghiệp và Chọn ngành học',
    'Activities_Satisfaction_HN_Parent_Session': 'Kết nối cha mẹ và con',
    'Activities_Satisfaction_HN_Q&A_Session': 'Hỏi đáp về Nhóm ngành Kinh doanh - cùng giảng viên RMIT',
    'Activities_Satisfaction_HN_Academic_Exhibition': 'Triển lãm ngành học & Dự án sinh viên',
    'Activities_Satisfaction_HN_Library_Tour': 'Tour tham quan Thư viện',
    'Activities_Satisfaction_HN_Consultation': 'Tư vấn 1-1 với giảng viên & chuyên viên tuyển sinh về ngành học, hồ sơ, du học và học bổng',
    'Activities_Satisfaction_HN_Student_Talk': 'Giao lưu 1-1 cùng sinh viên & quán quân học bổng RMIT',
    'Activities_Satisfaction_HN_Interactive_Booth': 'Các quầy hoạt động tư vấn và tương tác',
    'Activities_Satisfaction_HN_CLubs_Info_Booth': 'Giao lưu các câu lạc bộ sinh viên & thưởng thức các màn trình diễn sống động',
    'Activities_Satisfaction_HN_Alumni_Talk': 'Giao lưu 1-1 cùng cựu sinh viên RMIT',
    'Activities_Satisfaction_HN_Career_Guidance': 'Tư vấn hướng nghiệp cùng chuyên gia Khám phá Dịch vụ Hướng nghiệp & Việc làm'
}

# Helper function to extract and convert numerical scores from strings
def clean_satisfaction_score(score):
    if isinstance(score, str) and score.split('-')[0].strip().isdigit():
        return int(score.split('-')[0].strip())
    return score

all_satisfaction_scores = {}

# Process HCMC satisfaction scores
for col, name in activities_satisfaction_hcm_cols.items():
    if col in survey_data.columns:
        if name not in all_satisfaction_scores:
            all_satisfaction_scores[name] = []
        numeric_scores = survey_data[col].dropna().tolist()
        all_satisfaction_scores[name].extend(numeric_scores)

# Process HN satisfaction scores
for col, name in activities_satisfaction_hn_cols.items():
    if col in survey_data.columns:
        if name not in all_satisfaction_scores:
            all_satisfaction_scores[name] = []
        numeric_scores = survey_data[col].dropna().tolist()
        all_satisfaction_scores[name].extend(numeric_scores)
        
# Calculate the average satisfaction score for each activity
average_satisfaction = {
    activity: np.mean(scores) for activity, scores in all_satisfaction_scores.items() if scores
}

# Create a DataFrame for the average satisfaction and sort it
favored_activities_tabulation = pd.DataFrame(
    list(average_satisfaction.items()), columns=['Activity', 'Average Satisfaction']
).sort_values(by='Average Satisfaction', ascending=False).set_index('Activity')

print(favored_activities_tabulation.fillna(0))
print("-" * 50)

# Tabulation for Top Workshops Attended
print("\n--- Top Workshops Attended Tabulation ---")

workshop_attended_tabulation = pd.DataFrame()
for name, indices in banner_groups.items():
    subset = survey_data.loc[indices]
    
    # Concatenate the workshop names from both cities for the current banner group
    hcm_workshops = subset['Workshop_Attended_HCM_Name'].dropna()
    hn_workshops = subset['Workshop_Attended_HN_Name'].dropna()
    all_workshops = pd.concat([hcm_workshops, hn_workshops], ignore_index=True)

    if not all_workshops.empty:
        # Use value_counts() to get counts and use the original names
        counts = all_workshops.value_counts()
        workshop_attended_tabulation = pd.concat([workshop_attended_tabulation, counts.rename(name)], axis=1)

if 'Total' in workshop_attended_tabulation.columns:
    workshop_attended_tabulation = workshop_attended_tabulation.sort_values(by='Total', ascending=False)
print(workshop_attended_tabulation.fillna(0))
print("-" * 50)

# Most Favored Workshops by Average Satisfaction
print("\n--- Most Favored Workshops by Average Satisfaction ---")
# Create a temporary DataFrame to hold workshop names and their satisfaction scores
all_workshops_and_satisfaction = pd.DataFrame()

# Extract data for HCM
hcm_workshops_data = survey_data[['Workshop_Attended_HCM_Name', 'Workshop_Satisfaction_Overall', 'Workshop_Satisfaction_Content', 'Workshop_Satisfaction_Teaching_Method']].dropna()
hcm_workshops_data = hcm_workshops_data.rename(columns={'Workshop_Attended_HCM_Name': 'Workshop_Name'})
all_workshops_and_satisfaction = pd.concat([all_workshops_and_satisfaction, hcm_workshops_data], ignore_index=True)

# Extract data for HN
hn_workshops_data = survey_data[['Workshop_Attended_HN_Name', 'Workshop_Satisfaction_Overall', 'Workshop_Satisfaction_Content', 'Workshop_Satisfaction_Teaching_Method']].dropna()
hn_workshops_data = hn_workshops_data.rename(columns={'Workshop_Attended_HN_Name': 'Workshop_Name'})
all_workshops_and_satisfaction = pd.concat([all_workshops_and_satisfaction, hn_workshops_data], ignore_index=True)

if not all_workshops_and_satisfaction.empty:
    # Clean the satisfaction columns by applying the new function
    for col in ['Workshop_Satisfaction_Overall', 'Workshop_Satisfaction_Content', 'Workshop_Satisfaction_Teaching_Method']:
        all_workshops_and_satisfaction[col] = all_workshops_and_satisfaction[col].apply(clean_satisfaction_score)

    # Calculate the average of the three satisfaction columns for each row
    all_workshops_and_satisfaction['Average_Satisfaction'] = all_workshops_and_satisfaction[
        ['Workshop_Satisfaction_Overall', 'Workshop_Satisfaction_Content', 'Workshop_Satisfaction_Teaching_Method']
    ].apply(pd.to_numeric, errors='coerce').mean(axis=1)

    # Group by the workshop name and calculate the mean of the new average satisfaction score
    favored_workshops_tabulation = all_workshops_and_satisfaction.groupby('Workshop_Name')['Average_Satisfaction'].mean().sort_values(ascending=False).to_frame()
    favored_workshops_tabulation.rename(columns={'Average_Satisfaction': 'Average Combined Satisfaction'}, inplace=True)
    print(favored_workshops_tabulation.fillna(0))
else:
    print("No workshop satisfaction data to display.")
print("-" * 50)

# Tabulation for Top Impressions Before
print("\n--- Top Impressions Before Tabulation ---")
impressions_before_cols = [
    'Impressions_Before_Facility', 'Impressions_Before_Intl_Standards', 'Impressions_Before_Study_Abroad',
    'Impressions_Before_Practical_Learning', 'Impressions_Before_Difficult',
    'Impressions_Before_Talented_Students', 'Impressions_Before_High_Tuition',
    'Impressions_Before_English_Only', 'Impressions_Before_High_Entry',
    'Impressions_Before_High_Employability', 'Impressions_Before_Strong_Business',
    'Impressions_Before_Strong_Design', 'Impressions_Before_Strong_Engineering',
    'Impressions_Before_Strong_Science', 'Impressions_Before_Strong_Comm'
]

impressions_before_tabulation = pd.DataFrame(index=impressions_before_cols)
for name, indices in banner_groups.items():
    subset = survey_data.loc[indices]
    counts = subset[impressions_before_cols].count()
    impressions_before_tabulation[name] = counts

if 'Total' in impressions_before_tabulation.columns:
    impressions_before_tabulation = impressions_before_tabulation.sort_values(by='Total', ascending=False)
print(impressions_before_tabulation)
print("-" * 50)

# Tabulation for Top Impressions After
print("\n--- Top Impressions After Tabulation ---")
impressions_after_cols = [
    'Impressions_After_Facility', 'Impressions_After_Intl_Standards', 'Impressions_After_Study_Abroad',
    'Impressions_After_Practical_Learning', 'Impressions_After_Difficult',
    'Impressions_After_Talented_Students', 'Impressions_After_High_Tuition',
    'Impressions_After_English_Only', 'Impressions_After_High_Entry',
    'Impressions_After_High_Employability', 'Impressions_After_Strong_Business',
    'Impressions_After_Strong_Design', 'Impressions_After_Strong_Engineering',
    'Impressions_After_Strong_Science', 'Impressions_After_Strong_Comm'
]

impressions_after_tabulation = pd.DataFrame(index=impressions_after_cols)
for name, indices in banner_groups.items():
    subset = survey_data.loc[indices]
    counts = subset[impressions_after_cols].count()
    impressions_after_tabulation[name] = counts

if 'Total' in impressions_after_tabulation.columns:
    impressions_after_tabulation = impressions_after_tabulation.sort_values(by='Total', ascending=False)
print(impressions_after_tabulation)
print("-" * 50)

# Print to Excel file for viewing
with pd.ExcelWriter('survey_data_tabulation.xlsx') as writer:
    hanoi_schools.to_excel(writer, sheet_name='Hanoi schools', index=True)
    hcm_schools.to_excel(writer, sheet_name='HCMC schools', index=True)
    df_combined.to_excel(writer, sheet_name='General info', index=True)
    major_tabulation.to_excel(writer, sheet_name='Top majors', index=True)
    double_degree_majors_tabulation.to_excel(writer, sheet_name='Double Degree majors', index=True)
    activities_tabulation.to_excel(writer, sheet_name='Activities Attended', index=True)
    most_liked_activities.to_excel(writer, sheet_name='Activities Liked', index=True)
    favored_activities_tabulation.to_excel(writer, sheet_name='Activities Rated', index=True)
    workshop_attended_tabulation.to_excel(writer, sheet_name='Workshops Attended', index=True)
    favored_workshops_tabulation.to_excel(writer, sheet_name='Workshops Rated', index=True)
    impressions_before_tabulation.to_excel(writer, sheet_name='Impressions before', index=True)
    impressions_after_tabulation.to_excel(writer, sheet_name='Impressions after', index=True)

# Export to CSV file for Power BI
survey_data.to_csv('cleaned_survey_data.csv', index=False)