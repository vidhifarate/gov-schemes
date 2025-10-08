import pandas as pd
# Convert to DataFrame
df = pd.read_csv('schemes.csv')
df = pd.read_csv('schemes.csv', on_bad_lines='skip')



# Save to Excel file
df.to_excel("women_schemes.xlsx", index=False)
schemes = [
    {
        "name": "Savitribai Jyotirao Phule Fellowship For Single Girl Child",
        "age_range": "20-35",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Technology Development And Utilization Programme For Women",
        "age_range": "21-50",
        "caste": "General",
        "residence": "Urban",
        "minority": "Yes",
        "bpl": "No",
        "employment": "Self-employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Indo-French Visiting/Mobility Programme for Women in Science",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Mahila Samman Savings Certificate",
        "age_range": "18-60",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Janani Shishu Suraksha Karyakram",
        "age_range": "18-40",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "Married",
        "gender": "Female"
    },
    {
        "name": "Post Graduate Indira Gandhi Scholarship For Single Girl Child",
        "age_range": "20-30",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "National Award For Senior Citizens (Vayoshreshtha Samman): Iconic Mother",
        "age_range": "60+",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Scholarship Scheme for Girl Children of Jute Mills / MSMEs Workers",
        "age_range": "6-18",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women In Science and Engineering - SCOPE Fellowship",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "CBSE Merit Scholarship Scheme For Single Girl Child",
        "age_range": "15-18",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Internship Programme for Women Students / Scholars / Social Activists / Teachers",
        "age_range": "18-35",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Swami Vivekananda Single Girl Child Fellowship for Research in Social Sciences",
        "age_range": "22-30",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "Unmarried",
        "gender": "Female"
    },
    {
        "name": "AFFDF - Financial Assistance For Treatment Of Serious Diseases To Non Pensioner Ex-Servicemen (All Ranks)/Widows",
        "age_range": "40+",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "Widowed",
        "gender": "Female"
    },
    {
        "name": "Mobility Scheme",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "Married",
        "gender": "Female"
    },
    {
        "name": "SERB - POWER Fellowship",
        "age_range": "30-55",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "WIDUSHI – Women’s Instinct for Developing and Ushering in Scientific Heights & Innovation",
        "age_range": "50+",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women Involvement in Science and Engineering Research (WISER)",
        "age_range": "30-50",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Deen Dayal Upadhyay Grameen Kaushalya Yojana",
        "age_range": "18-35",
        "caste": "General",
        "residence": "Rural",
        "minority": "Yes",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Loan Based Schemes For Safai Karamchari - Education Loan Scheme (ELS)",
        "age_range": "18-30",
        "caste": "SC,OBC",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "SERB - POWER Research Grants",
        "age_range": "30-55",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "RMEWF-Financial Assistance To 100% Disabled Child Of Ex-Servicemen",
        "age_range": "0-60",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "RMEWF-Financial Assistance For Vocational Training Of Widows Of Ex-Servicemen",
        "age_range": "18-60",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "Widowed",
        "gender": "Female"
    },
    {
        "name": "Coir Vikas Yojana-Skill Upgradation and Mahila Coir Yojana",
        "age_range": "18-50",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "No",
        "employment": "Self-employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women Scientist Scheme-COPH",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Biotechnology Career Advancement And Re-orientation (BioCARe) Programme For Women Scientists",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Pradhan Mantri Matru Vandana Yojana",
        "age_range": "18-40",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "Married",
        "gender": "Female"
    },
    {
        "name": "Pragati Scholarship Scheme For Girl Students (Technical Diploma)",
        "age_range": "15-25",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women Scientist Scheme-A",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women Scientist Scheme-B",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Indo-French Postdoctoral Research Programme for Women in Science",
        "age_range": "25-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Surakshit Matritva Aashwasan Yojana",
        "age_range": "18-40",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "Married",
        "gender": "Female"
    },
    {
        "name": "Scheme For Adolescent Girls",
        "age_range": "11-14",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "WISE Fellowship for Ph.D.",
        "age_range": "27-45",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Pragati Scholarship Scheme For Girl Students (Technical Degree)",
        "age_range": "17-25",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women Helpline",
        "age_range": "18-60",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "WISE Post-Doctoral Fellowship",
        "age_range": "27-60",
        "caste": "General",
        "residence": "Urban",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Mukhyamantri - Majhi Ladki Bahin Yojana",
        "age_range": "11-20",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Janani Suraksha Yojana (JSY)",
        "age_range": "19-30",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Kanyadan Yojana (Vijabhaj)",
        "age_range": "19-30",
        "caste": "SC",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "Married",
        "gender": "Female"
    },
    {
        "name": "Savitribai Phule Scholarship For V.J.N.T. And S.B.C. Girl Students Studying In 5th To 7th Standard",
        "age_range": "10-14",
        "caste": "OBC",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "Unmarried",
        "gender": "Female"
    },
    {
        "name": "Homes For Intellectually Impaired Persons",
        "age_range": "0-60",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Award Of Stipend To VJNT And SBC Students Studying In ITI",
        "age_range": "0-60",
        "caste": "OBC",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Stipends To Trainees In Industrial Training Institute",
        "age_range": "0-60",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Bhausaheb Fundkar Falbag Lagvad Scheme",
        "age_range": "0-60",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Educational Assistance for Degree Course",
        "age_range": "17-25",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "Unmarried",
        "gender": "Female"
    },
    {
        "name": "Educational Assistance to the Children of the Registered Worker Studying in 11th and 12th Standard",
        "age_range": "15-18",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "Unmarried",
        "gender": "Female"
    },
    {
        "name": "Vocational Training For VJNT And SBC Candidates Studying In Government Industrial Training Institute",
        "age_range": "16-30",
        "caste": "OBC",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Grant In Aid To Old Age Home",
        "age_range": "60+",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Maintenance Allowance To Backward Class Students Under Training In Sainik Schools",
        "age_range": "11-18",
        "caste": "OBC,SC,ST",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Student",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Financial Assistance To Disabled For Self Employment",
        "age_range": "18-60",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Pradhan Mantri Ujjwala Yojana",
        "age_range": "0-60",
        "caste": "General",
        "residence": "Rural",
        "minority": "No",
        "bpl": "Yes",
        "employment": "All",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Indira Gandhi National Widow Pension Scheme",
        "age_range": "40+",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "Widowed",
        "gender": "Female"
    },
    {
        "name": "RMEWF-Financial Assistance For Ex-Servicemen In Penury",
        "age_range": "0-60",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "Yes",
        "employment": "Unemployed",
        "marital": "All",
        "gender": "Female"
    },
    {
        "name": "Women In Science and Engineering-Societal Challenges with Opportunities Fellowship",
        "age_range": "25-40",
        "caste": "General",
        "residence": "All",
        "minority": "No",
        "bpl": "No",
        "employment": "Employed",
        "marital": "All",
        "gender": "Female"
    }
]


print("✅ Excel file 'women_schemes.xlsx' has been created successfully!")
