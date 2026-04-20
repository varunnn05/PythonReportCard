import pandas as pd
from docx import Document
import os


# Convert values safely (handles AB, empty, strings)
def to_int(value):
    try:
        return int(value)
    except:
        return 0


# Grade calculation
def grade(m):
    if m >= 37:
        return "A1"
    elif m >= 33:
        return "A2"
    elif m >= 29:
        return "B1"
    elif m >= 25:
        return "B2"
    elif m >= 21:
        return "C1"
    elif m >= 17:
        return "C2"
    elif m >= 13:
        return "D"
    else:
        return "E"


# Load CSV
df = pd.read_csv("sample_student_data.csv")
print(df)
print('=====')

# Create reports folder if not present
os.makedirs("reports", exist_ok=True)


for index, row in df.iterrows():

    # Safe subject marks
    english = to_int(row["English"])
    accounts = to_int(row["Accounts"])
    economics = to_int(row["Economics"])
    business = to_int(row["Business_Studies"])

    optional_subject = ""
    optional_marks = 0

    if "Physical_Education" in df.columns and pd.notna(row["Physical_Education"]):
        optional_subject = "Physical Education"
        optional_marks = to_int(row["Physical_Education"])

    elif "Informatics_Practices" in df.columns and pd.notna(row["Informatics_Practices"]):
        optional_subject = "Informatics Practices"
        optional_marks = to_int(row["Informatics_Practices"])


    # Calculations
    total = english + accounts + economics + business + optional_marks
    percentage = (total / 200) * 100

    grades = {
        "english_grade": grade(english),
        "accounts_grade": grade(accounts),
        "economics_grade": grade(economics),
        "business_grade": grade(business),
        "optional_grade": grade(optional_marks),
    }

    overall_grade = grade(total / 5)


    # Placeholder replacements
    replacements = {
        "{{name}}": str(row["Name"]),
        "{{dob}}": str(row["DOB"]),
        "{{std}}": str(row["Std"]),
        "{{roll}}": str(row["Roll_No"]),
        "{{gr}}": str(row["GR_No"]),

        "{{english}}": str(english),
        "{{accounts}}": str(accounts),
        "{{economics}}": str(economics),
        "{{business}}": str(business),

        "{{optional_subject}}": optional_subject,
        "{{optional_marks}}": str(optional_marks),

        "{{english_grade}}": grades["english_grade"],
        "{{accounts_grade}}": grades["accounts_grade"],
        "{{economics_grade}}": grades["economics_grade"],
        "{{business_grade}}": grades["business_grade"],
        "{{optional_grade}}": grades["optional_grade"],

        "{{total}}": str(total),
        "{{percentage}}": f"{percentage:.2f}%",
        "{{overall_grade}}": overall_grade
    }


    # Load template
    doc = Document("template.docx")

    # Replace text in paragraphs
    for p in doc.paragraphs:
        for key, val in replacements.items():
            if key in p.text:
                p.text = p.text.replace(key, val)

    # Replace text inside tables
    for table in doc.tables:
        for row_cells in table.rows:
            for cell in row_cells.cells:
                for key, val in replacements.items():
                    if key in cell.text:
                        cell.text = cell.text.replace(key, val)

    # Save file
    filename = f"reports/{row['Roll_No']}_{row['Name'].replace(' ','_')}.docx"
    doc.save(filename)

    print("Generated:", filename)


print("\nAll reports generated successfully.")