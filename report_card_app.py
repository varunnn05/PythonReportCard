import pandas as pd
from docx import Document
import os
import tkinter as tk
from tkinter import filedialog, messagebox

# safe conversion
def to_int(value):
    try:
        return int(value)
    except:
        return 0

# grade logic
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

def generate_reports(csv_path, template_path):

    df = pd.read_csv(csv_path)

    os.makedirs("reports", exist_ok=True)

    for index, row in df.iterrows():

        english = to_int(row["English"])
        accounts = to_int(row["Accounts"])
        economics = to_int(row["Economics"])
        business = to_int(row["Business_Studies"])

        optional_subject = ""
        optional_marks = 0

        if pd.notna(row.get("Physical_Education")):
            optional_subject = "Physical Education"
            optional_marks = to_int(row["Physical_Education"])

        elif pd.notna(row.get("Informatics_Practices")):
            optional_subject = "Informatics Practices"
            optional_marks = to_int(row["Informatics_Practices"])

        total = english + accounts + economics + business + optional_marks
        percentage = (total / 200) * 100

        replacements = {
            "{{name}}": row["Name"],
            "{{dob}}": row["DOB"],
            "{{std}}": row["Std"],
            "{{roll}}": str(row["Roll_No"]),
            "{{gr}}": str(row["GR_No"]),

            "{{english}}": str(english),
            "{{accounts}}": str(accounts),
            "{{economics}}": str(economics),
            "{{business}}": str(business),

            "{{optional_subject}}": optional_subject,
            "{{optional_marks}}": str(optional_marks),

            "{{english_grade}}": grade(english),
            "{{accounts_grade}}": grade(accounts),
            "{{economics_grade}}": grade(economics),
            "{{business_grade}}": grade(business),
            "{{optional_grade}}": grade(optional_marks),

            "{{total}}": str(total),
            "{{percentage}}": f"{percentage:.2f}%",
            "{{overall_grade}}": grade(total/5)
        }

        doc = Document(template_path)

        for p in doc.paragraphs:
            for key, val in replacements.items():
                if key in p.text:
                    p.text = p.text.replace(key, val)

        for table in doc.tables:
            for row_cells in table.rows:
                for cell in row_cells.cells:
                    for key, val in replacements.items():
                        if key in cell.text:
                            cell.text = cell.text.replace(key, val)

        filename = f"reports/{row['Roll_No']}_{row['Name'].replace(' ','_')}.docx"
        doc.save(filename)

def browse_csv():
    file = filedialog.askopenfilename(filetypes=[("CSV Files","*.csv")])
    csv_entry.delete(0, tk.END)
    csv_entry.insert(0, file)

def browse_template():
    file = filedialog.askopenfilename(filetypes=[("Word Files","*.docx")])
    template_entry.delete(0, tk.END)
    template_entry.insert(0, file)

def start_generation():
    csv_path = csv_entry.get()
    template_path = template_entry.get()

    if not csv_path or not template_path:
        messagebox.showerror("Error","Please select CSV and Template files")
        return

    generate_reports(csv_path, template_path)
    messagebox.showinfo("Success","Report cards generated successfully!")

# GUI window
root = tk.Tk()
root.title("Report Card Generator")
root.geometry("500x250")

tk.Label(root,text="CSV File").pack()
csv_entry = tk.Entry(root,width=50)
csv_entry.pack()

tk.Button(root,text="Browse CSV",command=browse_csv).pack()

tk.Label(root,text="Template File").pack()
template_entry = tk.Entry(root,width=50)
template_entry.pack()

tk.Button(root,text="Browse Template",command=browse_template).pack()

tk.Button(root,text="Generate Reports",bg="green",fg="white",command=start_generation).pack(pady=20)

root.mainloop()