# 📊 Python Report Card Generator

A simple Python-based tool to generate **student report cards automatically** using a **CSV file** and a **Word template (.docx)**.

The program reads student data from a CSV file, replaces placeholders in a Word template, and generates individual report cards for each student.

---

# ✨ Features

* Generate report cards automatically from CSV data
* Uses a customizable Word template
* Supports multiple subjects
* Handles optional subjects
* Generates a separate report for each student
* Simple and lightweight project structure

---

# 📂 Project Structure

```
PythonReportCard
│
├── generate_reports.py        # Logic for generating report cards
├── report_card_app.py         # Main script to run the application
├── template.docx              # Word template for report cards
├── sample_student_data.csv    # Example CSV data
├── student_report_cards.csv   # Actual student data
└── reports/                   # Generated report cards will appear here
```

---

# ⚙️ Requirements

Install Python dependencies before running the project.

```
pip install pandas python-docx
```

Required libraries:

* pandas
* python-docx

---

# 🚀 How to Run the Project

Step 1 — Navigate to the project folder:

```
cd PythonReportCard
```

Step 2 — Run the application:

```
python report_card_app.py
```

Step 3 — The program will:

1. Read the student data from the CSV file
2. Replace placeholders in `template.docx`
3. Generate report cards
4. Save them in the `reports` folder

---

# 📑 CSV Format

Your CSV file should contain columns like this:

```
Name,DOB,Std,Roll_No,GR_No,English,Accounts,Economics,Business_Studies,Physical_Education,Informatics_Practices
```

Example row:

```
Aarav Kulkarni,14/02/2008,XII-B Commerce,1,201,36,34,31,30,38,
```

---

# 🧩 Template Placeholders

Inside `template.docx`, placeholders must be written like this:

```
{{name}}
{{dob}}
{{std}}
{{roll}}
{{gr}}

{{English}}
{{accounts}}
{{economics}}
{{business}}
{{optional_marks}}

{{percentage}}
{{total}}
```

These will automatically be replaced with the corresponding values from the CSV file.

---

# 📁 Output

After running the program, generated report cards will appear in:

```
reports/
```

Each student will have their own report card file.

---

# 🛠 Customization

You can modify:

* the **CSV structure**
* the **Word template design**
* the **subjects included**

without changing the overall system.

---

# 📌 Notes

* Ensure `template.docx` is present in the project directory.
* Ensure the CSV file contains correct column names.
* The `reports` folder must exist before running the program.

---

# 👨‍💻 Author

Project developed using Python to automate school report card generation.
