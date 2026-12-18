# Marks Analytics Pro

A local-first student marks dashboard built with Flask, SQLite, HTML, CSS and JavaScript.

## Requirements
- Windows 10/11
- Python 3.10 or newer
- VS Code (recommended)

## Run in VS Code
1. Extract this ZIP.
2. Open the `marks_analytics_pro` folder in VS Code.
3. Open Terminal → New Terminal.
4. Run:

   ```bash
   py -m venv .venv
   .venv\Scripts\activate
   pip install -r requirements.txt
   python app.py
   ```

5. Open `http://127.0.0.1:5000`.

## First login
- Username: `admin`
- Password: `Admin@123`

Immediately change the password using the Settings button in the dashboard. This starter project is intended for local learning. Before public deployment, set a strong `SECRET_KEY`, disable debug mode, add CSRF protection, HTTPS, backups and proper production hosting.

## Excel / CSV import format
Required columns:
`name, roll_number, subject, marks`

Optional columns:
`branch, semester, max_marks`

Each subject is a separate row. Repeat the student's name and roll number for each subject. If a roll number already exists, its student record and marks are updated by the import.

Use the dashboard's **Download Excel Template** button to get a ready-made example. Remove the example rows before importing your own data.

## Features
- Add, edit and delete student records
- Multiple subjects per student
- Automatic total, percentage, grade and pass-status calculation
- Sorting and search
- Dynamic bar, doughnut, line and radar charts
- Excel/CSV import and Excel export
- PDF print report via browser print dialog
- Dark/light mode, blue/violet/green/rose color themes, and custom accent color selection
- SQLite storage

## Important
The default grade thresholds are in `grade()` in `app.py`. The pass threshold is 33%. Adjust them to match your institution's rules.
