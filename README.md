# Attendance Tracker (Python)

A simple Python-based attendance tracking system that stores student attendance in an Excel file and automatically sends email warnings to students and attendance shortage reports to staff when thresholds are crossed.

---
## Features

* Tracks attendance subject-wise
* Stores data in an Excel file (`attendance.xlsx`)
* Sends warning emails when attendance reaches the limit
* Sends shortage reports to staff via email
* Fully CLI-based (runs in terminal)

---
## Project Structure
```bash 
  attendance-tracker/
  │
  ├── tracker.py          # Main application logic
  ├── requirements.txt    # Required Python libraries
  ├── README.md           # Project documentation
  └── attendance.xlsx     # Excel file (must be created manually)
  ```

---
## Prerequisites

Make sure you have the following installed:

* Python 3.8 or higher
* pip (Python package manager)
* A Gmail account with:
   * App Password enabled (recommended)
   * SMTP access allowed

---
## Installation (Local Setup)

### 1. Clone the Repository
```bash
   git clone <your-repo-url>
   cd attendance-tracker
```

### 2. Create a Virtual Environment (Recommended)
```bash
   python -m venv venv
```

Activate it:

**Windows:**
```bash
  venv\Scripts\activate
```

**Linux / macOS:**
```bash
  source venv/bin/activate
```

### 3. Install Dependencies
```bash
  pip install -r requirements.txt
```

---
## Excel File Setup (`attendance.xlsx`)

Create an Excel file at the path specified in the code:
```
D:\attendance.xlsx
```

**Sheet Name:**
```
Sheet1
```

### Required Format

| Column | Description |
|--------|-------------|
| Roll   | Roll Number |
| Email  | Student Email ID |
| CI     | CI Absence Count |
| Python | Python Absence Count |
| DM     | DM Absence Count |

**Example:**

| Roll | Email | CI | Python | DM |
|------|-------|-------|--------|-----|
| 101 | student@gmail.com | 0 | 1 | 0 |

## Email Configuration

Inside `tracker.py`, update the sender email credentials:
```python
from_id = "your_email@gmail.com"
pwd = "your_app_password"
```

⚠️ **Security Note:** Do NOT commit real passwords to GitHub. Use environment variables for production.

---
## How to Run the Project

From the project directory:
```bash
  python tracker.py
```

## How the Program Works

### Step 1: Select Subject
```
1 ---> CI
2 ---> Python
3 ---> DM
```

### Step 2: Enter Number of Absentees
```
no.of.absentees : 2
```

### Step 3: Enter Roll Numbers
```
roll nos : 101 103
```

### Step 4: Automatic Processing

* Attendance count is updated in Excel
* If absences == 2 → Warning email sent
* If absences > 2 →
   * Student gets shortage alert
   * Staff gets roll-number report

### Step 5: Continue or Exit
```
another subject ? 1---->yes 0--->no
```

---
## Core Logic Overview

* `openpyxl` → Reads/writes attendance data
* `smtplib` → Sends emails via Gmail SMTP (Simple Mail Transfer Protocol)
* `check()` → Validates attendance thresholds
* `mailstu()` → Sends emails to students
* `mailstaff()` → Sends reports to staff

---
## Known Limitations

* Uses Excel instead of a database
* Email credentials are hardcoded
* Uses terminal input (no GUI)
* `is` operator used instead of `==` (should be fixed)

---
## Future Improvements

* Replace Excel with SQLite/MySQL
* Add percentage-based attendance calculation
* Secure credentials using `.env`
* Build GUI (Tkinter) or Web App (Flask/FastAPI)
* Add logging and error handling

---
## Acknowledgements

This project was developed as a practical solution for tracking student attendance efficiently. Special thanks to:

* **Python Community** - For comprehensive documentation and libraries
* **openpyxl Contributors** - For making Excel file manipulation seamless
* **Gmail SMTP Service** - For enabling automated email notifications
* **Open Source Community** - For inspiration and best practices in building CLI tools

---
## Contributing

Contributions, issues, and feature requests are welcome! Feel free to check the [issues page](../../issues).

---

**Note:** This is an educational project. For production use, implement proper security measures, use databases, and follow industry best practices.