# Student Evaluation Sheet Automation

A Python-based automation system that generates personalized student evaluation sheets from an Excel file, converts them to PDF, and automatically emails them to students. The application also maintains logs and saves sent emails using IMAP for record keeping.

---

## Features

- Read student details and marks from an Excel spreadsheet.
- Generate personalized evaluation sheets using a Microsoft Word template.
- Replace placeholders with student-specific information.
- Convert generated DOCX files into PDF format.
- Automatically send evaluation PDFs via email.
- Save sent emails to the Sent folder using IMAP.
- Skip invalid or discontinued student records.
- Generate detailed logs for successful and failed operations.

---

## Technologies Used

- Python 3.x
- Pandas
- python-docx
- pywin32
- smtplib
- imaplib
- python-dotenv
- openpyxl

---

## Project Structure

```
evaluation-automation/
│
├── main.py
├── config.py
├── requirements.txt
├── README.md
├── .gitignore
├── .env.example
│
├── data/
│   └── students.xlsx
│
├── template/
│   └── evaluation_template.docx
│
├── output/
│   ├── *.docx
│   └── *.pdf
│
└── logs/
    └── error_log.txt
```

---

## Installation

### 1. Clone the Repository

```bash
git clone https://github.com/yourusername/student-evaluation-automation.git
cd student-evaluation-automation
```

### 2. Install Required Packages

```bash
pip install -r requirements.txt
```

---

## Environment Variables

Create a `.env` file in the project root.

Example:

```env
EMAIL=your_email@example.com
EMAIL_PASSWORD=your_password

SMTP_HOST=smtp.hostinger.com
SMTP_PORT=465

IMAP_HOST=imap.hostinger.com
```

> **Note:** Never upload your `.env` file to GitHub.

---

## Input Files

### Excel File

The Excel file should contain:

| Column | Description |
|--------|-------------|
| A | Student Name |
| B | Email Address |
| C | Marks 1 |
| D | Marks 2 |
| E | Marks 3 |
| F | Marks 4 |
| G | Total Marks |

---

### Word Template

The Word template should include the following placeholders:

```
{{StudentName}}
{{Marks1}}
{{Marks2}}
{{Marks3}}
{{Marks4}}
{{Total}}
```

These placeholders will automatically be replaced with the corresponding student information.

---

## How It Works

1. Reads student data from the Excel file.
2. Validates student names and email addresses.
3. Replaces placeholders in the Word template.
4. Generates personalized DOCX files.
5. Converts DOCX files to PDF.
6. Sends the PDF via email.
7. Saves the sent email to the IMAP Sent folder.
8. Logs all successful, skipped, and failed operations.

---

## Output

For each student, the application generates:

- Personalized DOCX evaluation sheet
- PDF evaluation sheet
- Email sent confirmation
- Log entry

---

## Requirements

- Python 3.9 or above
- Microsoft Word (required for PDF conversion using pywin32)
- Internet connection for email delivery
- SMTP and IMAP email access enabled

---

## Security

This project uses environment variables to securely manage email credentials.

Sensitive information such as:

- Email passwords
- API keys
- Personal file paths

should **never** be committed to GitHub.

---

## Future Enhancements

- GUI using Tkinter or PyQt
- Support for multiple evaluation templates
- Bulk email scheduling
- Email tracking
- Progress bar
- Cross-platform PDF conversion
- Database integration
- Dashboard for monitoring email status

---

## Author

**Disha J Y**

Bachelor of Engineering (Electronics and Communication Engineering)

Python | IoT | Automation | Embedded Systems

---

## License

This project is intended for educational and automation purposes. Feel free to modify and use it for learning or institutional workflows.