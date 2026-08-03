# Certificate Generator & Automated Email Dispatcher

An automated Python tool designed for **Trinity College of Engineering & Technology** to generate customized certificates of participation from a PowerPoint template and automatically deliver them via email as PDF attachments based on an Excel recipient list.

---

## 🛠️ Features

* **Excel Data Processing**: Reads participant details dynamically using `pandas`.
* **Dynamic PPTX Formatting**: Replaces double-curly (`{{...}}`) and bracketed (`[...]`) placeholders in PowerPoint templates while preserving native typography, colors, and line wraps.
* **PPTX to PDF Conversion**: Uses Microsoft PowerPoint COM automation (`comtypes`) for high-fidelity PDF output.
* **Secure Bulk Emailing**: Connects securely via Gmail SMTP SSL to dispatch personalized emails with generated PDF attachments.
* **Auto-Cleanup**: Removes temporary presentation files and temporary PDFs after successful email dispatch.

---

## 📋 Prerequisites

### 1. Software Requirements

* **Windows OS** (required for `comtypes` to interface with Microsoft PowerPoint COM API).
* **Microsoft PowerPoint** installed locally.
* **Python 3.8+** installed.

### 2. Python Packages

Install all required libraries using `pip`:

```bash
pip install pandas python-pptx comtypes openpyxl

```

---

## 📁 File Structure Setup

Place all files in the same working directory:

```text
├── CERTIFICATE_TEMPLATE.pptx  # PowerPoint certificate template
├── R&D Details.xlsx           # Excel sheet containing participant details
├── main.py                    # The Python script
└── README.md                  # Project documentation

```

---

## 📊 Excel Sheet Format (`R&D Details.xlsx`)

The script expects an Excel spreadsheet named `R&D Details.xlsx` with at least two exact column headers:

| Full Name | Email Address |
| --- | --- |
| John Doe | john.doe@example.com |
| Jane Smith | jane.smith@example.com |

> **Note:** Any row missing either the `Full Name` or `Email Address` will be automatically skipped during execution.

---

## 🎨 Presentation Template Setup (`CERTIFICATE_TEMPLATE.pptx`)

Your PowerPoint slide template should include text placeholders matching any of these keys:

* `{{PARTICIPANT NAME}}` or `[PARTICIPANT NAME]`
* `{{EVENT NAME}}` or `[EVENT NAME]`
* `{{DATE}}` or `[DATE]`

---

## ⚙️ Configuration

In `main.py`, verify or update the following configuration variables:

```python
# File Names
EXCEL_FILE = "R&D Details.xlsx"
PPTX_TEMPLATE = "CERTIFICATE_TEMPLATE.pptx"

# Sender Credentials
SENDER_EMAIL = "recruitmentrd6@gmail.com"
SENDER_PASSWORD = "kohmtlqkeezrbewz"  # 16-character Gmail App Password

# Event Details
event_name = "R&D EXPO"
event_date = datetime.now().strftime("%d-%m-%Y")  # Dynamic today's date, or set fixed string

```

> ⚠️ **Important Security Note**: If using Gmail, `SENDER_PASSWORD` must be an **App Password** generated from your Google Account (Security -> 2-Step Verification -> App Passwords), not your personal email password.

---

## 🚀 Usage

Run the main execution script from your terminal or command prompt:

```bash
python main.py

```

### Execution Steps:

1. Opens and reads `R&D Details.xlsx`.
2. Connects to `smtp.gmail.com:465`.
3. Loops through each participant:
* Generates a temporary `.pptx` file with personalized text.
* Converts the `.pptx` file into a PDF.
* Attaches the PDF to a custom email draft.
* Dispatches the email to the participant.
* Deletes temporary files.



