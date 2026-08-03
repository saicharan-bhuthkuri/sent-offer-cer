# 📄 Bulk Offer Letter Generator & Automated Emailer

An end-to-end automation tool built for the **Research & Development (R&D) Cell** at **Trinity College of Engineering & Technology (Autonomous), Peddapalli**.

This system automatically reads student volunteer data from an Excel file, customizes a PowerPoint offer letter template with dynamic student details, exports each offer letter as a PDF document, and emails it directly to the recipient as an attachment.

---

## 📑 Table of Contents

* [Overview](https://www.google.com/search?q=%23-overview)
* [System Requirements](https://www.google.com/search?q=%23-system-requirements)
* [Project File Structure](https://www.google.com/search?q=%23-project-file-structure)
* [How It Works](https://www.google.com/search?q=%23-how-it-works)
* [Data & Template Mapping](https://www.google.com/search?q=%23-data--template-mapping)
* [Setup & Installation](https://www.google.com/search?q=%23-setup--installation)
* [Google App Password Configuration](https://www.google.com/search?q=%23-google-app-password-configuration)
* [Usage](https://www.google.com/search?q=%23-usage)
* [Troubleshooting](https://www.google.com/search?q=%23-troubleshooting)

---

## 🛡️ Overview

Manually typing, exporting, and emailing individual appointment letters for dozens of students is time-consuming and error-prone. This script automates the entire pipeline:

1. **Parses Recipient Data:** Reads rows directly from the Google Form response Excel sheet.
2. **Populates Presentation Templates:** Replaces placeholder tags inside PowerPoint slides without breaking slide formatting.
3. **Generates PDF Attachments:** Converts individual slides into official PDF documents via MS PowerPoint COM automation.
4. **Dispatches Automated Emails:** Uses Gmail SMTP to deliver individual emails with custom body text and PDF attachments.

---

## 💻 System Requirements

* **Operating System:** Windows 10 / Windows 11 *(Required for `comtypes` MS PowerPoint COM interface)*
* **Software:** Microsoft PowerPoint installed
* **Python Environment:** Python 3.10+ (Added to Windows `PATH`)

---

## 📁 Project File Structure

Ensure all project files are stored in the same working folder:

```text
Directory: C:\Users\<Username>\Downloads\New folder (2)\
│
├── Marked_R&D_Volunteers_Registration_Details-v3.xlsx  # Recipient Excel sheet
├── OFFER LETTER (1).pptx                                # PowerPoint slide template
├── send_offers.py                                       # Main Python automation script
└── README.md                                            # Project documentation

```

---

## 🔄 How It Works

```
┌────────────────────────────────┐
│  Excel File (.xlsx)            │
│  - Student Name, Email, Dept   │
└───────────────┬────────────────┘
                │
                ▼
┌────────────────────────────────┐
│  PowerPoint Template (.pptx)  │
│  - Replaces {{Placeholders}}   │
└───────────────┬────────────────┘
                │
                ▼
┌────────────────────────────────┐
│  MS PowerPoint COM Engine      │
│  - Converts PPTX -> PDF        │
└───────────────┬────────────────┘
                │
                ▼
┌────────────────────────────────┐
│  Gmail SMTP (SSL Port 465)     │
│  - Sends Email + Attached PDF  │
└────────────────────────────────┘

```

---

## 📊 Data & Template Mapping

The script dynamically matches columns from `Marked_R&D_Volunteers_Registration_Details-v3.xlsx` to the placeholders in `OFFER LETTER (1).pptx`[cite: 2]:

| Excel Column Header | Target PPTX Placeholder | Sample Processed Value |
| --- | --- | --- |
| `R&D/COORD/OFFER/2026-2027/001` | `{{R&D/COORD/OFFER/2026-2027/001}}` | `R&D/COORD/OFFER/2026-2027/001` |
| *Auto-generated date* | `{{Data}}` | `01-08-2026` |
| `Full Name` | `{{Student Name}}` | `Saniya` |
| `Year & Branch` | `{{Year & Branch}}` | `2rd & AI&ML` |
| `Department Name` | `{{Department Name}}` | `Artificial Intelligence and Machine Learning` |
| `Email Address` | *(Recipient Email)* | `saniyaues23@gmail.com` |

---

## 📥 Setup & Installation

### 1. Install Required Python Packages

Open PowerShell or Command Prompt in your working folder and execute:

```powershell
python -m pip install pandas python-pptx comtypes openpyxl

```

#### Package Breakdown:

* **`pandas`**: Excel spreadsheet data reading and column manipulation.
* **`openpyxl`**: Underlying engine used by `pandas` to open `.xlsx` spreadsheets.
* **`python-pptx`**: Modifies text frames and slide paragraphs in PowerPoint templates.
* **`comtypes`**: Bridges Python with Microsoft Office installed on Windows to export slides to PDF.

---

## 🔑 Google App Password Configuration

Because Google blocks direct password access for third-party scripts, you must generate a **16-character App Password**:

1. Go to your **[Google Account Security Settings](https://myaccount.google.com/security)**.
2. Ensure **2-Step Verification** is turned **ON**.
3. Search for **App Passwords** (or visit `[https://myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords)`).
4. Type an App Name (e.g., `Python Offer Generator`) and click **Create**.
5. Copy the 16-character code generated on screen (e.g., `abcd efgh ijkl mnop`).
6. Update lines 15–16 in `send_offers.py`:

```python
SENDER_EMAIL = "SAICHARANBHUTHKURI468@GMAIL.COM"
SENDER_PASSWORD = "gtuhlvdyrygvvmbb"  # Paste your 16-character App Password

```

---

## 🚀 Usage

Execute the script from your terminal:

```powershell
python send_offers.py

```

### Expected Output Log:

```text
[1/12] Processing offer for: Saniya...
 Successfully sent offer letter to saniyaues23@gmail.com
[2/12] Processing offer for: Gattu kiran kumar...
 Successfully sent offer letter to gattukiran2006@gmail.com
...
[12/12] Processing offer for: chitti sai harshith reddy...
 Successfully sent offer letter to chittisaiharshithreddy9032@gmail.com

```

---

## 🛠️ Troubleshooting

### 1. `ModuleNotFoundError: No module named 'openpyxl'`

* **Cause:** `pandas` requires `openpyxl` to process Excel files.
* **Fix:** Run `python -m pip install openpyxl`.

### 2. `KeyError: 'Branch '`

* **Cause:** Leading or trailing whitespace in Excel sheet headers.
* **Fix:** `send_offers.py` automatically runs `df.columns = df.columns.str.strip()` to strip extra spaces.

### 3. `comtypes` / PowerPoint Errors

* **Cause:** MS PowerPoint is not installed or another PowerPoint window is unresponsive.
* **Fix:** Close all open PowerPoint instances in Windows Task Manager and re-run the script.