# R&D Automation Suite – Trinity College of Engineering & Technology

An automated Python toolset designed for the R&D Cell at **Trinity College of Engineering & Technology (Autonomous), Peddapalli** to generate and dispatch personalized **Certificates of Participation** and **Student Coordinator Offer Letters** directly to recipients via email.

---

## 🛠️ Features

* **Dynamic Data Insertion**: Reads Excel metadata using `pandas` and substitutes double-curly (`{{...}}`) and single-bracket (`[...]`) placeholders in PowerPoint templates.
* **Format & Typography Preservation**: Modifies shape runs directly to retain original font families, styling, colors, and specific line-wrapping behavior.
* **PPTX-to-PDF Conversion**: Utilizes Microsoft PowerPoint COM automation (`comtypes`) for native PDF conversion.
* **Automated SMTP Email Dispatch**: Secures a connection with Gmail SMTP (`smtp.gmail.com:465`) to email personalized documents as PDF attachments.
* **Automatic File Cleanup**: Purges intermediate PowerPoint presentations and converted PDF files upon completion.

---

## 📂 Project Directory Structure

```text
.
├── Certificate/
│   ├── CERTIFICATE_TEMPLATE.pptx                      # Certificate PPTX template
│   ├── R&D Details.xlsx                               # Participant data source
│   ├── send_cer.py                                    # Certificate dispatch script
│   └── readme.md                                      # Project documentation
│
└── Offerletter/
    ├── OFFER LETTER (1).pptx                          # Offer letter PPTX template
    ├── Marked_R&D_Volunteers_Registration_Details-v3.xlsx  # Student volunteer data source
    ├── send_offers.py                                 # Offer letter dispatch script
    └── readme.md                                      # Project documentation

```

---

## 📋 Prerequisites & Installation

### 1. System Requirements

* **Windows OS** (required to run `comtypes.client` for Microsoft PowerPoint COM API automation).
* **Microsoft PowerPoint** installed locally.
* **Python 3.8+** installed.

### 2. Python Dependencies

Install required packages using `pip`:

```bash
pip install pandas python-pptx comtypes openpyxl

```

---

## ⚙️ Module Configuration & Setup

### 1. Module 1: Certificate Generator (`Certificate/`)

#### Data File Requirements (`Certificate/R&D Details.xlsx`)

The spreadsheet must contain the following headers:

| Full Name | Email Address |
| --- | --- |
| John Doe | john.doe@example.com |
| Jane Smith | jane.smith@example.com |

#### PPTX Placeholders (`CERTIFICATE_TEMPLATE.pptx`)

* `{{PARTICIPANT NAME}}` or `[PARTICIPANT NAME]`
* `{{EVENT NAME}}` or `[EVENT NAME]`
* `{{DATE}}` or `[DATE]`

---

### 2. Module 2: Offer Letter Generator (`Offerletter/`)

#### Data File Requirements (`Offerletter/Marked_R&D_Volunteers_Registration_Details-v3.xlsx`)

The spreadsheet must contain the following headers:

| Full Name | Email Address | R&D/COORD/OFFER/2026-2027/001 | Year & Branch | Department Name |
| --- | --- | --- | --- | --- |
| Rahul Sharma | rahul@example.com | R&D/COORD/OFFER/2026-2027/012 | III B.Tech CSE | Computer Science & Engineering |

#### PPTX Placeholders (`OFFER LETTER (1).pptx`)

* `{{R&D/COORD/OFFER/2026-2027/001}}` or `R&D/COORD/OFFER/2026-2027/001`
* `{{Data}}` or `{{Date}}`
* `{{Student Name}}` or `[Student Name]`
* `{{Year & Branch}}` or `[Year & Branch]`
* `{{Department Name}}` or `[Department Name]`

---

## 🔑 Authentication Settings

Both `send_cer.py` and `send_offers.py` connect using Gmail SMTP credentials:

```python
SENDER_EMAIL = "recruitmentrd6@gmail.com"
SENDER_PASSWORD = "kohmtlqkeezrbewz"  # 16-character Gmail App Password

```

> **Security Note**: Ensure `SENDER_PASSWORD` uses a generated 16-character **Google App Password** (Google Account -> Security -> 2-Step Verification -> App Passwords).

---

## 🚀 Execution Instructions

Navigate to the target directory and run the respective Python script:

### Generate and Email Certificates

```bash
cd Certificate
python send_cer.py

```

### Generate and Email Offer Letters

```bash
cd Offerletter
python send_offers.py

```