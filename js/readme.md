# 🎓 Automated Certificate Generator & Emailer

An automated Node.js tool to dynamically populate participant details into a Microsoft PowerPoint (`.pptx`) certificate template, convert the generated certificate to a PDF, and email it directly to participants with individual attachments using Gmail SMTP.

---

## 🛠️ Prerequisites

Before running this project, ensure you have the following installed on your machine:

1. **Node.js** (v14 or higher)
2. **Microsoft PowerPoint** (Required on Windows for converting `.pptx` to `.pdf` via native COM)
3. **Gmail App Password** (16-character passkey for sending emails securely via SMTP)

---

## 📂 Project Structure

Place all your project files in the same directory:

```text
├── CERTIFICATE_TEMPLATE.pptx   # PowerPoint certificate template with placeholders
├── R&D Details.xlsx            # Excel file containing participant details
├── index.js                    # Main Node.js script
├── package.json                # Project dependencies
└── README.md                   # Project documentation

```

---

## 📋 File Requirements

### 1. Excel Spreadsheet (`R&D Details.xlsx`)

Ensure your Excel file contains a header row at Row 1 with the exact following column names:

* `Full Name`
* `Email Address`

### 2. PowerPoint Template (`CERTIFICATE_TEMPLATE.pptx`)

Place text placeholders inside your PowerPoint slide where you want participant data to appear:

* `{{PARTICIPANT NAME}}` or `[[PARTICIPANT NAME]]`
* `{{EVENT NAME}}` or `[[EVENT NAME]]`
* `{{DATE}}` or `[[DATE]]`

> **Note:** When creating placeholders in PowerPoint, type the text (e.g., `{{PARTICIPANT NAME}}`) in one continuous session so PowerPoint does not break the placeholder into separate XML tags internally.

---

## 🚀 Installation & Setup

### Step 1: Install Node.js Dependencies

Open PowerShell or your terminal in the project directory and run:

```bash
npm install exceljs nodemailer pizzip

```

### Step 2: Configure Settings in `index.js`

Open `index.js` and update the configuration section with your sender details and event information:

```javascript
const SENDER_EMAIL = 'recruitmentrd6@gmail.com';
const SENDER_PASSWORD = 'your-16-char-app-password'; // Gmail App Password

const EVENT_NAME = 'R&D EXPO';
const EVENT_DATE = '03 August 2026';

```

---

## 💻 How to Run

Execute the automation script via Node.js:

```bash
node index.js

```

### 🔄 Execution Flow

1. Reads participant details from `R&D Details.xlsx`.
2. Replaces placeholders in `CERTIFICATE_TEMPLATE.pptx` for each participant.
3. Saves a temporary `.pptx` file.
4. Uses Windows PowerShell COM object to convert `.pptx` into a `.pdf` file.
5. Sends an email to the participant with the PDF certificate attached.
6. Automatically cleans up temporary files (`Temp_Cert_*.pptx` and `Certificate_*.pdf`).