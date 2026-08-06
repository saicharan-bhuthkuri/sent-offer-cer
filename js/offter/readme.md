# 📜 R&D Student Coordinator Offer Letter Automator

An automated Node.js workflow built to parse volunteer details from an Excel spreadsheet, dynamically populate personalized offer letters into a Microsoft PowerPoint (`.pptx`) template, convert the offer letters to PDF via native PowerPoint COM, and dispatch them directly to candidates through Gmail SMTP.

---

## 🚀 Key Features

* **XML-Aware Placeholder Replacement:** Handles complex PowerPoint XML runs, escaped HTML characters (`&` $\rightarrow$ `&amp;`), and split tags seamlessly.
* **Single-Line Formatting Rule:** Automatically injects `wrap="none"` into the PPTX XML for date text boxes to prevent forced text-wrapping (e.g., keeping dates like `06-08-2026` intact on one line).
* **Flexible Column Matching:** Dynamically maps headers even with slight variations in naming (e.g., `Year & Branch`, `Department Name`, `Ref No`).
* **Clean Terminal Progress:** Counts only non-empty, valid rows in Excel for accurate batch status updates (`[1/1]`).
* **Automated PDF Conversion & Cleanup:** Uses native Windows PowerPoint COM for high-fidelity PDF output and cleans up temporary `.pptx` and `.pdf` files after sending emails.

---

## 🛠️ Prerequisites

1. **Node.js** (v14 or higher)
2. **Microsoft PowerPoint** (Installed on Windows for COM PDF conversion)
3. **Gmail App Password** (16-character authentication password for SMTP)

---

## 📁 Required Project Structure

Ensure all files are placed in the same working directory:

```text
├── Marked_R&D_Volunteers_Registration_Details-v3.xlsx   # Excel data source
├── OFFER LETTER (1).pptx                                 # PowerPoint template with placeholders
├── index.js                                              # Main JavaScript automation script
├── package.json                                          # Dependencies
└── README.md                                             # Project documentation

```

---

## 📋 File & Template Requirements

### 1. Excel Spreadsheet (`Marked_R&D_Volunteers_Registration_Details-v3.xlsx`)

Row 1 must contain headers. The script automatically matches variations of these columns:

* **Full Name** (`Full Name`, `Name`, `Student Name`)
* **Email Address** (`Email Address`, `Email`, `Mail ID`)
* **Reference Number** (`R&D/COORD/OFFER/2026-2027/001`, `Ref No`)
* **Year & Branch** (`Year & Branch`, `Year and Branch`, `Branch & Year`)
* **Department Name** (`Department Name`, `Department`, `Branch`)

### 2. PowerPoint Template (`OFFER LETTER (1).pptx`)

Place the following tags inside your template text frames:

* `{{Student Name}}`
* `{{R&D/COORD/OFFER/2026-2027/001}}`
* `{{Year & Branch}}`
* `{{Department Name}}`
* `{{Date}}` or `{{Data}}`

---

## 💻 Installation & Execution

### Step 1: Install Dependencies

Open PowerShell/Command Prompt in your project directory and run:

```bash
npm install exceljs nodemailer pizzip

```

### Step 2: Run the Automation

Execute the Node script:

```bash
node index.js

```