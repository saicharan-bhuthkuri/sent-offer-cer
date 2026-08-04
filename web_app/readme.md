# Trinity College R&D Cell Web Portal

A secure, local-running Python web application built for the Research & Development (R&D) Cell at **Trinity College of Engineering & Technology (Autonomous), Peddapalli**. It provides:
1. A **Public Student Registration Form** allowing students to apply for Participation Certificates or Coordinator Offer Letters.
2. A **Light Theme Admin Dashboard** featuring left sidebar navigation, real-time search/filters, dynamic event presetting, and editable Reference Numbers.
3. An **Automated PDF Generator & Emailer** powered by Microsoft PowerPoint COM APIs and secure Gmail SMTP.

---

## 🛠️ Features

- **Separate Application Forms**: Two completely separate public forms (Certificates & Offer Letters) switchable via header tabs.
- **Admin Event Presets**: Admin configures the active Event Name and Date once in the dashboard. Student registration forms load these settings dynamically to eliminate typing mistakes.
- **Automatic Reference Numbers**: Offers table automatically generates sequentially incremented reference numbers (e.g. `R&D/COORD/OFFER/2026-2027/001`) if left blank, editable by the admin.
- **Thread-Safe COM Automation**: Implements concurrency locks and STA COM initialization to allow safe document generation in a multi-threaded web server environment.
- **JWT-Protected Dashboard**: Secure session authentication utilizing JSON Web Tokens (JWT) for admin actions.

---

## 📂 Directory Structure

```text
web_app/
├── backend/
│   ├── main.py             # FastAPI REST endpoints & static server
│   ├── database.py         # Turso database client (libsql)
│   ├── auth.py             # Password hashing (PBKDF2) & JWT helpers
│   ├── reset_admin.py      # Admin credentials utility script
│   ├── document_service.py # PowerPoint template replacement & COM PDF conversion
│   └── test_app.py         # Local system integration test script
│
├── frontend/
│   ├── css/
│   │   └── style.css       # Unified premium Light Theme CSS
│   ├── js/
│   │   ├── app.js          # Student form switcher & validation handlers
│   │   └── admin.js        # Admin tab toggling, filter rendering & action triggers
│   ├── index.html          # Public student application SPA
│   └── admin.html          # Administrative dashboard portal
│
├── .env                    # Local environment config variables
└── readme.md               # Web Portal documentation
```

---

## 📋 System Prerequisites

Because the backend automates PowerPoint to print PDF documents locally:
1. **Windows OS** is required.
2. **Microsoft PowerPoint** must be installed locally.
3. **Python 3.8+** installed.

---

## ⚙️ Setup & Installation

### 1. Install Dependencies
Run the following command in command prompt / PowerShell:
```bash
python -m pip install fastapi uvicorn python-pptx comtypes pandas openpyxl python-dotenv pyjwt
```

### 2. Configure Environment Variables (`.env`)
Create or edit the `.env` file in the `web_app/` directory:
```env
# Database Settings
TURSO_URL=libsql://email-senter-saicharan-bhuthkuri.aws-ap-south-1.turso.io
TURSO_TOKEN=[YOUR_TURSO_JWT_TOKEN]

# Email Settings (Gmail SMTP)
SENDER_EMAIL=recruitmentrd6@gmail.com
SENDER_PASSWORD=[YOUR_GMAIL_16_CHAR_APP_PASSWORD]

# Authentication Settings
JWT_SECRET=[YOUR_RANDOM_JWT_SECRET_STRING]
ACCESS_TOKEN_EXPIRE_MINUTES=120

# Original Document Templates Absolute Paths
CERTIFICATE_TEMPLATE_PATH=c:\Users\bhuth\Downloads\New folder (2)\Certificate\CERTIFICATE_TEMPLATE.pptx
OFFER_TEMPLATE_PATH=c:\Users\bhuth\Downloads\New folder (2)\Offerletter\OFFER LETTER (1).pptx
```

### 3. Reset/Create Admin Credentials
To seed or update the admin account `charan`'s password, run:
```bash
python backend/reset_admin.py charan <your_desired_password>
```

---

## 🚀 Execution Instructions

### 1. Start the Server
Run uvicorn to host the portal locally on port `8000`:
```bash
python -m uvicorn backend.main:app --host 127.0.0.1 --port 8000
```

### 2. Access the Public Forms
Open your browser and navigate to:
👉 **[http://127.0.0.1:8000/](http://127.0.0.1:8000/)**

### 3. Access the Admin Dashboard
Open your browser and navigate to:
👉 **[http://127.0.0.1:8000/admin](http://127.0.0.1:8000/admin)**
Log in using username `charan` and the password configured in step 3.

---

## 🧪 Integration Testing
To run the automated test suite confirming password hashing, Turso connectivity, and PowerPoint COM PDF printing:
```bash
python backend/test_app.py
```
