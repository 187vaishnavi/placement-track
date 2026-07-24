# 🎓 PlaceTrack v2 — Campus Placement Management System

A full-featured campus placement management system built with **Flask + SQLite3 + Tailwind CSS**.

---

## ✨ Features

| Module | Features |
|--------|---------|
| 🔐 **Auth & Roles** | Login/Logout, 3 roles: Admin, TPO, Student |
| 👨‍🎓 **Students** | Full CRUD, skills, projects, internships, resume upload |
| 🏢 **Companies** | Register companies, set min CGPA, eligible branches |
| 📅 **Drives** | Schedule drives, register students, track interview rounds |
| 📊 **Analytics** | Branch-wise stats, company charts, CGPA distribution, trends |
| 📤 **Exports** | CSV, Excel (.xlsx), PDF (per student + all students) |
| 📨 **Email Alerts** | Notify eligible students when a new drive is added |
| 🔍 **Filtering** | Search, filter by branch/status, sort, pagination |

---

## 📁 Project Structure

```
placetrack_v2/
├── app.py                    ← Main Flask app (all routes + DB)
├── requirements.txt          ← Python dependencies
├── placement.db              ← SQLite DB (auto-created)
├── static/
│   └── uploads/
│       └── resumes/          ← Uploaded PDF resumes
└── templates/
    ├── base.html             ← Shared layout (sidebar, topbar)
    ├── login.html            ← Login page
    ├── dashboard.html        ← Dashboard with charts
    ├── students.html         ← Students list with pagination
    ├── add_student.html      ← Add student form
    ├── edit_student.html     ← Edit student form
    ├── view_student.html     ← Student profile page
    ├── companies.html        ← Companies grid
    ├── add_company.html      ← Add company form
    ├── edit_company.html     ← Edit company form
    ├── drives.html           ← Drives list
    ├── add_drive.html        ← Schedule a drive
    ├── edit_drive.html       ← Edit drive
    ├── view_drive.html       ← Drive detail + registrations
    ├── analytics.html        ← Analytics & charts
    ├── users.html            ← User management
    └── add_user.html         ← Add new user
```

---

## 🚀 Setup — Step by Step

### Step 1: Check Python is installed
```bash
python --version
# Should be 3.8 or higher
```

### Step 2: Create and activate a virtual environment
```bash
# Create
python -m venv venv

# Activate on Windows
venv\Scripts\activate

# Activate on Mac/Linux
source venv/bin/activate
```

### Step 3: Install dependencies
```bash
pip install -r requirements.txt
```

### Step 4: Run the app
```bash
python app.py
```

### Step 5: Open in browser
```
http://127.0.0.1:5000
```

### Default Login
| Field | Value |
|-------|-------|
| Username | `admin` |
| Password | `admin123` |

---

## 📧 Enable Email Notifications (Optional)

In `app.py`, find these lines and update:
```python
EMAIL_USER     = 'your_gmail@gmail.com'
EMAIL_PASSWORD = 'your_app_password'   # Gmail App Password
EMAIL_ENABLED  = True
```

> **Note:** Use a Gmail App Password (not your regular Gmail password).
> Generate one at: Google Account → Security → 2-Step Verification → App Passwords

---

## 🗄 Database Schema

```sql
-- Users (login accounts)
users: id, username, password, role, email, created_at

-- Students (main records)
students: id, name, roll_no, branch, cgpa, email, phone,
          status, company, package, skills, projects,
          internships, resume_filename, created_at

-- Companies (recruiting firms)
companies: id, name, type, website, contact_email,
           min_cgpa, branches, description, created_at

-- Placement Drives (events)
drives: id, company_id, title, drive_date, venue,
        package_offered, roles, status, description, created_at

-- Drive Registrations (student ↔ drive)
drive_registrations: id, drive_id, student_id,
                     round_status, registered_at
```

---

## 🔐 Role Permissions

| Feature | Admin | TPO | Student |
|---------|:-----:|:---:|:-------:|
| View dashboard | ✅ | ✅ | ✅ |
| Add/Edit/Delete students | ✅ | ✅ | ❌ |
| Add/Edit/Delete companies | ✅ | ✅ | ❌ |
| Add/Edit/Delete drives | ✅ | ✅ | ❌ |
| Register students for drives | ✅ | ✅ | ❌ |
| Manage users | ✅ | ❌ | ❌ |
| Export data | ✅ | ✅ | ✅ |

---

## 📦 All Routes

```
GET  /                         → Dashboard
GET  /login                    → Login page
POST /login                    → Authenticate
GET  /logout                   → Logout

GET  /students                 → List (paginated, filtered, sorted)
GET  /students/add             → Add form
POST /students/add             → Save student
GET  /students/edit/<id>       → Edit form
POST /students/edit/<id>       → Update student
GET  /students/view/<id>       → Profile page
POST /students/delete/<id>     → Delete

GET  /companies                → Companies grid
GET  /companies/add            → Add form
POST /companies/add            → Save company
GET  /companies/edit/<id>      → Edit form
POST /companies/edit/<id>      → Update
POST /companies/delete/<id>    → Delete

GET  /drives                   → Drives list
GET  /drives/add               → Schedule form
POST /drives/add               → Save drive
GET  /drives/view/<id>         → Drive detail + registrations
GET  /drives/edit/<id>         → Edit form
POST /drives/edit/<id>         → Update
POST /drives/delete/<id>       → Delete
POST /drives/register/<did>/<sid>  → Register student
POST /drives/update_round/<reg_id> → Update interview round

GET  /analytics                → Analytics & charts
GET  /users                    → User list (admin only)
GET  /users/add                → Add user form
POST /users/add                → Create user
POST /users/delete/<id>        → Delete user

GET  /export/csv               → Download CSV
GET  /export/excel             → Download Excel
GET  /export/pdf/<student_id>  → Student PDF profile
GET  /export/pdf/all           → All students PDF report
```

---

## 🛠 Tech Stack

| Layer | Technology |
|-------|-----------|
| Backend | Python 3.x + Flask |
| Database | SQLite3 (built into Python) |
| ORM | Raw sqlite3 (no ORM, easy to understand) |
| Frontend | Jinja2 + Tailwind CSS CDN |
| Charts | Chart.js |
| Icons | Material Design Icons |
| Fonts | DM Sans + JetBrains Mono |
| Excel | openpyxl |
| PDF | ReportLab |
