# Student Portal 4.0 – Full Project Starter

A runnable college-management web application built with Flask, SQLite, SQLAlchemy, HTML/CSS and role-based access.

## Included working modules
- Login/logout and student account request
- Admin-created accounts with roles and activation/deactivation
- Department management
- Faculty management
- Student management
- Course management
- Academic year, semester and section management
- Subject management
- Faculty-subject-section allocation
- Attendance entry and student attendance view
- Assignment, examination, fee, notice, library book, placement and timetable record management
- Excel and PDF exports for management lists
- Dashboard statistics

All management records support create, list, edit and delete (deletion is restricted to Admin). Role restrictions apply to management pages.

## Requirements
- Windows 10/11
- Python 3.10 or newer
- Internet connection for the first dependency installation

## Run on Windows PowerShell
1. Extract `Student_Portal_4_0.zip`.
2. Open PowerShell in the extracted `Student_Portal_4_0` folder.
3. Run:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python app.py
```

If PowerShell blocks activation, run this once in that terminal:
```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\.venv\Scripts\Activate.ps1
```

Open:
- Portal: http://127.0.0.1:5001
- The app runs on port 5001.

Stop the server with `Ctrl + C`.

## First login
- Email: `admin@studentportal.local`
- Password: `Admin@12345`

Immediately after first login:
1. Open User Accounts and create your own administrator account.
2. Sign in with the new account.
3. Change the default password by creating a new admin account and deactivating the seeded account. (Password-change UI is not included in this starter.)
4. Create departments, courses, academic years, semesters, sections, subjects, faculty and students.

## Important data entry order
Use the numeric record IDs shown in each list when entering linked IDs:
1. Departments
2. Courses
3. Academic years
4. Semesters
5. Sections
6. Faculty
7. Subjects
8. Students
9. Faculty allocations
10. Timetable and attendance

For example, create a department first, note its ID, then enter that ID in the Course and Faculty forms.

## Notes and limitations
- This is a functional academic-management foundation, not a certified production ERP.
- SQLite database is created automatically as `instance/student_portal.db`.
- Linked-record fields currently accept numeric IDs; the list pages display those IDs. A future iteration can replace these with searchable dropdowns.
- The AI tutor requires an external AI provider/API key and is not included as a live AI service in this offline-ready starter.
- Payment gateway, email/SMS delivery, file uploads, parent login linking, detailed grading workflows, course video streaming, and automated timetable conflict checking are not yet implemented.
- Before public deployment: set a strong `SECRET_KEY`, use PostgreSQL, enable HTTPS, configure backups, add password reset and audit logging, and have the application security-reviewed.
- Do not use real student personal data until deployment security and privacy requirements are addressed.
- No IoT or hardware features are included.
