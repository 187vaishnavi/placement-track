"""
PlaceTrack v2 – Campus Placement Management System
Features: Auth, Students, Companies, Drives, Analytics,
          CSV/Excel/PDF Export, Email Notifications, Pagination
"""

import sqlite3, os, csv, io, hashlib, secrets, smtplib
from datetime import datetime
from functools import wraps
from email.mime.text import MIMEText
from flask import (Flask, render_template, request, redirect,
                   url_for, flash, session, g, send_file, jsonify)

# ── Optional heavy deps ──────────────────────────────────────────────────────
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer, HRFlowable)
    PDF_OK = True
except ImportError:
    PDF_OK = False

# ── App setup ────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = 'placetrack_super_secret_2024'
DATABASE  = 'placement.db'
UPLOAD_FOLDER = os.path.join('static', 'uploads', 'resumes')
ALLOWED_EXTENSIONS = {'pdf'}
PER_PAGE  = 10

# Email config (update with real SMTP to enable)
EMAIL_HOST     = 'smtp.gmail.com'
EMAIL_PORT     = 587
EMAIL_USER     = ''      # your Gmail
EMAIL_PASSWORD = ''      # your app-password
EMAIL_ENABLED  = False   # set True after filling above

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ── DB helpers ───────────────────────────────────────────────────────────────
def get_db():
    if 'db' not in g:
        g.db = sqlite3.connect(DATABASE)
        g.db.row_factory = sqlite3.Row
    return g.db

@app.teardown_appcontext
def close_db(e=None):
    db = g.pop('db', None)
    if db:
        db.close()

def query(sql, params=(), one=False):
    db = get_db()
    cur = db.execute(sql, params)
    db.commit()
    return (cur.fetchone() if one else cur.fetchall())

def init_db():
    db = get_db()
    db.executescript('''
        CREATE TABLE IF NOT EXISTS users (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            username   TEXT NOT NULL UNIQUE,
            password   TEXT NOT NULL,
            role       TEXT NOT NULL DEFAULT 'admin',  -- admin | tpo | student
            email      TEXT,
            student_id INTEGER,   -- linked student record (for role=student)
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS students (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            name       TEXT NOT NULL,
            roll_no    TEXT NOT NULL UNIQUE,
            branch     TEXT NOT NULL,
            cgpa       REAL NOT NULL,
            email      TEXT NOT NULL,
            phone      TEXT NOT NULL,
            status     TEXT NOT NULL DEFAULT 'Pending',
            company    TEXT,
            package    REAL,
            skills     TEXT,
            projects   TEXT,
            internships TEXT,
            resume_filename TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS companies (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            name         TEXT NOT NULL,
            type         TEXT NOT NULL,
            website      TEXT,
            contact_email TEXT,
            min_cgpa     REAL DEFAULT 6.0,
            branches     TEXT,
            description  TEXT,
            created_at   TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS drives (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id  INTEGER NOT NULL,
            title       TEXT NOT NULL,
            drive_date  TEXT NOT NULL,
            venue       TEXT,
            package_offered REAL,
            roles       TEXT,
            status      TEXT DEFAULT 'Upcoming',
            description TEXT,
            created_at  TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (company_id) REFERENCES companies(id)
        );

        CREATE TABLE IF NOT EXISTS drive_registrations (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            drive_id   INTEGER NOT NULL,
            student_id INTEGER NOT NULL,
            round_status TEXT DEFAULT 'Registered',
            registered_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(drive_id, student_id),
            FOREIGN KEY (drive_id)   REFERENCES drives(id),
            FOREIGN KEY (student_id) REFERENCES students(id)
        );
    ''')
    db.commit()

    # Seed default admin if not exists
    exists = db.execute("SELECT id FROM users WHERE username='admin'").fetchone()
    if not exists:
        pw = hash_pw('admin123')
        db.execute("INSERT INTO users (username,password,role,email) VALUES (?,?,?,?)",
                   ('admin', pw, 'admin', 'admin@college.edu'))
        db.commit()

# ── Auth helpers ─────────────────────────────────────────────────────────────
def hash_pw(pw):
    return hashlib.sha256(pw.encode()).hexdigest()

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            flash('Please login first.', 'error')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if session.get('role') not in ('admin', 'tpo'):
            flash('Access denied.', 'error')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)
    return decorated

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# ── Email helper ─────────────────────────────────────────────────────────────
def send_email(to_list, subject, body):
    if not EMAIL_ENABLED or not to_list:
        return
    try:
        msg = MIMEText(body, 'html')
        msg['Subject'] = subject
        msg['From']    = EMAIL_USER
        msg['To']      = ', '.join(to_list)
        with smtplib.SMTP(EMAIL_HOST, EMAIL_PORT) as s:
            s.starttls()
            s.login(EMAIL_USER, EMAIL_PASSWORD)
            s.sendmail(EMAIL_USER, to_list, msg.as_string())
    except Exception as e:
        print(f'Email error: {e}')

# ═══════════════════════════════════════════════════════════════════════════
# AUTH ROUTES
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/login', methods=['GET', 'POST'])
def login():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    if request.method == 'POST':
        user = query("SELECT * FROM users WHERE username=?",
                     (request.form['username'],), one=True)
        if user and user['password'] == hash_pw(request.form['password']):
            session['user_id']    = user['id']
            session['username']   = user['username']
            session['role']       = user['role']
            session['student_id'] = user['student_id']  # None for admin/tpo
            flash(f"Welcome back, {user['username']}!", 'success')
            # Students go straight to their own profile
            if user['role'] == 'student' and user['student_id']:
                return redirect(url_for('my_profile'))
            return redirect(url_for('dashboard'))
        flash('Invalid username or password.', 'error')
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    flash('Logged out successfully.', 'success')
    return redirect(url_for('login'))

@app.route('/register', methods=['GET', 'POST'])
def register():
    """Student self-registration — no admin needed."""
    if 'user_id' in session:
        return redirect(url_for('dashboard'))

    need_profile = request.args.get('need_profile') == '1'

    if request.method == 'POST':
        username = request.form['username'].strip()
        password = request.form['password'].strip()
        confirm  = request.form['confirm'].strip()
        roll_no  = request.form['roll_no'].strip().upper()
        email    = request.form['email'].strip()

        if password != confirm:
            flash('Passwords do not match.', 'error')
            return render_template('register.html', form=request.form, need_profile=need_profile)
        if len(password) < 6:
            flash('Password must be at least 6 characters.', 'error')
            return render_template('register.html', form=request.form, need_profile=need_profile)

        existing_user = query("SELECT id FROM users WHERE username=?", (username,), one=True)
        if existing_user:
            flash('Username already taken. Please choose another.', 'error')
            return render_template('register.html', form=request.form, need_profile=need_profile)

        existing_roll_account = query("""
            SELECT u.id FROM users u
            JOIN students s ON u.student_id = s.id
            WHERE s.roll_no = ?
        """, (roll_no,), one=True)
        if existing_roll_account:
            flash('An account already exists for this Roll Number. Please login instead.', 'error')
            return render_template('register.html', form=request.form, need_profile=need_profile)

        # Case 1: Admin already added this student — link to existing record
        existing_student = query("SELECT * FROM students WHERE roll_no=?", (roll_no,), one=True)

        if existing_student:
            query("""INSERT INTO users (username, password, role, email, student_id)
                     VALUES (?, ?, 'student', ?, ?)""",
                  (username, hash_pw(password), email or existing_student['email'], existing_student['id']))
            sid = existing_student['id']
            flash('Account created! Welcome to PlaceTrack.', 'success')

        else:
            # Case 2: No pre-existing record — need full profile fields
            name   = request.form.get('name', '').strip()
            branch = request.form.get('branch', '').strip()
            cgpa   = request.form.get('cgpa', '').strip()
            phone  = request.form.get('phone', '').strip()

            if not name or not branch or not phone or not cgpa:
                # Show extended form
                flash('Your Roll Number is not pre-registered. Please fill your full profile.', 'info')
                return render_template('register.html', form=request.form, need_profile=True)

            try:
                query("""INSERT INTO students
                    (name, roll_no, branch, cgpa, email, phone, status)
                    VALUES (?, ?, ?, ?, ?, ?, 'Pending')""",
                      (name, roll_no, branch, float(cgpa), email, phone))
                new_student = query("SELECT id FROM students WHERE roll_no=?", (roll_no,), one=True)
                query("""INSERT INTO users (username, password, role, email, student_id)
                         VALUES (?, ?, 'student', ?, ?)""",
                      (username, hash_pw(password), email, new_student['id']))
                sid = new_student['id']
                flash('Profile created! Welcome to PlaceTrack.', 'success')
            except sqlite3.IntegrityError:
                flash('Roll Number already registered. Try logging in.', 'error')
                return render_template('register.html', form=request.form, need_profile=True)

        # Auto-login after registration
        user = query("SELECT * FROM users WHERE username=?", (username,), one=True)
        session['user_id']    = user['id']
        session['username']   = user['username']
        session['role']       = 'student'
        session['student_id'] = sid
        return redirect(url_for('my_profile'))

    return render_template('register.html', form={}, need_profile=need_profile)


@app.route('/my-profile/edit', methods=['GET', 'POST'])
@login_required
def edit_my_profile():
    """Student edits their own profile."""
    sid = session.get('student_id')
    if not sid:
        return redirect(url_for('dashboard'))
    s = query("SELECT * FROM students WHERE id=?", (sid,), one=True)
    if not s:
        flash('Student record not found.', 'error')
        return redirect(url_for('logout'))

    if request.method == 'POST':
        resume_filename = s['resume_filename']
        f = request.files.get('resume')
        if f and f.filename and allowed_file(f.filename):
            ext = f.filename.rsplit('.', 1)[1].lower()
            resume_filename = f"{secrets.token_hex(8)}.{ext}"
            f.save(os.path.join(UPLOAD_FOLDER, resume_filename))

        query("""UPDATE students SET
            name=?, email=?, phone=?, cgpa=?, branch=?,
            skills=?, projects=?, internships=?, resume_filename=?
            WHERE id=?""", (
            request.form['name'].strip(),
            request.form['email'].strip(),
            request.form['phone'].strip(),
            float(request.form['cgpa']),
            request.form['branch'],
            request.form.get('skills', '').strip() or None,
            request.form.get('projects', '').strip() or None,
            request.form.get('internships', '').strip() or None,
            resume_filename, sid
        ))
        flash('Profile updated successfully!', 'success')
        return redirect(url_for('my_profile'))

    return render_template('edit_my_profile.html', student=s)



@app.route('/check-roll')
def check_roll():
    """AJAX: tells frontend if roll number is pre-registered or already has an account."""
    roll_no = request.args.get('roll_no', '').strip().upper()
    if not roll_no:
        return jsonify({'exists': False, 'has_account': False})
    has_account = query("""
        SELECT u.id FROM users u JOIN students s ON u.student_id=s.id WHERE s.roll_no=?
    """, (roll_no,), one=True)
    if has_account:
        return jsonify({'exists': False, 'has_account': True})
    s = query("SELECT name, branch FROM students WHERE roll_no=?", (roll_no,), one=True)
    if s:
        return jsonify({'exists': True, 'has_account': False,
                        'name': s['name'], 'branch': s['branch']})
    return jsonify({'exists': False, 'has_account': False})

@app.route('/users')
@login_required
@admin_required
def users():
    all_users = query("""
        SELECT u.*, s.name as student_name, s.roll_no as student_roll
        FROM users u
        LEFT JOIN students s ON u.student_id = s.id
        ORDER BY u.created_at DESC
    """)
    return render_template('users.html', users=all_users)

@app.route('/users/add', methods=['GET', 'POST'])
@login_required
@admin_required
def add_user():
    # Pass student list so admin can link a student account
    all_students = query("SELECT id, name, roll_no FROM students ORDER BY name")
    if request.method == 'POST':
        role       = request.form['role']
        student_id = request.form.get('student_id') or None
        # Only student-role accounts get a student_id link
        if role != 'student':
            student_id = None
        try:
            query("INSERT INTO users (username,password,role,email,student_id) VALUES (?,?,?,?,?)",
                  (request.form['username'], hash_pw(request.form['password']),
                   role, request.form.get('email',''), student_id))
            flash('User created successfully!', 'success')
            return redirect(url_for('users'))
        except sqlite3.IntegrityError:
            flash('Username already exists!', 'error')
    return render_template('add_user.html', students=all_students)

@app.route('/users/delete/<int:uid>', methods=['POST'])
@login_required
@admin_required
def delete_user(uid):
    if uid == session['user_id']:
        flash("Can't delete yourself!", 'error')
    else:
        query("DELETE FROM users WHERE id=?", (uid,))
        flash('User deleted.', 'success')
    return redirect(url_for('users'))


@app.route('/my-profile')
@login_required
def my_profile():
    """Student's own profile page — only accessible by student role."""
    sid = session.get('student_id')
    if not sid:
        # Admin/TPO have no personal student record — send to dashboard
        return redirect(url_for('dashboard'))
    s = query("SELECT * FROM students WHERE id=?", (sid,), one=True)
    if not s:
        flash('Your student record was not found. Contact admin.', 'error')
        return redirect(url_for('login'))
    regs = query("""
        SELECT dr.*, dv.title as drive_title, dv.drive_date, c.name as company_name
        FROM drive_registrations dr
        JOIN drives dv ON dr.drive_id = dv.id
        JOIN companies c ON dv.company_id = c.id
        WHERE dr.student_id = ?
        ORDER BY dr.registered_at DESC
    """, (sid,))
    upcoming_drives = query("""
        SELECT d.*, c.name as company_name, c.min_cgpa
        FROM drives d JOIN companies c ON d.company_id = c.id
        WHERE d.status = 'Upcoming'
          AND c.min_cgpa <= ?
          AND d.id NOT IN (
              SELECT drive_id FROM drive_registrations WHERE student_id = ?
          )
        ORDER BY d.drive_date ASC
    """, (s['cgpa'], sid))
    companies = query("SELECT * FROM companies ORDER BY name")
    return render_template('my_profile.html', student=s,
                           registrations=regs, upcoming_drives=upcoming_drives,
                           companies=companies)

# ═══════════════════════════════════════════════════════════════════════════
# DASHBOARD
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/')
@login_required
def dashboard():
    # Students should never land on admin dashboard
    if session.get('role') == 'student':
        return redirect(url_for('my_profile'))
    total   = query("SELECT COUNT(*) FROM students", one=True)[0]
    placed  = query("SELECT COUNT(*) FROM students WHERE status='Placed'", one=True)[0]
    pending = query("SELECT COUNT(*) FROM students WHERE status='Pending'", one=True)[0]
    rejected= query("SELECT COUNT(*) FROM students WHERE status='Rejected'", one=True)[0]
    avg_pkg = query("SELECT AVG(package) FROM students WHERE status='Placed'", one=True)[0]
    avg_pkg = round(avg_pkg, 2) if avg_pkg else 0
    companies= query("SELECT COUNT(*) FROM companies", one=True)[0]
    drives  = query("SELECT COUNT(*) FROM drives", one=True)[0]
    upcoming= query("SELECT COUNT(*) FROM drives WHERE status='Upcoming'", one=True)[0]

    # Branch-wise placed count for chart
    branch_data = query("""
        SELECT branch, COUNT(*) as cnt FROM students
        WHERE status='Placed' GROUP BY branch ORDER BY cnt DESC
    """)

    # Company-wise hires
    company_data = query("""
        SELECT company, COUNT(*) as cnt FROM students
        WHERE status='Placed' AND company IS NOT NULL
        GROUP BY company ORDER BY cnt DESC LIMIT 8
    """)

    # All students for dashboard search (recent 50 to keep it fast)
    recent = query("SELECT * FROM students ORDER BY created_at DESC LIMIT 50")

    # Upcoming drives
    up_drives = query("""
        SELECT d.*, c.name as company_name FROM drives d
        JOIN companies c ON d.company_id=c.id
        WHERE d.status='Upcoming' ORDER BY d.drive_date ASC LIMIT 5
    """)

    return render_template('dashboard.html',
        total=total, placed=placed, pending=pending,
        rejected=rejected, avg_pkg=avg_pkg,
        companies=companies, drives=drives, upcoming=upcoming,
        branch_data=branch_data, company_data=company_data,
        recent=recent, up_drives=up_drives,
        placement_pct=round((placed/total*100) if total else 0, 1)
    )

# ═══════════════════════════════════════════════════════════════════════════
# STUDENTS
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/students')
@login_required
def students():
    search = request.args.get('search','').strip()
    branch = request.args.get('branch','').strip()
    status = request.args.get('status','').strip()
    sort   = request.args.get('sort','created_at')
    order  = request.args.get('order','desc')
    page   = max(1, int(request.args.get('page', 1)))

    valid_sorts = {'name','roll_no','branch','cgpa','status','created_at'}
    if sort not in valid_sorts: sort = 'created_at'
    if order not in ('asc','desc'): order = 'desc'

    where, params = ['1=1'], []
    if search:
        where.append('(name LIKE ? OR roll_no LIKE ? OR company LIKE ? OR email LIKE ?)')
        params += [f'%{search}%']*4
    if branch:
        where.append('branch=?'); params.append(branch)
    if status:
        where.append('status=?'); params.append(status)

    base = f"FROM students WHERE {' AND '.join(where)}"
    total_rows = get_db().execute(f"SELECT COUNT(*) {base}", params).fetchone()[0]
    total_pages = max(1, (total_rows + PER_PAGE - 1) // PER_PAGE)
    page = min(page, total_pages)
    offset = (page - 1) * PER_PAGE

    rows = query(f"SELECT * {base} ORDER BY {sort} {order} LIMIT ? OFFSET ?",
                 params + [PER_PAGE, offset])

    return render_template('students.html',
        students=rows, search=search, branch=branch, status=status,
        sort=sort, order=order, page=page,
        total_pages=total_pages, total_rows=total_rows)

@app.route('/students/add', methods=['GET','POST'])
@login_required
@admin_required
def add_student():
    if request.method == 'POST':
        resume_filename = None
        f = request.files.get('resume')
        if f and f.filename and allowed_file(f.filename):
            ext = f.filename.rsplit('.',1)[1].lower()
            resume_filename = f"{secrets.token_hex(8)}.{ext}"
            f.save(os.path.join(UPLOAD_FOLDER, resume_filename))

        try:
            query("""INSERT INTO students
                (name,roll_no,branch,cgpa,email,phone,status,company,package,
                 skills,projects,internships,resume_filename)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""", (
                request.form['name'].strip(),
                request.form['roll_no'].strip(),
                request.form['branch'],
                float(request.form['cgpa']),
                request.form['email'].strip(),
                request.form['phone'].strip(),
                request.form['status'],
                request.form.get('company','').strip() or None,
                float(request.form['package']) if request.form.get('package') else None,
                request.form.get('skills','').strip() or None,
                request.form.get('projects','').strip() or None,
                request.form.get('internships','').strip() or None,
                resume_filename
            ))
            flash('Student added successfully!', 'success')
            return redirect(url_for('students'))
        except sqlite3.IntegrityError:
            flash('Roll number already exists!', 'error')
    return render_template('add_student.html')

@app.route('/students/edit/<int:sid>', methods=['GET','POST'])
@login_required
@admin_required
def edit_student(sid):
    s = query("SELECT * FROM students WHERE id=?", (sid,), one=True)
    if not s:
        flash('Student not found!', 'error')
        return redirect(url_for('students'))

    if request.method == 'POST':
        resume_filename = s['resume_filename']
        f = request.files.get('resume')
        if f and f.filename and allowed_file(f.filename):
            ext = f.filename.rsplit('.',1)[1].lower()
            resume_filename = f"{secrets.token_hex(8)}.{ext}"
            f.save(os.path.join(UPLOAD_FOLDER, resume_filename))

        query("""UPDATE students SET
            name=?,roll_no=?,branch=?,cgpa=?,email=?,phone=?,status=?,
            company=?,package=?,skills=?,projects=?,internships=?,resume_filename=?
            WHERE id=?""", (
            request.form['name'].strip(),
            request.form['roll_no'].strip(),
            request.form['branch'],
            float(request.form['cgpa']),
            request.form['email'].strip(),
            request.form['phone'].strip(),
            request.form['status'],
            request.form.get('company','').strip() or None,
            float(request.form['package']) if request.form.get('package') else None,
            request.form.get('skills','').strip() or None,
            request.form.get('projects','').strip() or None,
            request.form.get('internships','').strip() or None,
            resume_filename, sid
        ))
        flash('Student updated!', 'success')
        return redirect(url_for('students'))

    return render_template('edit_student.html', student=s)

@app.route('/students/view/<int:sid>')
@login_required
def view_student(sid):
    s = query("SELECT * FROM students WHERE id=?", (sid,), one=True)
    if not s:
        flash('Student not found!', 'error')
        return redirect(url_for('students'))
    regs = query("""
        SELECT dr.*, c.name as company_name FROM drive_registrations dr
        JOIN drives dv ON dr.drive_id=dv.id
        JOIN companies c ON dv.company_id=c.id
        WHERE dr.student_id=? ORDER BY dr.registered_at DESC
    """, (sid,))
    return render_template('view_student.html', student=s, registrations=regs)

@app.route('/students/delete/<int:sid>', methods=['POST'])
@login_required
@admin_required
def delete_student(sid):
    query("DELETE FROM drive_registrations WHERE student_id=?", (sid,))
    query("DELETE FROM students WHERE id=?", (sid,))
    flash('Student deleted.', 'success')
    return redirect(url_for('students'))

# ═══════════════════════════════════════════════════════════════════════════
# COMPANIES
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/companies')
@login_required
def companies():
    rows = query("SELECT * FROM companies ORDER BY name ASC")
    return render_template('companies.html', companies=rows)

@app.route('/companies/add', methods=['GET','POST'])
@login_required
@admin_required
def add_company():
    if request.method == 'POST':
        query("""INSERT INTO companies
            (name,type,website,contact_email,min_cgpa,branches,description)
            VALUES (?,?,?,?,?,?,?)""", (
            request.form['name'].strip(),
            request.form['type'],
            request.form.get('website','').strip() or None,
            request.form.get('contact_email','').strip() or None,
            float(request.form.get('min_cgpa') or 6.0),
            request.form.get('branches','').strip() or None,
            request.form.get('description','').strip() or None
        ))
        flash('Company added!', 'success')
        return redirect(url_for('companies'))
    return render_template('add_company.html')

@app.route('/companies/edit/<int:cid>', methods=['GET','POST'])
@login_required
@admin_required
def edit_company(cid):
    c = query("SELECT * FROM companies WHERE id=?", (cid,), one=True)
    if not c:
        flash('Company not found!', 'error')
        return redirect(url_for('companies'))
    if request.method == 'POST':
        query("""UPDATE companies SET
            name=?,type=?,website=?,contact_email=?,min_cgpa=?,branches=?,description=?
            WHERE id=?""", (
            request.form['name'].strip(),
            request.form['type'],
            request.form.get('website','').strip() or None,
            request.form.get('contact_email','').strip() or None,
            float(request.form.get('min_cgpa') or 6.0),
            request.form.get('branches','').strip() or None,
            request.form.get('description','').strip() or None,
            cid
        ))
        flash('Company updated!', 'success')
        return redirect(url_for('companies'))
    return render_template('edit_company.html', company=c)

@app.route('/companies/delete/<int:cid>', methods=['POST'])
@login_required
@admin_required
def delete_company(cid):
    query("DELETE FROM drives WHERE company_id=?", (cid,))
    query("DELETE FROM companies WHERE id=?", (cid,))
    flash('Company deleted.', 'success')
    return redirect(url_for('companies'))

# ═══════════════════════════════════════════════════════════════════════════
# DRIVES
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/drives')
@login_required
def drives():
    rows = query("""
        SELECT d.*, c.name as company_name,
               (SELECT COUNT(*) FROM drive_registrations dr WHERE dr.drive_id=d.id) as reg_count
        FROM drives d JOIN companies c ON d.company_id=c.id
        ORDER BY d.drive_date DESC
    """)
    return render_template('drives.html', drives=rows)

@app.route('/drives/add', methods=['GET','POST'])
@login_required
@admin_required
def add_drive():
    companies_list = query("SELECT id,name FROM companies ORDER BY name")
    if request.method == 'POST':
        cid = int(request.form['company_id'])
        query("""INSERT INTO drives
            (company_id,title,drive_date,venue,package_offered,roles,status,description)
            VALUES (?,?,?,?,?,?,?,?)""", (
            cid,
            request.form['title'].strip(),
            request.form['drive_date'],
            request.form.get('venue','').strip() or None,
            float(request.form['package_offered']) if request.form.get('package_offered') else None,
            request.form.get('roles','').strip() or None,
            request.form.get('status','Upcoming'),
            request.form.get('description','').strip() or None
        ))

        # Email eligible students
        company = query("SELECT * FROM companies WHERE id=?", (cid,), one=True)
        drive_title = request.form['title'].strip()
        drive_date  = request.form['drive_date']
        if company:
            eligible = query("""SELECT email,name FROM students
                WHERE cgpa >= ? AND status != 'Placed'""",
                (company['min_cgpa'],))
            emails = [r['email'] for r in eligible if r['email']]
            send_email(emails, f"New Placement Drive: {drive_title}",
                f"""<h2>New Placement Drive Announced!</h2>
                <p><b>Company:</b> {company['name']}<br>
                <b>Drive:</b> {drive_title}<br>
                <b>Date:</b> {drive_date}</p>
                <p>Login to PlaceTrack to register.</p>""")

        flash('Drive added! Eligible students notified.', 'success')
        return redirect(url_for('drives'))
    return render_template('add_drive.html', companies=companies_list)

@app.route('/drives/edit/<int:did>', methods=['GET','POST'])
@login_required
@admin_required
def edit_drive(did):
    drive = query("SELECT * FROM drives WHERE id=?", (did,), one=True)
    if not drive:
        flash('Drive not found!', 'error')
        return redirect(url_for('drives'))
    companies_list = query("SELECT id,name FROM companies ORDER BY name")
    if request.method == 'POST':
        query("""UPDATE drives SET
            company_id=?,title=?,drive_date=?,venue=?,
            package_offered=?,roles=?,status=?,description=?
            WHERE id=?""", (
            int(request.form['company_id']),
            request.form['title'].strip(),
            request.form['drive_date'],
            request.form.get('venue','').strip() or None,
            float(request.form['package_offered']) if request.form.get('package_offered') else None,
            request.form.get('roles','').strip() or None,
            request.form.get('status','Upcoming'),
            request.form.get('description','').strip() or None,
            did
        ))
        flash('Drive updated!', 'success')
        return redirect(url_for('drives'))
    return render_template('edit_drive.html', drive=drive, companies=companies_list)

@app.route('/drives/delete/<int:did>', methods=['POST'])
@login_required
@admin_required
def delete_drive(did):
    query("DELETE FROM drive_registrations WHERE drive_id=?", (did,))
    query("DELETE FROM drives WHERE id=?", (did,))
    flash('Drive deleted.', 'success')
    return redirect(url_for('drives'))

@app.route('/drives/view/<int:did>')
@login_required
def view_drive(did):
    drive = query("""SELECT d.*,c.name as company_name,c.min_cgpa,c.branches
        FROM drives d JOIN companies c ON d.company_id=c.id WHERE d.id=?""",
        (did,), one=True)
    if not drive:
        flash('Drive not found!', 'error')
        return redirect(url_for('drives'))
    registrations = query("""
        SELECT dr.*,s.name,s.roll_no,s.branch,s.cgpa,s.email
        FROM drive_registrations dr JOIN students s ON dr.student_id=s.id
        WHERE dr.drive_id=? ORDER BY s.name
    """, (did,))
    eligible = query("""SELECT * FROM students
        WHERE cgpa >= ? AND status != 'Placed'
        AND id NOT IN (SELECT student_id FROM drive_registrations WHERE drive_id=?)
        ORDER BY cgpa DESC""",
        (drive['min_cgpa'], did))
    return render_template('view_drive.html', drive=drive,
                           registrations=registrations, eligible=eligible)

@app.route('/drives/register/<int:did>/<int:sid>', methods=['POST'])
@login_required
@admin_required
def register_student_drive(did, sid):
    try:
        query("INSERT INTO drive_registrations (drive_id,student_id) VALUES (?,?)", (did, sid))
        s = query("SELECT email,name FROM students WHERE id=?", (sid,), one=True)
        d = query("SELECT title,drive_date FROM drives WHERE id=?", (did,), one=True)
        send_email([s['email']], f"Registered: {d['title']}",
            f"<p>Hi {s['name']},<br>You have been registered for <b>{d['title']}</b> on {d['drive_date']}.</p>")
        flash('Student registered for drive!', 'success')
    except sqlite3.IntegrityError:
        flash('Already registered!', 'error')
    return redirect(url_for('view_drive', did=did))


@app.route('/drives/self-register/<int:did>', methods=['POST'])
@login_required
def self_register_drive(did):
    """Student registers themselves for a drive."""
    sid = session.get('student_id')
    if not sid:
        flash('Only students can self-register for drives.', 'error')
        return redirect(url_for('drives'))

    s = query("SELECT * FROM students WHERE id=?", (sid,), one=True)
    d = query("""SELECT d.*,c.name as company_name,c.min_cgpa
                 FROM drives d JOIN companies c ON d.company_id=c.id WHERE d.id=?""",
              (did,), one=True)

    if not d:
        flash('Drive not found!', 'error')
        return redirect(url_for('my_profile'))

    # Eligibility checks
    if d['status'] != 'Upcoming':
        flash('This drive is no longer accepting registrations.', 'error')
        return redirect(url_for('my_profile'))
    if s['cgpa'] < d['min_cgpa']:
        flash(f"You need a minimum CGPA of {d['min_cgpa']} for this drive. Your CGPA: {s['cgpa']}", 'error')
        return redirect(url_for('my_profile'))
    if s['status'] == 'Placed':
        flash('You are already placed and cannot register for more drives.', 'error')
        return redirect(url_for('my_profile'))

    try:
        query("INSERT INTO drive_registrations (drive_id,student_id) VALUES (?,?)", (did, sid))
        send_email([s['email']], f"Registered: {d['title']}",
            f"<p>Hi {s['name']},<br>You have successfully registered for <b>{d['title']}</b> at {d['company_name']} on {d['drive_date']}.</p>")
        flash(f"Successfully registered for {d['company_name']} — {d['title']}!", 'success')
    except sqlite3.IntegrityError:
        flash('You are already registered for this drive.', 'error')

    return redirect(url_for('my_profile'))

@app.route('/drives/update_round/<int:reg_id>', methods=['POST'])
@login_required
@admin_required
def update_round(reg_id):
    status = request.form.get('round_status')
    query("UPDATE drive_registrations SET round_status=? WHERE id=?", (status, reg_id))
    flash('Round status updated!', 'success')
    did = request.form.get('drive_id')
    return redirect(url_for('view_drive', did=did))

# ═══════════════════════════════════════════════════════════════════════════
# ANALYTICS
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/analytics')
@login_required
def analytics():
    branch_stats = query("""
        SELECT branch,
            COUNT(*) as total,
            SUM(CASE WHEN status='Placed' THEN 1 ELSE 0 END) as placed,
            ROUND(AVG(CASE WHEN status='Placed' THEN package END),2) as avg_pkg,
            ROUND(MAX(CASE WHEN status='Placed' THEN package END),2) as max_pkg
        FROM students GROUP BY branch ORDER BY placed DESC
    """)
    company_stats = query("""
        SELECT company, COUNT(*) as hired,
               ROUND(AVG(package),2) as avg_pkg,
               MAX(package) as max_pkg
        FROM students WHERE status='Placed' AND company IS NOT NULL
        GROUP BY company ORDER BY hired DESC LIMIT 10
    """)
    cgpa_dist = query("""
        SELECT
            CASE
                WHEN cgpa>=9 THEN '9-10'
                WHEN cgpa>=8 THEN '8-9'
                WHEN cgpa>=7 THEN '7-8'
                WHEN cgpa>=6 THEN '6-7'
                ELSE 'Below 6'
            END as range,
            COUNT(*) as cnt,
            SUM(CASE WHEN status='Placed' THEN 1 ELSE 0 END) as placed
        FROM students GROUP BY range ORDER BY range DESC
    """)
    pkg_dist = query("""
        SELECT
            CASE
                WHEN package >= 20 THEN '20+ LPA'
                WHEN package >= 15 THEN '15-20 LPA'
                WHEN package >= 10 THEN '10-15 LPA'
                WHEN package >= 5  THEN '5-10 LPA'
                ELSE 'Below 5 LPA'
            END as range,
            COUNT(*) as cnt
        FROM students WHERE status='Placed' AND package IS NOT NULL
        GROUP BY range ORDER BY package DESC
    """)
    monthly = query("""
        SELECT strftime('%Y-%m', created_at) as month, COUNT(*) as registered,
               SUM(CASE WHEN status='Placed' THEN 1 ELSE 0 END) as placed
        FROM students GROUP BY month ORDER BY month DESC LIMIT 12
    """)
    return render_template('analytics.html',
        branch_stats=branch_stats, company_stats=company_stats,
        cgpa_dist=cgpa_dist, pkg_dist=pkg_dist, monthly=monthly)

# ═══════════════════════════════════════════════════════════════════════════
# EXPORT ROUTES
# ═══════════════════════════════════════════════════════════════════════════

@app.route('/export/csv')
@login_required
def export_csv():
    rows = query("SELECT * FROM students ORDER BY name")
    si = io.StringIO()
    writer = csv.writer(si)
    writer.writerow(['ID','Name','Roll No','Branch','CGPA','Email','Phone',
                     'Status','Company','Package(LPA)','Skills','Created At'])
    for r in rows:
        writer.writerow([r['id'],r['name'],r['roll_no'],r['branch'],r['cgpa'],
                         r['email'],r['phone'],r['status'],r['company'] or '',
                         r['package'] or '',r['skills'] or '',r['created_at']])
    output = io.BytesIO()
    output.write(si.getvalue().encode('utf-8-sig'))
    output.seek(0)
    return send_file(output, mimetype='text/csv',
                     download_name='students_export.csv', as_attachment=True)

@app.route('/export/excel')
@login_required
def export_excel():
    if not EXCEL_OK:
        flash('openpyxl not installed. Run: pip install openpyxl', 'error')
        return redirect(url_for('students'))
    rows = query("SELECT * FROM students ORDER BY name")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Students'

    headers = ['ID','Name','Roll No','Branch','CGPA','Email',
               'Phone','Status','Company','Package (LPA)','Skills','Created At']
    hdr_fill = PatternFill('solid', fgColor='4F46E5')
    hdr_font = Font(color='FFFFFF', bold=True)
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[cell.column_letter].width = max(12, len(h)+4)

    status_colors = {'Placed':'C6EFCE','Pending':'FFEB9C','Rejected':'FFC7CE'}
    for row_i, r in enumerate(rows, 2):
        data = [r['id'],r['name'],r['roll_no'],r['branch'],r['cgpa'],r['email'],
                r['phone'],r['status'],r['company'] or '',r['package'] or '',
                r['skills'] or '',r['created_at']]
        for col, val in enumerate(data, 1):
            cell = ws.cell(row=row_i, column=col, value=val)
            if col == 8:  # status column
                color = status_colors.get(r['status'], 'FFFFFF')
                cell.fill = PatternFill('solid', fgColor=color)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     download_name='students_export.xlsx', as_attachment=True)

@app.route('/export/pdf/<int:sid>')
@login_required
def export_pdf(sid):
    if not PDF_OK:
        flash('reportlab not installed. Run: pip install reportlab', 'error')
        return redirect(url_for('view_student', sid=sid))

    s = query("SELECT * FROM students WHERE id=?", (sid,), one=True)
    if not s:
        flash('Student not found!', 'error')
        return redirect(url_for('students'))

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []

    title_style = ParagraphStyle('Title', parent=styles['Heading1'],
                                 fontSize=20, textColor=colors.HexColor('#4F46E5'),
                                 spaceAfter=4)
    label_style = ParagraphStyle('Label', parent=styles['Normal'],
                                 fontSize=9, textColor=colors.HexColor('#64748b'))
    value_style = ParagraphStyle('Value', parent=styles['Normal'],
                                 fontSize=11, textColor=colors.HexColor('#0f172a'))

    story.append(Paragraph('🎓 PlaceTrack – Student Profile', title_style))
    story.append(HRFlowable(width='100%', color=colors.HexColor('#4F46E5'), thickness=2))
    story.append(Spacer(1, 0.4*cm))

    info = [
        [Paragraph('Full Name', label_style),    Paragraph(s['name'], value_style)],
        [Paragraph('Roll Number', label_style),  Paragraph(s['roll_no'], value_style)],
        [Paragraph('Branch', label_style),       Paragraph(s['branch'], value_style)],
        [Paragraph('CGPA', label_style),         Paragraph(str(s['cgpa']), value_style)],
        [Paragraph('Email', label_style),        Paragraph(s['email'], value_style)],
        [Paragraph('Phone', label_style),        Paragraph(s['phone'], value_style)],
        [Paragraph('Status', label_style),       Paragraph(s['status'], value_style)],
        [Paragraph('Company', label_style),      Paragraph(s['company'] or '—', value_style)],
        [Paragraph('Package', label_style),      Paragraph(f"{s['package']} LPA" if s['package'] else '—', value_style)],
    ]
    t = Table(info, colWidths=[4*cm, 13*cm])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (0,-1), colors.HexColor('#EEF2FF')),
        ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
        ('ROWBACKGROUNDS', (0,0), (-1,-1), [colors.white, colors.HexColor('#F8FAFC')]),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#E2E8F0')),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 6),
        ('BOTTOMPADDING', (0,0), (-1,-1), 6),
        ('LEFTPADDING', (0,0), (-1,-1), 8),
    ]))
    story.append(t)

    for section, key in [('Skills', 'skills'), ('Projects', 'projects'), ('Internships', 'internships')]:
        if s[key]:
            story.append(Spacer(1, 0.4*cm))
            story.append(Paragraph(section, ParagraphStyle('SHead', parent=styles['Heading3'],
                         textColor=colors.HexColor('#4F46E5'), spaceAfter=4)))
            story.append(Paragraph(s[key], styles['Normal']))

    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph(f"Generated by PlaceTrack on {datetime.now().strftime('%d %b %Y %H:%M')}",
                 ParagraphStyle('Footer', parent=styles['Normal'],
                                fontSize=8, textColor=colors.HexColor('#94a3b8'))))
    doc.build(story)
    buf.seek(0)
    return send_file(buf, mimetype='application/pdf',
                     download_name=f"profile_{s['roll_no']}.pdf", as_attachment=True)

@app.route('/export/pdf/all')
@login_required
@admin_required
def export_pdf_all():
    if not PDF_OK:
        flash('reportlab not installed.', 'error')
        return redirect(url_for('students'))
    rows = query("SELECT * FROM students ORDER BY branch, name")
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    styles = getSampleStyleSheet()
    story = []

    story.append(Paragraph('PlaceTrack – All Students Report', styles['Title']))
    story.append(Paragraph(f"Generated: {datetime.now().strftime('%d %b %Y')}", styles['Normal']))
    story.append(Spacer(1, 0.5*cm))

    headers = ['#', 'Name', 'Roll No', 'Branch', 'CGPA', 'Status', 'Company', 'Pkg(LPA)']
    data = [headers]
    for i, r in enumerate(rows, 1):
        data.append([str(i), r['name'], r['roll_no'], r['branch'], str(r['cgpa']),
                     r['status'], r['company'] or '—', str(r['package']) if r['package'] else '—'])

    t = Table(data, colWidths=[1*cm,4.5*cm,2.5*cm,2*cm,1.5*cm,2*cm,3*cm,2.5*cm])
    status_clr = {'Placed': colors.HexColor('#C6EFCE'), 'Pending': colors.HexColor('#FFEB9C'),
                  'Rejected': colors.HexColor('#FFC7CE')}
    tbl_style = [
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#4F46E5')),
        ('TEXTCOLOR',  (0,0), (-1,0), colors.white),
        ('FONTNAME',   (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE',   (0,0), (-1,-1), 8),
        ('GRID',       (0,0), (-1,-1), 0.3, colors.HexColor('#E2E8F0')),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#F8FAFC')]),
        ('VALIGN',     (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('BOTTOMPADDING',(0,0), (-1,-1), 4),
    ]
    for i, r in enumerate(rows, 1):
        clr = status_clr.get(r['status'])
        if clr:
            tbl_style.append(('BACKGROUND', (5,i), (5,i), clr))
    t.setStyle(TableStyle(tbl_style))
    story.append(t)
    doc.build(story)
    buf.seek(0)
    return send_file(buf, mimetype='application/pdf',
                     download_name='all_students_report.pdf', as_attachment=True)

# ═══════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════

if __name__ == '__main__':
    with app.app_context():
        init_db()
    app.run(debug=True)
