import os
from datetime import datetime, date
from functools import wraps
from io import BytesIO
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-this-secret-before-deployment")
app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get("DATABASE_URL", "sqlite:///student_portal.db")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db = SQLAlchemy(app)

ROLE_CHOICES = ["admin", "principal", "hod", "faculty", "student", "parent", "placement_officer", "librarian", "accountant", "exam_officer"]

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    full_name = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(160), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(40), nullable=False, default="student")
    active = db.Column(db.Boolean, default=True)
    def set_password(self, value): self.password_hash = generate_password_hash(value)
    def check_password(self, value): return check_password_hash(self.password_hash, value)

class Department(db.Model):
    id=db.Column(db.Integer, primary_key=True); code=db.Column(db.String(20), unique=True, nullable=False)
    name=db.Column(db.String(120), nullable=False); description=db.Column(db.Text); hod_name=db.Column(db.String(120))
    email=db.Column(db.String(160)); phone=db.Column(db.String(30)); status=db.Column(db.String(20), default="Active")

class Faculty(db.Model):
    id=db.Column(db.Integer, primary_key=True); faculty_code=db.Column(db.String(30), unique=True, nullable=False)
    name=db.Column(db.String(120), nullable=False); email=db.Column(db.String(160)); phone=db.Column(db.String(30))
    department_id=db.Column(db.Integer, db.ForeignKey("department.id")); designation=db.Column(db.String(80))
    qualification=db.Column(db.String(120)); experience=db.Column(db.String(40)); joining_date=db.Column(db.String(30))
    user_id=db.Column(db.Integer, db.ForeignKey("user.id"))

class Student(db.Model):
    id=db.Column(db.Integer, primary_key=True); student_code=db.Column(db.String(30), unique=True, nullable=False)
    name=db.Column(db.String(120), nullable=False); email=db.Column(db.String(160)); phone=db.Column(db.String(30))
    department_id=db.Column(db.Integer, db.ForeignKey("department.id")); course_id=db.Column(db.Integer, db.ForeignKey("course.id"))
    semester_id=db.Column(db.Integer, db.ForeignKey("semester.id")); section_id=db.Column(db.Integer, db.ForeignKey("section.id"))
    admission_year=db.Column(db.String(20)); parent_name=db.Column(db.String(120)); parent_phone=db.Column(db.String(30))
    user_id=db.Column(db.Integer, db.ForeignKey("user.id")); status=db.Column(db.String(20), default="Active")

class Course(db.Model):
    id=db.Column(db.Integer, primary_key=True); code=db.Column(db.String(30), unique=True, nullable=False)
    name=db.Column(db.String(140), nullable=False); department_id=db.Column(db.Integer, db.ForeignKey("department.id"))
    degree_type=db.Column(db.String(60)); duration_years=db.Column(db.Integer, default=4); total_semesters=db.Column(db.Integer, default=8)
    description=db.Column(db.Text); coordinator=db.Column(db.String(120)); status=db.Column(db.String(20), default="Active")

class AcademicYear(db.Model):
    id=db.Column(db.Integer, primary_key=True); name=db.Column(db.String(30), unique=True, nullable=False)
    start_date=db.Column(db.String(30)); end_date=db.Column(db.String(30)); status=db.Column(db.String(20), default="Active")

class Semester(db.Model):
    id=db.Column(db.Integer, primary_key=True); name=db.Column(db.String(40), nullable=False)
    course_id=db.Column(db.Integer, db.ForeignKey("course.id")); academic_year_id=db.Column(db.Integer, db.ForeignKey("academic_year.id"))
    start_date=db.Column(db.String(30)); end_date=db.Column(db.String(30)); status=db.Column(db.String(20), default="Active")

class Section(db.Model):
    id=db.Column(db.Integer, primary_key=True); name=db.Column(db.String(30), nullable=False)
    semester_id=db.Column(db.Integer, db.ForeignKey("semester.id")); coordinator=db.Column(db.String(120))
    room=db.Column(db.String(40)); capacity=db.Column(db.Integer, default=60)

class Subject(db.Model):
    id=db.Column(db.Integer, primary_key=True); code=db.Column(db.String(30), unique=True, nullable=False)
    name=db.Column(db.String(140), nullable=False); course_id=db.Column(db.Integer, db.ForeignKey("course.id"))
    semester_id=db.Column(db.Integer, db.ForeignKey("semester.id")); credits=db.Column(db.Integer, default=3)
    subject_type=db.Column(db.String(30), default="Theory"); faculty_id=db.Column(db.Integer, db.ForeignKey("faculty.id"))
    syllabus=db.Column(db.Text)

class Allocation(db.Model):
    id=db.Column(db.Integer, primary_key=True); faculty_id=db.Column(db.Integer, db.ForeignKey("faculty.id"), nullable=False)
    subject_id=db.Column(db.Integer, db.ForeignKey("subject.id"), nullable=False)
    section_id=db.Column(db.Integer, db.ForeignKey("section.id"), nullable=False)

class Attendance(db.Model):
    id=db.Column(db.Integer, primary_key=True); student_id=db.Column(db.Integer, db.ForeignKey("student.id"), nullable=False)
    subject_id=db.Column(db.Integer, db.ForeignKey("subject.id"), nullable=False); faculty_id=db.Column(db.Integer, db.ForeignKey("faculty.id"))
    attendance_date=db.Column(db.String(20), nullable=False); status=db.Column(db.String(20), nullable=False)
    __table_args__=(db.UniqueConstraint("student_id","subject_id","attendance_date",name="unique_student_subject_day"),)

class Assignment(db.Model):
    id=db.Column(db.Integer, primary_key=True); title=db.Column(db.String(160), nullable=False)
    subject_id=db.Column(db.Integer, db.ForeignKey("subject.id")); description=db.Column(db.Text)
    due_date=db.Column(db.String(30)); created_by=db.Column(db.Integer, db.ForeignKey("user.id"))

class Submission(db.Model):
    id=db.Column(db.Integer, primary_key=True); assignment_id=db.Column(db.Integer, db.ForeignKey("assignment.id"))
    student_id=db.Column(db.Integer, db.ForeignKey("student.id")); answer_text=db.Column(db.Text)
    submitted_at=db.Column(db.String(40), default=lambda: datetime.now().isoformat()); marks=db.Column(db.String(20))

class Exam(db.Model):
    id=db.Column(db.Integer, primary_key=True); title=db.Column(db.String(140), nullable=False)
    subject_id=db.Column(db.Integer, db.ForeignKey("subject.id")); exam_date=db.Column(db.String(30))
    max_marks=db.Column(db.Integer, default=100); exam_type=db.Column(db.String(40), default="Internal")

class Mark(db.Model):
    id=db.Column(db.Integer, primary_key=True); exam_id=db.Column(db.Integer, db.ForeignKey("exam.id"))
    student_id=db.Column(db.Integer, db.ForeignKey("student.id")); marks_obtained=db.Column(db.Float, default=0)
    remarks=db.Column(db.String(250))

class Fee(db.Model):
    id=db.Column(db.Integer, primary_key=True); student_id=db.Column(db.Integer, db.ForeignKey("student.id"))
    fee_type=db.Column(db.String(80)); amount=db.Column(db.Float, default=0); due_date=db.Column(db.String(30))
    paid_amount=db.Column(db.Float, default=0); status=db.Column(db.String(30), default="Pending")

class Notice(db.Model):
    id=db.Column(db.Integer, primary_key=True); title=db.Column(db.String(160), nullable=False)
    message=db.Column(db.Text); audience=db.Column(db.String(40), default="All")
    created_at=db.Column(db.String(40), default=lambda: datetime.now().isoformat())

class LibraryBook(db.Model):
    id=db.Column(db.Integer, primary_key=True); isbn=db.Column(db.String(40)); title=db.Column(db.String(160), nullable=False)
    author=db.Column(db.String(120)); total_copies=db.Column(db.Integer, default=1); available_copies=db.Column(db.Integer, default=1)

class BookIssue(db.Model):
    id=db.Column(db.Integer, primary_key=True); book_id=db.Column(db.Integer, db.ForeignKey("library_book.id"))
    student_id=db.Column(db.Integer, db.ForeignKey("student.id")); issue_date=db.Column(db.String(30))
    due_date=db.Column(db.String(30)); return_date=db.Column(db.String(30))

class Placement(db.Model):
    id=db.Column(db.Integer, primary_key=True); company=db.Column(db.String(140), nullable=False)
    role=db.Column(db.String(120)); eligibility=db.Column(db.Text); application_deadline=db.Column(db.String(30))
    package_lpa=db.Column(db.String(30)); status=db.Column(db.String(30), default="Open")

class Timetable(db.Model):
    id=db.Column(db.Integer, primary_key=True); section_id=db.Column(db.Integer, db.ForeignKey("section.id"))
    subject_id=db.Column(db.Integer, db.ForeignKey("subject.id")); faculty_id=db.Column(db.Integer, db.ForeignKey("faculty.id"))
    weekday=db.Column(db.String(20)); start_time=db.Column(db.String(10)); end_time=db.Column(db.String(10)); room=db.Column(db.String(40))

MODEL_CONFIG = {
 "departments": ("Departments", Department, ["code","name","description","hod_name","email","phone","status"], "admin"),
 "faculty": ("Faculty", Faculty, ["faculty_code","name","email","phone","department_id","designation","qualification","experience","joining_date"], "admin"),
 "students": ("Students", Student, ["student_code","name","email","phone","department_id","course_id","semester_id","section_id","admission_year","parent_name","parent_phone","status"], "admin"),
 "courses": ("Courses", Course, ["code","name","department_id","degree_type","duration_years","total_semesters","description","coordinator","status"], "admin"),
 "academic-years": ("Academic Years", AcademicYear, ["name","start_date","end_date","status"], "admin"),
 "semesters": ("Semesters", Semester, ["name","course_id","academic_year_id","start_date","end_date","status"], "admin"),
 "sections": ("Sections", Section, ["name","semester_id","coordinator","room","capacity"], "admin"),
 "subjects": ("Subjects", Subject, ["code","name","course_id","semester_id","credits","subject_type","faculty_id","syllabus"], "admin"),
 "allocations": ("Faculty Allocations", Allocation, ["faculty_id","subject_id","section_id"], "admin"),
 "assignments": ("Assignments", Assignment, ["title","subject_id","description","due_date"], "faculty"),
 "exams": ("Examinations", Exam, ["title","subject_id","exam_date","max_marks","exam_type"], "exam_officer"),
 "fees": ("Fee Records", Fee, ["student_id","fee_type","amount","due_date","paid_amount","status"], "accountant"),
 "notices": ("Notices", Notice, ["title","message","audience"], "admin"),
 "books": ("Library Books", LibraryBook, ["isbn","title","author","total_copies","available_copies"], "librarian"),
 "placements": ("Placement Opportunities", Placement, ["company","role","eligibility","application_deadline","package_lpa","status"], "placement_officer"),
 "timetable": ("Timetable", Timetable, ["section_id","subject_id","faculty_id","weekday","start_time","end_time","room"], "admin"),
}
FIELD_LABELS = {x:x.replace("_"," ").title() for cfg in MODEL_CONFIG.values() for x in cfg[2]}
FIELD_LABELS.update({"department_id":"Department ID","course_id":"Course ID","semester_id":"Semester ID","section_id":"Section ID","subject_id":"Subject ID","faculty_id":"Faculty ID","student_id":"Student ID","academic_year_id":"Academic Year ID","user_id":"User ID"})

def current_user():
    return db.session.get(User, session.get("user_id")) if session.get("user_id") else None

@app.context_processor
def inject_globals():
    return {"current_user": current_user(), "role_choices": ROLE_CHOICES}

def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not current_user():
            flash("Please log in to continue.", "warning")
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def roles_required(*roles):
    def deco(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            u=current_user()
            if not u: return redirect(url_for("login"))
            if u.role not in roles: abort(403)
            return fn(*args, **kwargs)
        return wrapper
    return deco

def field_value(obj, field):
    v=getattr(obj, field, "")
    return "" if v is None else v

@app.route("/")
def index():
    return redirect(url_for("dashboard") if current_user() else url_for("login"))

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method=="POST":
        u=User.query.filter_by(email=request.form.get("email","").strip().lower()).first()
        if u and u.active and u.check_password(request.form.get("password","")):
            session["user_id"]=u.id
            flash("Welcome back, "+u.full_name+"!", "success")
            return redirect(url_for("dashboard"))
        flash("Invalid email or password, or account is inactive.", "danger")
    return render_template("login.html")

@app.route("/register", methods=["GET","POST"])
def register():
    if request.method=="POST":
        name=request.form.get("full_name","").strip()
        email=request.form.get("email","").strip().lower()
        password=request.form.get("password","")
        if not name or not email or len(password)<8:
            flash("Enter your name, valid email and password (at least 8 characters).", "danger")
        elif User.query.filter_by(email=email).first():
            flash("An account with this email already exists.", "danger")
        else:
            u=User(full_name=name,email=email,role="student",active=False); u.set_password(password)
            db.session.add(u); db.session.commit()
            flash("Registration submitted. An administrator must activate your account and create your student profile.", "success")
            return redirect(url_for("login"))
    return render_template("register.html")

@app.route("/logout")
@login_required
def logout():
    session.clear(); flash("You have been logged out.", "success"); return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    stats={
      "Departments":Department.query.count(),"Faculty":Faculty.query.count(),"Students":Student.query.count(),
      "Courses":Course.query.count(),"Subjects":Subject.query.count(),"Sections":Section.query.count(),
      "Assignments":Assignment.query.count(),"Notices":Notice.query.count()
    }
    notices=Notice.query.order_by(Notice.id.desc()).limit(5).all()
    return render_template("dashboard.html",stats=stats,notices=notices)

@app.route("/users", methods=["GET","POST"])
@roles_required("admin")
def users():
    if request.method=="POST":
        name=request.form.get("full_name","").strip(); email=request.form.get("email","").strip().lower()
        password=request.form.get("password",""); role=request.form.get("role","student")
        if role not in ROLE_CHOICES: abort(400)
        if not name or not email or len(password)<8 or User.query.filter_by(email=email).first():
            flash("Check details: email must be unique and password at least 8 characters.", "danger")
        else:
            u=User(full_name=name,email=email,role=role,active=True); u.set_password(password)
            db.session.add(u); db.session.commit(); flash("Account created.", "success")
        return redirect(url_for("users"))
    return render_template("users.html",users=User.query.order_by(User.id.desc()).all())

@app.route("/users/<int:user_id>/toggle", methods=["POST"])
@roles_required("admin")
def toggle_user(user_id):
    u=db.get_or_404(User,user_id)
    if u.id==current_user().id: flash("You cannot deactivate your own account.","warning")
    else: u.active=not u.active; db.session.commit(); flash("Account status updated.","success")
    return redirect(url_for("users"))

@app.route("/manage/<key>")
@login_required
def manage_list(key):
    if key not in MODEL_CONFIG: abort(404)
    title, model, fields, required_role=MODEL_CONFIG[key]
    allowed={"admin","principal","hod"} if required_role=="admin" else {required_role,"admin","principal"}
    if current_user().role not in allowed: abort(403)
    rows=model.query.order_by(model.id.desc()).all()
    return render_template("list.html",key=key,title=title,fields=fields,rows=rows,labels=FIELD_LABELS)

@app.route("/manage/<key>/new", methods=["GET","POST"])
@login_required
def manage_new(key):
    if key not in MODEL_CONFIG: abort(404)
    title, model, fields, required_role=MODEL_CONFIG[key]
    allowed={"admin","principal","hod"} if required_role=="admin" else {required_role,"admin","principal"}
    if current_user().role not in allowed: abort(403)
    if request.method=="POST":
        obj=model()
        for f in fields:
            raw=request.form.get(f,"").strip()
            col=getattr(model,f).property.columns[0]
            if raw=="":
                value=None if col.nullable else (0 if str(col.type).upper().startswith(("INTEGER","FLOAT")) else "")
            else:
                try:
                    typ=str(col.type).upper()
                    value=float(raw) if "FLOAT" in typ else int(raw) if "INTEGER" in typ else raw
                except ValueError: value=raw
            setattr(obj,f,value)
        db.session.add(obj)
        try:
            db.session.commit(); flash(title+" record created successfully.","success"); return redirect(url_for("manage_list",key=key))
        except Exception as e:
            db.session.rollback(); flash("Could not save. Check required fields, unique codes and related IDs. "+str(e)[:180],"danger")
    return render_template("form.html",key=key,title=title,fields=fields,labels=FIELD_LABELS,obj=None)

@app.route("/manage/<key>/<int:record_id>/edit", methods=["GET","POST"])
@login_required
def manage_edit(key,record_id):
    if key not in MODEL_CONFIG: abort(404)
    title, model, fields, required_role=MODEL_CONFIG[key]
    allowed={"admin","principal","hod"} if required_role=="admin" else {required_role,"admin","principal"}
    if current_user().role not in allowed: abort(403)
    obj=db.get_or_404(model,record_id)
    if request.method=="POST":
        for f in fields:
            raw=request.form.get(f,"").strip()
            col=getattr(model,f).property.columns[0]
            if raw=="":
                value=None if col.nullable else (0 if str(col.type).upper().startswith(("INTEGER","FLOAT")) else "")
            else:
                try:
                    typ=str(col.type).upper()
                    value=float(raw) if "FLOAT" in typ else int(raw) if "INTEGER" in typ else raw
                except ValueError: value=raw
            setattr(obj,f,value)
        try:
            db.session.commit(); flash(title+" record updated.","success"); return redirect(url_for("manage_list",key=key))
        except Exception as e:
            db.session.rollback(); flash("Update failed. Check unique fields and related IDs. "+str(e)[:180],"danger")
    return render_template("form.html",key=key,title=title,fields=fields,labels=FIELD_LABELS,obj=obj)

@app.route("/manage/<key>/<int:record_id>/delete", methods=["POST"])
@roles_required("admin")
def manage_delete(key,record_id):
    if key not in MODEL_CONFIG: abort(404)
    _,model,_,_=MODEL_CONFIG[key]; obj=db.get_or_404(model,record_id)
    try:
        db.session.delete(obj); db.session.commit(); flash("Record deleted.","success")
    except Exception:
        db.session.rollback(); flash("This record is linked to other records. Deactivate it or remove linked records first.","warning")
    return redirect(url_for("manage_list",key=key))

@app.route("/attendance", methods=["GET","POST"])
@roles_required("faculty","admin","hod","principal")
def attendance():
    if request.method=="POST":
        try:
            sid=int(request.form["student_id"]); subid=int(request.form["subject_id"])
            day=request.form.get("attendance_date") or date.today().isoformat()
            status=request.form["status"]
            if status not in ["Present","Absent","On Duty"]: raise ValueError()
            existing=Attendance.query.filter_by(student_id=sid,subject_id=subid,attendance_date=day).first()
            if existing: existing.status=status; existing.faculty_id=None
            else: db.session.add(Attendance(student_id=sid,subject_id=subid,attendance_date=day,status=status))
            db.session.commit(); flash("Attendance saved.","success")
        except Exception:
            db.session.rollback(); flash("Could not save attendance. Verify student and subject IDs.","danger")
        return redirect(url_for("attendance"))
    rows=Attendance.query.order_by(Attendance.attendance_date.desc(),Attendance.id.desc()).limit(200).all()
    return render_template("attendance.html",rows=rows,students=Student.query.all(),subjects=Subject.query.all())

@app.route("/my-attendance")
@roles_required("student")
def my_attendance():
    st=Student.query.filter_by(email=current_user().email).first()
    rows=Attendance.query.filter_by(student_id=st.id).order_by(Attendance.attendance_date.desc()).all() if st else []
    return render_template("my_attendance.html",student=st,rows=rows)

@app.route("/reports/<key>.xlsx")
@roles_required("admin","principal","hod","accountant","exam_officer")
def export_xlsx(key):
    if key not in MODEL_CONFIG: abort(404)
    title,model,fields,_=MODEL_CONFIG[key]
    wb=Workbook(); ws=wb.active; ws.title=title[:31]
    ws.append(["ID"]+[FIELD_LABELS.get(f,f) for f in fields])
    for obj in model.query.all(): ws.append([obj.id]+[field_value(obj,f) for f in fields])
    out=BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,as_attachment=True,download_name=key+"_report.xlsx",mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/reports/<key>.pdf")
@roles_required("admin","principal","hod","accountant","exam_officer")
def export_pdf(key):
    if key not in MODEL_CONFIG: abort(404)
    title,model,fields,_=MODEL_CONFIG[key]
    out=BytesIO(); c=canvas.Canvas(out,pagesize=A4); width,height=A4
    c.setFont("Helvetica-Bold",15); c.drawString(40,height-40,title+" Report")
    y=height-70; c.setFont("Helvetica",8)
    for obj in model.query.all():
        line=" | ".join(str(field_value(obj,f))[:35] for f in fields)
        c.drawString(40,y,line[:150]); y-=14
        if y<45: c.showPage(); y=height-45; c.setFont("Helvetica",8)
    c.save(); out.seek(0)
    return send_file(out,as_attachment=True,download_name=key+"_report.pdf",mimetype="application/pdf")

@app.route("/forbidden")
def forbidden(): abort(403)

@app.errorhandler(403)
def forbidden_error(e): return render_template("error.html",code=403,message="You do not have permission to access this module."),403
@app.errorhandler(404)
def not_found(e): return render_template("error.html",code=404,message="The requested page or record was not found."),404

def seed():
    db.create_all()
    if not User.query.filter_by(email="admin@studentportal.local").first():
        u=User(full_name="Portal Administrator",email="admin@studentportal.local",role="admin",active=True)
        u.set_password("Admin@12345"); db.session.add(u); db.session.commit()

with app.app_context(): seed()

if __name__=="__main__":
    app.run(host="127.0.0.1",port=5001,debug=True)
