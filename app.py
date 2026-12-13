
from flask import Flask, render_template, request, redirect, url_for, session
import sqlite3
import re
import os
from openpyxl import Workbook, load_workbook
from college_data import college_info

app = Flask(__name__, template_folder="template")
app.secret_key = "svc-demo-secret-key-change-before-deployment"

DATABASE = "svc_database.db"
ADMIN_PASSWORD = "SVCdemo123"


# ---------------- DATABASE CONNECTION ----------------

def get_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn


# ---------------- EXCEL REGISTER ----------------

def save_to_excel(student_details):
    file_name = "SVC_Admission_Register.xlsx"

    if os.path.exists(file_name):
        workbook = load_workbook(file_name)
        sheet = workbook.active
    else:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Admissions"
        sheet.append([
            "Student Name", "Parent Name", "Mobile",
            "Email", "Course", "Qualification", "Address"
        ])

    sheet.append(student_details)
    workbook.save(file_name)


# ---------------- DATABASE SETUP ----------------

def create_database():
    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS enquiries (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            mobile TEXT,
            course TEXT,
            question TEXT,
            ai_response TEXT,
            status TEXT
        )
    """)

    cursor.execute("PRAGMA table_info(enquiries)")
    columns = [row["name"] for row in cursor.fetchall()]

    if "ai_response" not in columns:
        cursor.execute("ALTER TABLE enquiries ADD COLUMN ai_response TEXT")

    if "status" not in columns:
        cursor.execute("ALTER TABLE enquiries ADD COLUMN status TEXT")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS admissions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_name TEXT,
            parent_name TEXT,
            mobile TEXT,
            email TEXT,
            course TEXT,
            qualification TEXT,
            address TEXT
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_name TEXT NOT NULL,
            student_id TEXT UNIQUE NOT NULL,
            course TEXT,
            year TEXT
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT,
            attendance_date TEXT,
            attendance_status TEXT
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS marks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT,
            subject TEXT,
            marks REAL,
            total_marks REAL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS assignments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT,
            assignment_name TEXT,
            due_date TEXT,
            assignment_status TEXT
        )
    """)

    conn.commit()
    conn.close()


# ---------------- AI ENQUIRY ASSISTANT ----------------

def get_ai_response(question):
    q = re.sub(r"[^a-z0-9]", "", question.lower())
    words = question.lower()

    courses = college_info["courses"]

    def contains_any(items):
        return any(item in words for item in items)

    # Greetings
    if q in ["hello", "hi", "hey", "goodmorning",
             "goodafternoon", "goodevening", "howareyou"]:
        return (
            "Hello! Welcome to SVC Institute. "
            "I am your AI assistant. "
            "You can ask me about courses, fees, eligibility, "
            "admissions, facilities and scholarships."
        )

    if "thankyou" in q or "thanks" in q:
        return (
            "You're welcome! Thank you for contacting "
            "SVC Institute. Feel free to ask another question."
        )

    # Course list
    if contains_any([
        "courses", "course", "program", "programs",
        "degrees", "what can i study", "offerings"
    ]):
        if not any(
            re.sub(r"[^a-z0-9]", "", course.lower()) in q
            for course in courses
        ):
            return (
                "The courses listed in our SVC demo information are: "
                + ", ".join(courses.keys())
                + ". Which course would you like to know about?"
            )

    # Individual course information
    for course, details in courses.items():
        course_key = re.sub(r"[^a-z0-9]", "", course.lower())

        if course_key in q:
            responses = []

            if contains_any([
                "fee", "fees", "cost", "price",
                "tuition", "payment", "amount"
            ]):
                responses.append(
                    f"The demo fee for {course} is {details['fees']}."
                )

            if contains_any([
                "eligibility", "eligible", "qualification",
                "qualify", "required education", "who can apply"
            ]):
                responses.append(
                    f"The eligibility for {course} is "
                    f"{details['eligibility']}."
                )

            if contains_any([
                "duration", "years", "year", "long",
                "how many years", "time period"
            ]):
                responses.append(
                    f"The duration of {course} is {details['duration']}."
                )

            if not responses:
                responses.append(
                    f"{course} is available in our SVC demo information. "
                    f"Duration: {details['duration']}. "
                    f"Eligibility: {details['eligibility']}. "
                    f"Demo fees: {details['fees']}."
                )

            return " ".join(responses)

    # Admission process
    if contains_any([
        "admission", "apply", "application",
        "join", "enroll", "enrol", "registration"
    ]):
        return (
            "The SVC demo admission process includes: "
            + ". ".join(college_info["admission_process"])
            + ". You can start the application using the "
              "Start Admission Process button on our homepage."
        )

    # Facilities
    if contains_any([
        "facility", "facilities", "library",
        "laboratory", "laboratories", "lab",
        "sports", "classroom", "computer"
    ]):
        return (
            "The facilities listed in our SVC demo information include: "
            + ", ".join(college_info["facilities"])
            + "."
        )

    # Scholarships
    if contains_any([
        "scholarship", "scholarships",
        "financial aid", "financial assistance"
    ]):
        return (
            "The demo scholarship options listed for SVC Institute are: "
            + ", ".join(college_info["scholarships"])
            + ". Please contact college staff to confirm actual availability."
        )

    # College name
    if contains_any([
        "college name", "institute name",
        "which college", "about college", "about institute"
    ]):
        return (
            "Welcome to " + college_info["college_name"]
            + "! I can help you with course details, fees, "
              "eligibility and admissions."
        )

    # Unknown questions
    return (
        "I don't have verified information to answer this yet. "
        "Your question has been forwarded for college staff follow-up."
    )


# ---------------- HOMEPAGE ----------------

@app.route("/")
def home():
    return render_template("index.html")


# ---------------- VOICE ENQUIRY PAGE ----------------

@app.route("/voice-enquiry")
def voice_enquiry():
    return render_template("voice_enquiry.html")


# ---------------- SUBMIT ENQUIRY ----------------

@app.route("/submit-enquiry", methods=["POST"])
def submit_enquiry():
    name = request.form.get("name", "")
    mobile = request.form.get("mobile", "")
    course = request.form.get("course", "")
    question = request.form.get("question", "")

    answer = get_ai_response(question)

    conn = get_db()
    conn.execute("""
        INSERT INTO enquiries
        (name, mobile, course, question, ai_response, status)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (name, mobile, course, question, answer, "Pending"))

    conn.commit()
    conn.close()

    return render_template(
        "answer.html",
        name=name,
        question=question,
        answer=answer
    )


# ---------------- ADMISSION FORM ----------------

@app.route("/admission")
def admission():
    return render_template("admission.html")


# ---------------- SUBMIT ADMISSION ----------------

@app.route("/submit-admission", methods=["POST"])
def submit_admission():
    student_name = request.form.get("student_name", "")
    parent_name = request.form.get("parent_name", "")
    mobile = request.form.get("mobile", "")
    email = request.form.get("email", "")
    course = request.form.get("course", "")
    qualification = request.form.get("qualification", "")
    address = request.form.get("address", "")

    student_details = [
        student_name, parent_name, mobile,
        email, course, qualification, address
    ]

    conn = get_db()
    conn.execute("""
        INSERT INTO admissions
        (student_name, parent_name, mobile, email,
         course, qualification, address)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, student_details)

    conn.commit()
    conn.close()

    save_to_excel(student_details)

    return """
    <html>
    <body style="background:#F8F5E9;font-family:Arial;
    text-align:center;padding:60px;color:#294936;">
        <h1>Application Submitted Successfully!</h1>
        <p>Thank you for applying to SVC Institute.</p>
        <p>Your application has been saved in the admission register.</p>
        <a href="/">Return to Homepage</a>
    </body>
    </html>
    """


# ---------------- ADMIN DASHBOARD ----------------

@app.route("/admin")
def admin():
    if not session.get("admin_logged_in"):
        return render_template("admin.html", logged_in=False)

    conn = get_db()

    admissions = conn.execute(
        "SELECT * FROM admissions ORDER BY id DESC"
    ).fetchall()

    enquiries = conn.execute(
        "SELECT * FROM enquiries ORDER BY id DESC"
    ).fetchall()

    total_admissions = len(admissions)
    total_enquiries = len(enquiries)

    pending_enquiries = sum(
        1 for item in enquiries if item["status"] == "Pending"
    )

    conn.close()

    return render_template(
        "admin.html",
        logged_in=True,
        admissions=admissions,
        enquiries=enquiries,
        total_admissions=total_admissions,
        total_enquiries=total_enquiries,
        pending_enquiries=pending_enquiries
    )


@app.route("/admin-login", methods=["POST"])
def admin_login():
    password = request.form.get("password", "")

    if password == ADMIN_PASSWORD:
        session["admin_logged_in"] = True
        return redirect(url_for("admin"))

    return render_template(
        "admin.html",
        logged_in=False,
        error="Incorrect password. Please try again."
    )


@app.route("/admin-logout")
def admin_logout():
    session.pop("admin_logged_in", None)
    return redirect(url_for("admin"))


# ---------------- STUDENT MANAGEMENT ----------------

@app.route("/student-management")
def student_management():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    conn = get_db()

    students = conn.execute(
        "SELECT * FROM students ORDER BY id DESC"
    ).fetchall()

    attendance = conn.execute(
        "SELECT * FROM attendance ORDER BY id DESC"
    ).fetchall()

    marks = conn.execute(
        "SELECT * FROM marks ORDER BY id DESC"
    ).fetchall()

    assignments = conn.execute(
        "SELECT * FROM assignments ORDER BY id DESC"
    ).fetchall()

    conn.close()

    return render_template(
        "student_management.html",
        students=students,
        attendance=attendance,
        marks=marks,
        assignments=assignments
    )


@app.route("/add-student", methods=["POST"])
def add_student():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    student_name = request.form.get("student_name", "").strip()
    student_id = request.form.get("student_id", "").strip()
    course = request.form.get("course", "").strip()
    year = request.form.get("year", "").strip()

    if not student_name or not student_id:
        return "Student name and ID are required."

    conn = get_db()

    try:
        conn.execute("""
            INSERT INTO students (student_name, student_id, course, year)
            VALUES (?, ?, ?, ?)
        """, (student_name, student_id, course, year))

        conn.commit()

    except sqlite3.IntegrityError:
        conn.close()
        return "That Student ID already exists. Please use a unique ID."

    conn.close()
    return redirect(url_for("student_management"))


@app.route("/add-attendance", methods=["POST"])
def add_attendance():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    student_id = request.form.get("student_id", "").strip()
    attendance_date = request.form.get("attendance_date", "")
    attendance_status = request.form.get("attendance_status", "")

    conn = get_db()

    student = conn.execute(
        "SELECT id FROM students WHERE student_id = ?",
        (student_id,)
    ).fetchone()

    if not student:
        conn.close()
        return "Student ID not found. Register the student first."

    conn.execute("""
        INSERT INTO attendance
        (student_id, attendance_date, attendance_status)
        VALUES (?, ?, ?)
    """, (student_id, attendance_date, attendance_status))

    conn.commit()
    conn.close()

    return redirect(url_for("student_management"))


@app.route("/add-marks", methods=["POST"])
def add_marks():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    student_id = request.form.get("student_id", "").strip()
    subject = request.form.get("subject", "").strip()

    try:
        marks_value = float(request.form.get("marks", ""))
        total_marks = float(request.form.get("total_marks", ""))
    except ValueError:
        return "Enter valid numbers for marks and total marks."

    if total_marks <= 0 or marks_value < 0 or marks_value > total_marks:
        return "Marks must be between zero and the total marks."

    conn = get_db()

    student = conn.execute(
        "SELECT id FROM students WHERE student_id = ?",
        (student_id,)
    ).fetchone()

    if not student:
        conn.close()
        return "Student ID not found. Register the student first."

    conn.execute("""
        INSERT INTO marks (student_id, subject, marks, total_marks)
        VALUES (?, ?, ?, ?)
    """, (student_id, subject, marks_value, total_marks))

    conn.commit()
    conn.close()

    return redirect(url_for("student_management"))


@app.route("/add-assignment", methods=["POST"])
def add_assignment():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    student_id = request.form.get("student_id", "").strip()
    assignment_name = request.form.get("assignment_name", "").strip()
    due_date = request.form.get("due_date", "")
    assignment_status = request.form.get("assignment_status", "Pending")

    conn = get_db()

    student = conn.execute(
        "SELECT id FROM students WHERE student_id = ?",
        (student_id,)
    ).fetchone()

    if not student:
        conn.close()
        return "Student ID not found. Register the student first."

    conn.execute("""
        INSERT INTO assignments
        (student_id, assignment_name, due_date, assignment_status)
        VALUES (?, ?, ?, ?)
    """, (student_id, assignment_name, due_date, assignment_status))

    conn.commit()
    conn.close()

    return redirect(url_for("student_management"))


# ---------------- VOICE CHAT ----------------

@app.route("/voice-chat", methods=["POST"])
def voice_chat():
    data = request.get_json(silent=True) or {}

    name = data.get("name", "")
    mobile = data.get("mobile", "")
    course = data.get("course", "")
    question = data.get("question", "")

    answer = get_ai_response(question)

    conn = get_db()
    conn.execute("""
        INSERT INTO enquiries
        (name, mobile, course, question, ai_response, status)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (name, mobile, course, question, answer, "Pending"))

    conn.commit()
    conn.close()

    return {"answer": answer}


# ---------------- STUDENT PERFORMANCE ----------------

@app.route('/student-performance')
def student_performance():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    conn = get_db()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT name FROM sqlite_master
        WHERE type='table' AND name NOT LIKE 'sqlite_%'
    """)

    table_names = cursor.fetchall()
    table_data = []

    for item in table_names:
        table = item["name"]

        cursor.execute(f'PRAGMA table_info("{table}")')
        columns = [col["name"] for col in cursor.fetchall()]

        cursor.execute(f'SELECT * FROM "{table}"')
        rows = [dict(row) for row in cursor.fetchall()]

        table_data.append({
            "name": table,
            "columns": columns,
            "rows": rows
        })

    conn.close()

    return render_template(
        "student_performance.html",
        table_data=table_data
    )


# ---------------- ATTENDANCE ANALYTICS ----------------

@app.route('/attendance-analytics')
def attendance_analytics():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    conn = get_db()

    students = conn.execute("""
        SELECT
            s.student_name,
            s.student_id,
            COUNT(a.id) AS total_classes,
            SUM(
                CASE
                    WHEN LOWER(TRIM(a.attendance_status)) = 'present'
                    THEN 1 ELSE 0
                END
            ) AS present_classes
        FROM students s
        LEFT JOIN attendance a
        ON s.student_id = a.student_id
        GROUP BY s.student_id, s.student_name
    """).fetchall()

    results = []

    for s in students:
        total = s["total_classes"] or 0
        present = s["present_classes"] or 0

        percentage = round(
            (present / total) * 100, 2
        ) if total else 0

        safe_bunks = max(0, (4 * present) // 3 - total)
        recovery_classes = max(0, 3 * total - 4 * present)

        results.append({
            "name": s["student_name"],
            "student_id": s["student_id"],
            "total": total,
            "present": present,
            "percentage": percentage,
            "bunk": safe_bunks,
            "recovery": recovery_classes
        })

    conn.close()

    return render_template(
        "attendance_analytics.html",
        results=results
    )

# ---------------- RESUME ANALYZER ----------------

@app.route('/resume-analyzer')
def resume_analyzer():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))
    return render_template("resume_analyzer.html")


@app.route('/analyze-resume', methods=['POST'])
def analyze_resume():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    resume = request.form.get("resume", "").strip()

    if not resume:
        return "Please enter your resume."

    skills = [
        "python", "java", "c", "c++", "html", "css",
        "javascript", "sql", "flask", "machine learning",
        "communication", "leadership", "teamwork",
        "problem solving", "excel", "data analysis"
    ]

    found_skills = [
        skill.title() for skill in skills
        if skill in resume.lower()
    ]

    suggestions = []

    if not found_skills:
        suggestions.append("Add relevant technical and soft skills.")

    if "project" not in resume.lower():
        suggestions.append("Include your academic or personal projects.")

    if "education" not in resume.lower():
        suggestions.append("Add your educational qualifications.")

    if "experience" not in resume.lower():
        suggestions.append("Include internships, volunteering or experience if applicable.")

    if len(resume.split()) < 100:
        suggestions.append("Consider adding more relevant details to your resume.")

    return render_template(
        "resume_result.html",
        found_skills=found_skills,
        suggestions=suggestions
    )


# ---------------- CAREER RECOMMENDATION ----------------

@app.route('/career-recommendation')
def career_recommendation():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))
    return render_template("career_recommendation.html")


@app.route('/recommend-career', methods=['POST'])
def recommend_career():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    interests = request.form.get("interests", "").lower()
    skills = request.form.get("skills", "").lower()
    combined = interests + " " + skills

    careers = []

    options = [
        ("Software Developer", ["coding", "python", "java", "programming"],
         "Build programming projects and practise problem solving."),
        ("Data Analyst", ["data", "sql", "excel", "analysis"],
         "Learn data analysis, SQL and data visualisation."),
        ("Web Developer", ["web", "html", "css", "javascript"],
         "Build responsive websites and learn frontend development."),
        ("UI/UX Designer", ["design", "creativity", "creative"],
         "Practise user research and create design prototypes."),
        ("Business Analyst", ["business", "management", "communication"],
         "Develop analytical, presentation and business skills."),
        ("Cybersecurity Analyst", ["security", "cyber", "network"],
         "Study networking, security fundamentals and safe lab exercises.")
    ]

    for title, keywords, next_step in options:
        if any(word in combined for word in keywords):
            careers.append({
                "title": title,
                "description": "A career path worth exploring based on your stated interests and skills.",
                "next_step": next_step
            })

    if not careers:
        careers.append({
            "title": "Explore Your Interests",
            "description": "Explore different career fields and identify which subjects and activities interest you.",
            "next_step": "Try introductory courses and small projects in different fields."
        })

    return render_template(
        "career_result.html",
        interests=interests,
        skills=skills,
        careers=careers
    )

# ---------------- PERSONALISED LEARNING PATH ----------------

@app.route('/learning-path')
def learning_path():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))
    return render_template("learning_path.html")


@app.route('/generate-learning-path', methods=['POST'])
def generate_learning_path():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    goal = request.form.get("goal", "")
    skills = request.form.get("skills", "")
    level = request.form.get("level", "Beginner")

    steps = [
        {
            "title": "Build Your Foundation",
            "description": "Understand the fundamental concepts and terminology of your chosen career."
        },
        {
            "title": "Learn Core Skills",
            "description": "Study the essential tools and technical skills required for " + goal + "."
        },
        {
            "title": "Practise Through Projects",
            "description": "Complete small practical projects and apply what you have learned."
        },
        {
            "title": "Build Your Portfolio",
            "description": "Document your projects, achievements and skills in a portfolio."
        },
        {
            "title": "Career Preparation",
            "description": "Practise interviews, improve communication and explore internship opportunities."
        }
    ]

    if level == "Intermediate":
        steps.insert(0, {
            "title": "Identify Skill Gaps",
            "description": "Review your existing skills (" + skills + ") and identify areas to improve."
        })

    elif level == "Advanced":
        steps.insert(0, {
            "title": "Advanced Skill Assessment",
            "description": "Evaluate your existing knowledge and identify advanced specialisations."
        })

    return render_template(
        "learning_result.html",
        goal=goal,
        level=level,
        steps=steps
    )

# ---------------- INTERVIEW PREPARATION ----------------

@app.route('/interview-prep')
def interview_prep():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))
    return render_template("interview_prep.html")


@app.route('/start-interview', methods=['POST'])
def start_interview():
    if not session.get("admin_logged_in"):
        return redirect(url_for("admin"))

    career = request.form.get("career", "Software Developer")
    level = request.form.get("level", "Beginner")

    questions = {
        "Software Developer": [
            "Explain the difference between C and Python.",
            "What is object-oriented programming?",
            "How would you debug a program?",
            "Describe a project you have worked on."
        ],
        "Data Analyst": [
            "What is data analysis?",
            "What is the difference between SQL and Excel?",
            "How do you handle missing data?",
            "How would you explain a data insight?"
        ],
        "Web Developer": [
            "What is the difference between HTML, CSS and JavaScript?",
            "What is a responsive website?",
            "What is Flask?",
            "How does a web form work?"
        ],
        "UI/UX Designer": [
            "What is user experience?",
            "How would you improve a confusing interface?",
            "What is a wireframe?",
            "How do you collect user feedback?"
        ],
        "Cybersecurity Analyst": [
            "What is cybersecurity?",
            "What is phishing?",
            "Why are strong passwords important?",
            "What is multi-factor authentication?"
        ],
        "Business Analyst": [
            "What does a business analyst do?",
            "How do you understand stakeholder requirements?",
            "What is data-driven decision making?",
            "How would you communicate a problem to a team?"
        ]
    }

    selected_questions = questions.get(
        career, questions["Software Developer"]
    )

    if level == "Advanced":
        selected_questions = selected_questions + [
            "Describe a challenging technical problem and how you would solve it."
        ]

    return render_template(
        "interview_result.html",
        career=career,
        level=level,
        questions=selected_questions
    )

# ---------------- RUN WEBSITE ----------------

if __name__ == "__main__":
    create_database()
    app.run(debug=True)
