
from flask import (
    Flask, render_template, request, redirect,
    url_for, session, send_file
)
import sqlite3
import os
from io import BytesIO
from functools import wraps
from datetime import datetime
from xml.sax.saxutils import escape

from werkzeug.security import generate_password_hash, check_password_hash

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
)

from database import create_database, DATABASE


app = Flask(__name__)
app.secret_key = "placement_tracker_secret_key"

create_database()


def get_db_connection():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn


def login_required(route_function):
    @wraps(route_function)
    def wrapper(*args, **kwargs):
        if "student_email" not in session:
            return redirect(url_for("login"))
        return route_function(*args, **kwargs)
    return wrapper


# ---------------- DASHBOARD ----------------

@app.route("/")
@login_required
def home():
    email = session["student_email"]
    conn = get_db_connection()

    coding_count = conn.execute(
        "SELECT COUNT(*) FROM coding_practice WHERE student_email = ?",
        (email,)
    ).fetchone()[0]

    total_attempted = conn.execute(
        """SELECT COALESCE(SUM(attempted), 0)
           FROM aptitude_practice WHERE student_email = ?""",
        (email,)
    ).fetchone()[0]

    total_correct = conn.execute(
        """SELECT COALESCE(SUM(correct), 0)
           FROM aptitude_practice WHERE student_email = ?""",
        (email,)
    ).fetchone()[0]

    overall_accuracy = (
        round((total_correct / total_attempted) * 100, 2)
        if total_attempted > 0 else 0
    )

    job_count = conn.execute(
        "SELECT COUNT(*) FROM job_applications WHERE student_email = ?",
        (email,)
    ).fetchone()[0]

    selected_count = conn.execute(
        """SELECT COUNT(*) FROM job_applications
           WHERE student_email = ? AND LOWER(status) = 'selected'""",
        (email,)
    ).fetchone()[0]

    coding_chart_rows = conn.execute(
        """SELECT difficulty, COUNT(*) AS total
           FROM coding_practice
           WHERE student_email = ?
           GROUP BY difficulty
           ORDER BY CASE LOWER(difficulty)
               WHEN 'easy' THEN 1
               WHEN 'medium' THEN 2
               WHEN 'hard' THEN 3
               ELSE 4 END,
               difficulty""",
        (email,)
    ).fetchall()

    coding_chart_labels = [
        row["difficulty"] or "Not specified"
        for row in coding_chart_rows
    ]

    coding_chart_values = [
        row["total"] for row in coding_chart_rows
    ]

    aptitude_chart_rows = conn.execute(
        """SELECT topic,
                  COALESCE(SUM(attempted), 0) AS attempted_total,
                  COALESCE(SUM(correct), 0) AS correct_total
           FROM aptitude_practice
           WHERE student_email = ?
           GROUP BY topic
           ORDER BY topic""",
        (email,)
    ).fetchall()

    aptitude_chart_labels = [
        row["topic"] for row in aptitude_chart_rows
    ]

    aptitude_chart_values = [
        round(
            (row["correct_total"] / row["attempted_total"]) * 100, 2
        ) if row["attempted_total"] else 0
        for row in aptitude_chart_rows
    ]

    valid_aptitude_topics = [
        row for row in aptitude_chart_rows
        if row["attempted_total"] > 0
    ]

    if valid_aptitude_topics:
        strongest_topic_row = max(
            valid_aptitude_topics,
            key=lambda row: row["correct_total"] / row["attempted_total"]
        )

        weakest_topic_row = min(
            valid_aptitude_topics,
            key=lambda row: row["correct_total"] / row["attempted_total"]
        )

        strongest_topic = strongest_topic_row["topic"]

        strongest_topic_accuracy = round(
            strongest_topic_row["correct_total"] /
            strongest_topic_row["attempted_total"] * 100, 2
        )

        weakest_topic = weakest_topic_row["topic"]

        weakest_topic_accuracy = round(
            weakest_topic_row["correct_total"] /
            weakest_topic_row["attempted_total"] * 100, 2
        )

    else:
        strongest_topic = "Not enough data yet"
        strongest_topic_accuracy = 0
        weakest_topic = "Not enough data yet"
        weakest_topic_accuracy = 0

    coding_progress_rows = conn.execute(
        """SELECT practice_date, COUNT(*) AS total
           FROM coding_practice
           WHERE student_email = ?
           GROUP BY practice_date
           ORDER BY practice_date""",
        (email,)
    ).fetchall()

    coding_progress_labels = [
        row["practice_date"] or "Date not set"
        for row in coding_progress_rows
    ]

    coding_progress_values = [
        row["total"] for row in coding_progress_rows
    ]

    performance_suggestions = []

    if coding_count == 0:
        performance_suggestions.append(
            "Start your coding preparation by solving and recording one Easy problem."
        )
    else:
        difficulty_totals = {
            str(row["difficulty"]).strip().lower(): row["total"]
            for row in coding_chart_rows
            if row["difficulty"]
        }

        if difficulty_totals.get("easy", 0) == 0:
            performance_suggestions.append(
                "Build your coding foundation by practising a few Easy problems."
            )
        elif difficulty_totals.get("medium", 0) == 0:
            performance_suggestions.append(
                "You have Easy practice recorded. Try adding Medium-level problems next."
            )
        elif difficulty_totals.get("hard", 0) == 0:
            performance_suggestions.append(
                "You have practised Easy and Medium problems. Try a Hard problem when ready."
            )
        else:
            performance_suggestions.append(
                "You have practice recorded across difficulty levels. Keep solving problems consistently."
            )

    if valid_aptitude_topics:
        if weakest_topic_accuracy < 60:
            performance_suggestions.append(
                f"Give extra practice to {weakest_topic}; "
                f"your recorded accuracy is {weakest_topic_accuracy}% there."
            )
        else:
            performance_suggestions.append(
                f"Revise {weakest_topic} regularly to improve on "
                f"your current {weakest_topic_accuracy}% accuracy."
            )
    else:
        performance_suggestions.append(
            "Record aptitude practice in at least one topic to discover your strengths and improvement areas."
        )

    if job_count == 0:
        performance_suggestions.append(
            "Start tracking the jobs and internships you apply for."
        )
    else:
        performance_suggestions.append(
            "Keep your job application statuses updated as you hear back from companies."
        )

    job_chart_rows = conn.execute(
        """SELECT status, COUNT(*) AS total
           FROM job_applications
           WHERE student_email = ?
           GROUP BY status
           ORDER BY status""",
        (email,)
    ).fetchall()

    job_chart_labels = [
        row["status"] or "Not specified"
        for row in job_chart_rows
    ]

    job_chart_values = [
        row["total"] for row in job_chart_rows
    ]

    recent_coding = conn.execute(
        """SELECT problem_name, platform, difficulty, practice_date
           FROM coding_practice
           WHERE student_email = ?
           ORDER BY id DESC LIMIT 5""",
        (email,)
    ).fetchall()

    recent_aptitude = conn.execute(
        """SELECT topic, attempted, correct, accuracy, practice_date
           FROM aptitude_practice
           WHERE student_email = ?
           ORDER BY id DESC LIMIT 5""",
        (email,)
    ).fetchall()

    recent_jobs = conn.execute(
        """SELECT company, job_role, application_date, status
           FROM job_applications
           WHERE student_email = ?
           ORDER BY id DESC LIMIT 5""",
        (email,)
    ).fetchall()

    conn.close()

    return render_template(
        "index.html",
        coding_count=coding_count,
        aptitude_attempted=total_attempted,
        aptitude_accuracy=overall_accuracy,
        total_attempted=total_attempted,
        overall_accuracy=overall_accuracy,
        job_count=job_count,
        selected_count=selected_count,
        recent_coding=recent_coding,
        recent_aptitude=recent_aptitude,
        recent_jobs=recent_jobs,
        coding_chart_labels=coding_chart_labels,
        coding_chart_values=coding_chart_values,
        aptitude_chart_labels=aptitude_chart_labels,
        aptitude_chart_values=aptitude_chart_values,
        job_chart_labels=job_chart_labels,
        job_chart_values=job_chart_values,
        strongest_topic=strongest_topic,
        strongest_topic_accuracy=strongest_topic_accuracy,
        weakest_topic=weakest_topic,
        weakest_topic_accuracy=weakest_topic_accuracy,
        coding_progress_labels=coding_progress_labels,
        coding_progress_values=coding_progress_values,
        performance_suggestions=performance_suggestions
    )


# ---------------- REGISTRATION ----------------

@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        name = request.form["name"].strip()
        email = request.form["email"].strip().lower()
        password = request.form["password"]

        hashed_password = generate_password_hash(password)
        conn = get_db_connection()

        try:
            conn.execute(
                """INSERT INTO students (name, email, password)
                   VALUES (?, ?, ?)""",
                (name, email, hashed_password)
            )
            conn.commit()
            conn.close()
            return redirect(url_for("login"))

        except sqlite3.IntegrityError:
            conn.close()
            return "Email already registered!"

    return render_template("register.html")


# ---------------- LOGIN ----------------

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = request.form["email"].strip().lower()
        password = request.form["password"]

        conn = get_db_connection()

        student = conn.execute(
            "SELECT * FROM students WHERE email = ?",
            (email,)
        ).fetchone()

        if student:
            stored_password = student["password"]

            try:
                password_valid = check_password_hash(
                    stored_password, password
                )
            except (ValueError, TypeError):
                password_valid = False

            if not password_valid and stored_password == password:
                password_valid = True

                conn.execute(
                    "UPDATE students SET password = ? WHERE email = ?",
                    (generate_password_hash(password), email)
                )

                conn.commit()

            if password_valid:
                session["student_email"] = email
                session["student_name"] = student["name"]

                conn.close()
                return redirect(url_for("home"))

        conn.close()
        return "Invalid email or password!"

    return render_template("login.html")


# ---------------- CODING PRACTICE ----------------

@app.route("/coding", methods=["GET", "POST"])
@login_required
def coding():
    email = session["student_email"]
    conn = get_db_connection()

    if request.method == "POST":
        conn.execute(
            """INSERT INTO coding_practice
               (student_email, problem_name, platform, difficulty, practice_date)
               VALUES (?, ?, ?, ?, ?)""",
            (
                email,
                request.form["problem_name"],
                request.form["platform"],
                request.form["difficulty"],
                request.form["practice_date"]
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("coding"))

    search = request.args.get("search", "").strip()
    platform_filter = request.args.get("platform", "").strip()
    difficulty_filter = request.args.get("difficulty", "").strip()

    query = """
        SELECT id, problem_name, platform, difficulty, practice_date
        FROM coding_practice
        WHERE student_email = ?
    """

    params = [email]

    if search:
        query += " AND problem_name LIKE ?"
        params.append("%" + search + "%")

    if platform_filter:
        query += " AND platform = ?"
        params.append(platform_filter)

    if difficulty_filter:
        query += " AND difficulty = ?"
        params.append(difficulty_filter)

    query += " ORDER BY id DESC"

    records = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "coding.html",
        records=records,
        search=search,
        platform_filter=platform_filter,
        difficulty_filter=difficulty_filter
    )


@app.route("/edit_coding/<int:record_id>", methods=["GET", "POST"])
@login_required
def edit_coding(record_id):
    email = session["student_email"]
    conn = get_db_connection()

    record = conn.execute(
        """SELECT id, problem_name, platform, difficulty, practice_date
           FROM coding_practice
           WHERE id = ? AND student_email = ?""",
        (record_id, email)
    ).fetchone()

    if record is None:
        conn.close()
        return "Coding record not found!", 404

    if request.method == "POST":
        conn.execute(
            """UPDATE coding_practice
               SET problem_name = ?, platform = ?, difficulty = ?, practice_date = ?
               WHERE id = ? AND student_email = ?""",
            (
                request.form["problem_name"],
                request.form["platform"],
                request.form["difficulty"],
                request.form["practice_date"],
                record_id,
                email
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("coding"))

    conn.close()
    return render_template("edit_coding.html", record=record)


@app.route("/delete_coding/<int:record_id>")
@login_required
def delete_coding(record_id):
    conn = get_db_connection()

    conn.execute(
        "DELETE FROM coding_practice WHERE id = ? AND student_email = ?",
        (record_id, session["student_email"])
    )

    conn.commit()
    conn.close()
    return redirect(url_for("coding"))


# ---------------- APTITUDE PRACTICE ----------------

@app.route("/aptitude", methods=["GET", "POST"])
@login_required
def aptitude():
    email = session["student_email"]
    conn = get_db_connection()

    if request.method == "POST":
        attempted = int(request.form["attempted"])
        correct = int(request.form["correct"])

        if attempted < 0 or correct < 0 or correct > attempted:
            conn.close()
            return "Please enter valid question counts.", 400

        accuracy = (
            round((correct / attempted) * 100, 2)
            if attempted > 0 else 0
        )

        conn.execute(
            """INSERT INTO aptitude_practice
               (student_email, topic, attempted, correct, accuracy, practice_date)
               VALUES (?, ?, ?, ?, ?, ?)""",
            (
                email,
                request.form["topic"],
                attempted,
                correct,
                accuracy,
                request.form["practice_date"]
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("aptitude"))

    search = request.args.get("search", "").strip()
    topic_filter = request.args.get("topic", "").strip()

    query = """
        SELECT id, topic, attempted, correct, accuracy, practice_date
        FROM aptitude_practice
        WHERE student_email = ?
    """

    params = [email]

    if search:
        query += " AND topic LIKE ?"
        params.append("%" + search + "%")

    if topic_filter:
        query += " AND topic = ?"
        params.append(topic_filter)

    query += " ORDER BY id DESC"

    records = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "aptitude.html",
        records=records,
        search=search,
        topic_filter=topic_filter
    )


@app.route("/edit_aptitude/<int:record_id>", methods=["GET", "POST"])
@login_required
def edit_aptitude(record_id):
    email = session["student_email"]
    conn = get_db_connection()

    record = conn.execute(
        """SELECT id, topic, attempted, correct, accuracy, practice_date
           FROM aptitude_practice
           WHERE id = ? AND student_email = ?""",
        (record_id, email)
    ).fetchone()

    if record is None:
        conn.close()
        return "Aptitude record not found!", 404

    if request.method == "POST":
        attempted = int(request.form["attempted"])
        correct = int(request.form["correct"])

        if attempted < 0 or correct < 0 or correct > attempted:
            conn.close()
            return "Please enter valid question counts.", 400

        accuracy = (
            round((correct / attempted) * 100, 2)
            if attempted > 0 else 0
        )

        conn.execute(
            """UPDATE aptitude_practice
               SET topic = ?, attempted = ?, correct = ?,
                   accuracy = ?, practice_date = ?
               WHERE id = ? AND student_email = ?""",
            (
                request.form["topic"],
                attempted,
                correct,
                accuracy,
                request.form["practice_date"],
                record_id,
                email
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("aptitude"))

    conn.close()
    return render_template("edit_aptitude.html", record=record)


@app.route("/delete_aptitude/<int:record_id>")
@login_required
def delete_aptitude(record_id):
    conn = get_db_connection()

    conn.execute(
        "DELETE FROM aptitude_practice WHERE id = ? AND student_email = ?",
        (record_id, session["student_email"])
    )

    conn.commit()
    conn.close()
    return redirect(url_for("aptitude"))


# ---------------- JOB APPLICATIONS ----------------

@app.route("/jobs", methods=["GET", "POST"])
@login_required
def jobs():
    email = session["student_email"]
    conn = get_db_connection()

    if request.method == "POST":
        conn.execute(
            """INSERT INTO job_applications
               (student_email, company, job_role, application_date, status)
               VALUES (?, ?, ?, ?, ?)""",
            (
                email,
                request.form["company"],
                request.form["job_role"],
                request.form["application_date"],
                request.form["status"]
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("jobs"))

    search = request.args.get("search", "").strip()
    status_filter = request.args.get("status", "").strip()

    query = """
        SELECT id, company, job_role, application_date, status
        FROM job_applications
        WHERE student_email = ?
    """

    params = [email]

    if search:
        query += " AND (company LIKE ? OR job_role LIKE ?)"
        params.extend(["%" + search + "%", "%" + search + "%"])

    if status_filter:
        query += " AND status = ?"
        params.append(status_filter)

    query += " ORDER BY id DESC"

    records = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "jobs.html",
        records=records,
        search=search,
        status_filter=status_filter
    )


@app.route("/edit_job/<int:record_id>", methods=["GET", "POST"])
@login_required
def edit_job(record_id):
    email = session["student_email"]
    conn = get_db_connection()

    record = conn.execute(
        """SELECT id, company, job_role, application_date, status
           FROM job_applications
           WHERE id = ? AND student_email = ?""",
        (record_id, email)
    ).fetchone()

    if record is None:
        conn.close()
        return "Job application not found!", 404

    if request.method == "POST":
        conn.execute(
            """UPDATE job_applications
               SET company = ?, job_role = ?, application_date = ?, status = ?
               WHERE id = ? AND student_email = ?""",
            (
                request.form["company"],
                request.form["job_role"],
                request.form["application_date"],
                request.form["status"],
                record_id,
                email
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("jobs"))

    conn.close()
    return render_template("edit_job.html", record=record)


@app.route("/delete_job/<int:record_id>")
@login_required
def delete_job(record_id):
    conn = get_db_connection()

    conn.execute(
        "DELETE FROM job_applications WHERE id = ? AND student_email = ?",
        (record_id, session["student_email"])
    )

    conn.commit()
    conn.close()
    return redirect(url_for("jobs"))


# ---------------- MOCK INTERVIEW MODULE ----------------

@app.route("/interview", methods=["GET", "POST"])
@login_required
def interview():
    email = session["student_email"]
    conn = get_db_connection()

    if request.method == "POST":
        question_id = request.form.get("question_id", type=int)

        if question_id is not None:
            question = conn.execute(
                "SELECT id FROM interview_questions WHERE id = ?",
                (question_id,)
            ).fetchone()

            if question:
                conn.execute(
                    """INSERT OR IGNORE INTO interview_progress
                       (student_email, question_id, completed)
                       VALUES (?, ?, 0)""",
                    (email, question_id)
                )

                progress = conn.execute(
                    """SELECT completed FROM interview_progress
                       WHERE student_email = ? AND question_id = ?""",
                    (email, question_id)
                ).fetchone()

                new_status = 0 if progress["completed"] else 1

                conn.execute(
                    """UPDATE interview_progress
                       SET completed = ?
                       WHERE student_email = ? AND question_id = ?""",
                    (new_status, email, question_id)
                )

                conn.commit()

        conn.close()
        return redirect(url_for("interview"))

    category_filter = request.args.get("category", "").strip()
    topic_filter = request.args.get("topic", "").strip()

    query = """
        SELECT
            q.id,
            q.category,
            q.topic,
            q.question,
            q.answer,
            COALESCE(p.completed, 0) AS completed
        FROM interview_questions q
        LEFT JOIN interview_progress p
            ON q.id = p.question_id
            AND p.student_email = ?
        WHERE 1 = 1
    """

    params = [email]

    if category_filter:
        query += " AND q.category = ?"
        params.append(category_filter)

    if topic_filter:
        query += " AND q.topic = ?"
        params.append(topic_filter)

    query += " ORDER BY q.category, q.topic, q.id"

    questions = conn.execute(query, params).fetchall()

    total_questions = conn.execute(
        "SELECT COUNT(*) FROM interview_questions"
    ).fetchone()[0]

    completed_questions = conn.execute(
        """SELECT COUNT(*) FROM interview_progress
           WHERE student_email = ? AND completed = 1""",
        (email,)
    ).fetchone()[0]

    if category_filter:
        topics = conn.execute(
            """SELECT DISTINCT topic FROM interview_questions
               WHERE category = ?
               ORDER BY topic""",
            (category_filter,)
        ).fetchall()
    else:
        topics = conn.execute(
            """SELECT DISTINCT topic FROM interview_questions
               ORDER BY topic"""
        ).fetchall()

    conn.close()

    progress_percentage = (
        round((completed_questions / total_questions) * 100, 2)
        if total_questions > 0 else 0
    )

    return render_template(
        "interview.html",
        questions=questions,
        category_filter=category_filter,
        topic_filter=topic_filter,
        topics=topics,
        total_questions=total_questions,
        completed_questions=completed_questions,
        progress_percentage=progress_percentage
    )


# ---------------- DAILY STUDY PLANNER ----------------

@app.route("/planner", methods=["GET", "POST"])
@login_required
def planner():
    email = session["student_email"]
    conn = get_db_connection()

    if request.method == "POST":
        task_title = request.form.get("task_title", "").strip()
        category = request.form.get("category", "").strip()
        description = request.form.get("description", "").strip()
        task_date = request.form.get("task_date", "").strip()

        if not task_title or not category or not task_date:
            conn.close()
            return "Please fill in all required task details.", 400

        conn.execute(
            """INSERT INTO study_tasks
               (student_email, task_title, category, description,
                task_date, status)
               VALUES (?, ?, ?, ?, ?, 'Pending')""",
            (email, task_title, category, description, task_date)
        )

        conn.commit()
        conn.close()
        return redirect(url_for("planner", date=task_date))

    selected_date = request.args.get(
        "date", datetime.now().strftime("%Y-%m-%d")
    )

    tasks = conn.execute(
        """SELECT id, task_title, category, description,
                  task_date, status
           FROM study_tasks
           WHERE student_email = ? AND task_date = ?
           ORDER BY id DESC""",
        (email, selected_date)
    ).fetchall()

    total_tasks = len(tasks)

    completed_tasks = sum(
        1 for task in tasks if task["status"] == "Completed"
    )

    pending_tasks = total_tasks - completed_tasks

    progress_percentage = (
        round((completed_tasks / total_tasks) * 100, 2)
        if total_tasks > 0 else 0
    )

    conn.close()

    return render_template(
        "planner.html",
        tasks=tasks,
        selected_date=selected_date,
        total_tasks=total_tasks,
        completed_tasks=completed_tasks,
        pending_tasks=pending_tasks,
        progress_percentage=progress_percentage
    )


@app.route("/update_task_status/<int:task_id>", methods=["POST"])
@login_required
def update_task_status(task_id):
    email = session["student_email"]
    new_status = request.form.get("status", "")

    if new_status not in ["Pending", "Completed"]:
        return "Invalid task status.", 400

    conn = get_db_connection()

    task = conn.execute(
        """SELECT task_date FROM study_tasks
           WHERE id = ? AND student_email = ?""",
        (task_id, email)
    ).fetchone()

    if task is None:
        conn.close()
        return "Task not found!", 404

    conn.execute(
        """UPDATE study_tasks
           SET status = ?
           WHERE id = ? AND student_email = ?""",
        (new_status, task_id, email)
    )

    conn.commit()
    conn.close()

    return redirect(url_for("planner", date=task["task_date"]))


@app.route("/edit_task/<int:task_id>", methods=["GET", "POST"])
@login_required
def edit_task(task_id):
    email = session["student_email"]
    conn = get_db_connection()

    task = conn.execute(
        """SELECT id, task_title, category, description,
                  task_date, status
           FROM study_tasks
           WHERE id = ? AND student_email = ?""",
        (task_id, email)
    ).fetchone()

    if task is None:
        conn.close()
        return "Study task not found!", 404

    if request.method == "POST":
        task_title = request.form.get("task_title", "").strip()
        category = request.form.get("category", "").strip()
        description = request.form.get("description", "").strip()
        task_date = request.form.get("task_date", "").strip()

        if not task_title or not category or not task_date:
            conn.close()
            return "Please fill in all required task details.", 400

        conn.execute(
            """UPDATE study_tasks
               SET task_title = ?, category = ?,
                   description = ?, task_date = ?
               WHERE id = ? AND student_email = ?""",
            (
                task_title,
                category,
                description,
                task_date,
                task_id,
                email
            )
        )

        conn.commit()
        conn.close()
        return redirect(url_for("planner", date=task_date))

    conn.close()
    return render_template("edit_task.html", task=task)


@app.route("/delete_task/<int:task_id>", methods=["POST"])
@login_required
def delete_task(task_id):
    email = session["student_email"]
    conn = get_db_connection()

    task = conn.execute(
        """SELECT task_date FROM study_tasks
           WHERE id = ? AND student_email = ?""",
        (task_id, email)
    ).fetchone()

    if task is None:
        conn.close()
        return "Study task not found!", 404

    task_date = task["task_date"]

    conn.execute(
        """DELETE FROM study_tasks
           WHERE id = ? AND student_email = ?""",
        (task_id, email)
    )

    conn.commit()
    conn.close()

    return redirect(url_for("planner", date=task_date))


# ---------------- PLACEMENT READINESS SCORE ----------------

@app.route("/readiness")
@login_required
def readiness():

    email = session["student_email"]
    conn = get_db_connection()

    # 1. CODING PRACTICE - 25 POINTS

    coding_count = conn.execute(
        """SELECT COUNT(*) FROM coding_practice
           WHERE student_email = ?""",
        (email,)
    ).fetchone()[0]

    coding_score = min((coding_count / 20) * 25, 25)


    # 2. APTITUDE PRACTICE - 20 POINTS

    aptitude_data = conn.execute(
        """SELECT
               COALESCE(SUM(attempted), 0) AS attempted,
               COALESCE(SUM(correct), 0) AS correct
           FROM aptitude_practice
           WHERE student_email = ?""",
        (email,)
    ).fetchone()

    aptitude_accuracy = (
        aptitude_data["correct"] / aptitude_data["attempted"]
        if aptitude_data["attempted"] > 0 else 0
    )

    aptitude_score = aptitude_accuracy * 20


    # 3. JOB APPLICATIONS - 15 POINTS

    job_count = conn.execute(
        """SELECT COUNT(*) FROM job_applications
           WHERE student_email = ?""",
        (email,)
    ).fetchone()[0]

    job_score = min((job_count / 5) * 15, 15)


    # 4. MOCK INTERVIEW - 25 POINTS

    total_questions = conn.execute(
        "SELECT COUNT(*) FROM interview_questions"
    ).fetchone()[0]

    completed_questions = conn.execute(
        """SELECT COUNT(*) FROM interview_progress
           WHERE student_email = ? AND completed = 1""",
        (email,)
    ).fetchone()[0]

    interview_score = (
        (completed_questions / total_questions) * 25
        if total_questions > 0 else 0
    )


    # 5. DAILY STUDY PLANNER - 15 POINTS

    planner_data = conn.execute(
        """SELECT
               COUNT(*) AS total,
               SUM(CASE WHEN status = 'Completed'
                   THEN 1 ELSE 0 END) AS completed
           FROM study_tasks
           WHERE student_email = ?""",
        (email,)
    ).fetchone()

    total_tasks = planner_data["total"]
    completed_tasks = planner_data["completed"] or 0

    planner_score = (
        (completed_tasks / total_tasks) * 15
        if total_tasks > 0 else 0
    )

    conn.close()


    # CALCULATE TOTAL SCORE

    coding_score = round(coding_score, 2)
    aptitude_score = round(aptitude_score, 2)
    job_score = round(job_score, 2)
    interview_score = round(interview_score, 2)
    planner_score = round(planner_score, 2)

    total_score = round(
        coding_score +
        aptitude_score +
        job_score +
        interview_score +
        planner_score,
        2
    )


    # DETERMINE PREPARATION LEVEL

    if total_score >= 80:
        readiness_level = "Placement Ready"

    elif total_score >= 50:
        readiness_level = "Intermediate"

    else:
        readiness_level = "Beginner"


    return render_template(
        "readiness.html",
        total_score=total_score,
        readiness_level=readiness_level,
        coding_score=coding_score,
        aptitude_score=aptitude_score,
        job_score=job_score,
        interview_score=interview_score,
        planner_score=planner_score,
        coding_count=coding_count,
        aptitude_accuracy=round(aptitude_accuracy * 100, 2),
        job_count=job_count,
        completed_questions=completed_questions,
        total_questions=total_questions,
        completed_tasks=completed_tasks,
        total_tasks=total_tasks
    )


# ---------------- REPORT DATA ----------------

def get_report_data(email):
    conn = get_db_connection()

    student = conn.execute(
        "SELECT name, email FROM students WHERE email = ?",
        (email,)
    ).fetchone()

    coding = conn.execute(
        """SELECT problem_name, platform, difficulty, practice_date
           FROM coding_practice
           WHERE student_email = ?
           ORDER BY id DESC""",
        (email,)
    ).fetchall()

    aptitude = conn.execute(
        """SELECT topic, attempted, correct, accuracy, practice_date
           FROM aptitude_practice
           WHERE student_email = ?
           ORDER BY id DESC""",
        (email,)
    ).fetchall()

    jobs = conn.execute(
        """SELECT company, job_role, application_date, status
           FROM job_applications
           WHERE student_email = ?
           ORDER BY id DESC""",
        (email,)
    ).fetchall()

    conn.close()
    return student, coding, aptitude, jobs


# ---------------- REPORTS PAGE ----------------

@app.route("/reports")
@login_required
def reports():
    student, coding, aptitude, jobs = get_report_data(
        session["student_email"]
    )

    return render_template(
        "reports.html",
        student=student,
        coding_count=len(coding),
        aptitude_count=len(aptitude),
        job_count=len(jobs)
    )


# ---------------- DOWNLOAD EXCEL REPORT ----------------

@app.route("/download_excel")
@login_required
def download_excel():
    email = session["student_email"]
    student, coding, aptitude, jobs = get_report_data(email)

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Coding Practice"

    sheet.append([
        "Problem Name", "Platform", "Difficulty", "Practice Date"
    ])

    for record in coding:
        sheet.append([
            record["problem_name"],
            record["platform"],
            record["difficulty"],
            record["practice_date"]
        ])

    sheet = workbook.create_sheet("Aptitude Practice")

    sheet.append([
        "Topic", "Attempted", "Correct", "Accuracy", "Practice Date"
    ])

    for record in aptitude:
        sheet.append([
            record["topic"],
            record["attempted"],
            record["correct"],
            record["accuracy"],
            record["practice_date"]
        ])

    sheet = workbook.create_sheet("Job Applications")

    sheet.append([
        "Company", "Job Role", "Application Date", "Status"
    ])

    for record in jobs:
        sheet.append([
            record["company"],
            record["job_role"],
            record["application_date"],
            record["status"]
        ])

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="263C75"
            )
            cell.alignment = Alignment(horizontal="center")

        for column in worksheet.columns:
            max_length = max(
                len(str(cell.value or "")) for cell in column
            )

            column_letter = get_column_letter(column[0].column)

            worksheet.column_dimensions[column_letter].width = min(
                max(max_length + 4, 15), 40
            )

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Placement_Progress_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ---------------- DOWNLOAD PDF REPORT ----------------

@app.route("/download_pdf")
@login_required
def download_pdf():
    email = session["student_email"]
    student, coding, aptitude, jobs = get_report_data(email)

    output = BytesIO()

    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=12 * mm,
        leftMargin=12 * mm,
        topMargin=15 * mm,
        bottomMargin=15 * mm
    )

    styles = getSampleStyleSheet()
    content = []

    student_name = student["name"] if student else "Student"

    content.append(Paragraph(
        "Campus Placement Progress Report",
        styles["Title"]
    ))

    content.append(Spacer(1, 8))

    content.append(Paragraph(
        "Student Name: " + escape(str(student_name)),
        styles["Normal"]
    ))

    content.append(Paragraph(
        "Email: " + escape(str(email)),
        styles["Normal"]
    ))

    content.append(Paragraph(
        "Generated On: " + datetime.now().strftime("%d-%m-%Y %H:%M"),
        styles["Normal"]
    ))

    content.append(Spacer(1, 18))

    def add_section(title, headers, records, fields):
        content.append(Paragraph(title, styles["Heading2"]))

        table_data = [headers]

        if records:
            for record in records:
                row = []

                for field in fields:
                    value = record[field]

                    if value is None:
                        value = ""

                    row.append(Paragraph(
                        escape(str(value)),
                        styles["BodyText"]
                    ))

                table_data.append(row)

        else:
            table_data.append(
                ["No records available."] + [""] * (len(headers) - 1)
            )

        col_width = 270 * mm / len(headers)

        table = Table(
            table_data,
            colWidths=[col_width] * len(headers),
            repeatRows=1
        )

        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#263C75")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                colors.white,
                colors.HexColor("#F1F3F8")
            ])
        ]))

        content.append(table)
        content.append(Spacer(1, 18))

    add_section(
        "1. Coding Practice",
        ["Problem Name", "Platform", "Difficulty", "Practice Date"],
        coding,
        ["problem_name", "platform", "difficulty", "practice_date"]
    )

    add_section(
        "2. Aptitude Practice",
        ["Topic", "Attempted", "Correct", "Accuracy", "Practice Date"],
        aptitude,
        ["topic", "attempted", "correct", "accuracy", "practice_date"]
    )

    add_section(
        "3. Job Applications",
        ["Company", "Job Role", "Application Date", "Status"],
        jobs,
        ["company", "job_role", "application_date", "status"]
    )

    document.build(content)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Placement_Progress_Report.pdf",
        mimetype="application/pdf"
    )


# ---------------- LOGOUT ----------------

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


if __name__ == "__main__":
    app.run(debug=True)
