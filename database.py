
import sqlite3
import os

# Database file path
DATABASE = os.path.join(os.path.dirname(__file__), "placement.db")
DB_PATH = DATABASE


def create_database():
    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()

    # Students table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL
        )
    """)

    # Coding practice table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS coding_practice (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_email TEXT NOT NULL,
            problem_name TEXT NOT NULL,
            platform TEXT,
            difficulty TEXT,
            practice_date TEXT
        )
    """)

    # Aptitude practice table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS aptitude_practice (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_email TEXT NOT NULL,
            topic TEXT NOT NULL,
            attempted INTEGER,
            correct INTEGER,
            accuracy REAL,
            practice_date TEXT
        )
    """)

    # Job applications table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS job_applications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_email TEXT NOT NULL,
            company TEXT NOT NULL,
            job_role TEXT,
            application_date TEXT,
            status TEXT
        )
    """)

    # Interview questions table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS interview_questions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category TEXT NOT NULL,
            topic TEXT NOT NULL,
            question TEXT NOT NULL,
            answer TEXT NOT NULL,
            UNIQUE(category, topic, question)
        )
    """)

    # Interview progress table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS interview_progress (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_email TEXT NOT NULL,
            question_id INTEGER NOT NULL,
            completed INTEGER DEFAULT 0,
            UNIQUE(student_email, question_id),
            FOREIGN KEY (question_id)
                REFERENCES interview_questions(id)
        )
    """)

    # Daily Study Planner table
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS study_tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_email TEXT NOT NULL,
            task_title TEXT NOT NULL,
            category TEXT NOT NULL,
            description TEXT,
            task_date TEXT NOT NULL,
            status TEXT DEFAULT 'Pending'
        )
    """)

    # Interview questions
    questions = [
        ("Technical", "Python", "What is Python?",
         "Python is a high-level, interpreted programming language."),

        ("Technical", "Python", "What are Python lists?",
         "Lists are ordered, mutable collections that store multiple values."),

        ("Technical", "Python", "What is a dictionary in Python?",
         "A dictionary stores data in key-value pairs."),

        ("Technical", "C", "What is a pointer in C?",
         "A pointer stores the memory address of another variable."),

        ("Technical", "C", "What is the difference between malloc and calloc?",
         "malloc allocates uninitialized memory, while calloc allocates zero-initialized memory."),

        ("Technical", "SQL", "What is SQL?",
         "SQL stands for Structured Query Language. It is used to manage databases."),

        ("Technical", "SQL", "What is a primary key?",
         "A primary key uniquely identifies each record in a table."),

        ("Technical", "SQL", "What is a foreign key?",
         "A foreign key references the primary key of another table."),

        ("Technical", "HTML", "What is HTML?",
         "HTML stands for HyperText Markup Language."),

        ("Technical", "HTML", "What is the purpose of HTML tags?",
         "HTML tags define the structure and elements of a web page."),

        ("Technical", "DSA", "What is a data structure?",
         "A data structure organizes and stores data efficiently."),

        ("Technical", "DSA", "What is the difference between a stack and a queue?",
         "A stack follows LIFO, while a queue follows FIFO."),

        ("HR", "Personal", "Tell me about yourself.",
         "Introduce your education, skills, projects, strengths, and career goals."),

        ("HR", "Personal", "What are your strengths?",
         "Explain your genuine strengths with a short example."),

        ("HR", "Personal", "What is your weakness?",
         "Mention an area you are improving and explain how you are improving it."),

        ("HR", "Career", "Why should we hire you?",
         "Explain how your skills, willingness to learn, and dedication can benefit the company."),

        ("HR", "Career", "Where do you see yourself in five years?",
         "Describe your professional growth goals.")
    ]

    cursor.executemany("""
        INSERT OR IGNORE INTO interview_questions
        (category, topic, question, answer)
        VALUES (?, ?, ?, ?)
    """, questions)

    conn.commit()
    conn.close()


if __name__ == "__main__":
    create_database()
    print("Database created successfully!")
