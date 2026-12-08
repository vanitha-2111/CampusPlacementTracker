# Campus Placement Preparation & Tracker

A web-based application designed to help students prepare for campus placements, track their preparation progress, and manage job applications in one place.

## Project Overview

Campus Placement Preparation & Tracker helps students organize their placement journey through coding practice, aptitude preparation, mock interviews, daily study planning, and job application tracking.

The application provides a dashboard with progress statistics and placement readiness insights to help students monitor their preparation.

## Features

### 1. User Authentication
- Student registration and login
- Password hashing for secure password storage
- Individual student accounts

### 2. Coding Practice Tracker
- Add coding problems
- Track coding platforms and difficulty levels
- Edit and delete coding records
- Search and filter coding problems

### 3. Aptitude Preparation Tracker
- Record aptitude practice
- Track attempted and correct questions
- Calculate accuracy
- Search and filter aptitude records

### 4. Job Application Tracker
- Record company names and job roles
- Track application dates
- Monitor application statuses
- Edit, delete, search, and filter applications

### 5. Mock Interview Module
- Technical and HR interview questions
- Filter questions by category and topic
- View answers
- Mark questions as completed
- Track interview preparation progress

### 6. Daily Study Planner
- Create daily study tasks
- Select task dates and categories
- Mark tasks as pending or completed
- Edit and delete tasks
- Monitor daily study progress

### 7. Placement Readiness Score
- View an overall placement readiness score
- Monitor different preparation categories
- Get preparation insights and suggestions

### 8. Dashboard and Reports
- View preparation statistics
- Visualize progress using charts
- View recent activities
- Generate Excel and PDF reports

## Technologies Used

- **Frontend:** HTML, CSS, JavaScript
- **Backend:** Python, Flask
- **Database:** SQLite
- **Charts:** Chart.js
- **Development Tool:** Visual Studio Code

## Project Structure

```text
CampusPlacementTracker/
│
├── app.py
├── database.py
├── reports.py
├── requirements.txt
│
├── templates/
│   ├── index.html
│   ├── register.html
│   ├── login.html
│   ├── coding.html
│   ├── aptitude.html
│   ├── jobs.html
│   ├── interview.html
│   ├── planner.html
│   ├── readiness.html
│   └── reports.html
│
└── static/
    ├── style.css
    └── chart-style.css
```

## Installation and Setup

### Step 1: Clone the repository

```bash
git clone https://github.com/vanitha-2111/CampusPlacementTracker.git
```

### Step 2: Open the project folder

```bash
cd CampusPlacementTracker
```

### Step 3: Create a virtual environment

```bash
python -m venv venv
```

### Step 4: Activate the virtual environment

For Windows PowerShell:

```powershell
.\venv\Scripts\Activate.ps1
```

### Step 5: Install dependencies

```bash
pip install -r requirements.txt
```

### Step 6: Initialize the database

```bash
python database.py
```

### Step 7: Run the application

```bash
python app.py
```

### Step 8: Open in your browser

Visit:

http://127.0.0.1:5000/

## Database

The project uses SQLite to store student accounts, coding practice records, aptitude records, job applications, interview progress, and study planner tasks.

The database file is created locally when the database initialization script is executed.

## Future Enhancements

- Email notifications and reminders
- More interview preparation resources
- Advanced placement analytics
- Online deployment
- Additional student performance insights

## Author

**Vanitha**

GitHub: https://github.com/vanitha-2111

## License

This project is created for educational and academic purposes.

## Application Screenshots

### Dashboard
![Dashboard](screenshots/dashboard.png)

### Coding Practice Tracker
![Coding Tracker](screenshots/coding.png)

### Aptitude Tracker
![Aptitude Tracker](screenshots/aptitude.png)

### Placement Readiness
![Placement Readiness](screenshots/readiness.png)