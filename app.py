
from flask import Flask, render_template, request
from openpyxl import Workbook, load_workbook
import os

app = Flask(__name__)

EXCEL_FILE = "MOMO_Registrations.xlsx"


# ---------------- HOME PAGE ----------------
@app.route("/")
def home():
    return render_template("index.html")


# ---------------- REGISTRATION PAGE ----------------
@app.route("/register")
@app.route("/register/<course>")
def register(course=""):
    return render_template("register.html", course=course)


# ---------------- SUBMIT REGISTRATION ----------------
@app.route("/submit_registration", methods=["POST"])
def submit_registration():

    course = request.form.get("course", "")

    # Collect registration details
    data = {
        "Course": course,
        "Student Name": request.form.get("student_name", ""),
        "Age": request.form.get("age", ""),
        "Board": request.form.get("board", ""),
        "Standard": request.form.get("standard", ""),
        "School Name": request.form.get("school_name", ""),
        "Subjects": ", ".join(request.form.getlist("subjects")),
        "Focus Area": request.form.get("focus_area", ""),
        "Hindi Level": request.form.get("hindi_level", ""),
        "Exam Preparation": (
            request.form.get("exam_preparation", "")
            if course != "Keyboard Class"
            else ""
        ),
        "Learning Level": request.form.get("learning_level", ""),
        "Music Experience": request.form.get("music_experience", ""),
        "Own Keyboard": request.form.get("own_keyboard", ""),
        "Joining Date": request.form.get("joining_date", ""),
        "From Time": request.form.get("from_time", ""),
        "To Time": request.form.get("to_time", ""),
        "Mother Name": request.form.get("mother_name", ""),
        "Mother Phone": request.form.get("mother_phone", ""),
        "Father Name": request.form.get("father_name", ""),
        "Father Phone": request.form.get("father_phone", ""),
        "Comments": request.form.get("comments", "")
    }

    headers = list(data.keys())

    # Create Excel file if it does not exist
    if not os.path.exists(EXCEL_FILE):

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Registrations"

        sheet.append(headers)

        workbook.save(EXCEL_FILE)

    # Save registration into Excel
    workbook = load_workbook(EXCEL_FILE)
    sheet = workbook["Registrations"]

    sheet.append(list(data.values()))

    workbook.save(EXCEL_FILE)

    # Success message
    return """
    <div style="font-family:Arial;text-align:center;margin-top:100px;">
        <h1 style="color:#e98b68;">
            🌸 Registration Successful! 🌸
        </h1>

        <p>
            Thank you for registering with MOMO Daycare & Tuition.
        </p>

        <a href="/" style="color:#e98b68;">
            Back to Home
        </a>
    </div>
    """


# ---------------- RUN WEBSITE ----------------
if __name__ == "__main__":
    app.run(debug=True)
