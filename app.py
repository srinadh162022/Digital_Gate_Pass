from flask import Flask, render_template, request, redirect, url_for, Response
import sqlite3
import os
import socket
import csv
import io
from datetime import datetime
from openpyxl import load_workbook

app = Flask(__name__)

DB_NAME = 'database.db'
EXCEL_FILE = 'details.xlsx'
STATIC_FOLDER = 'static'


# ---------------- DATABASE ----------------
def init_db():
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()

    # students table
    c.execute('''
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            rollno TEXT UNIQUE NOT NULL,
            approved INTEGER DEFAULT 0
        )
    ''')

    # logs table
    c.execute('''
        CREATE TABLE IF NOT EXISTS gatepass_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            rollno TEXT NOT NULL,
            action_type TEXT NOT NULL,
            action_date TEXT NOT NULL,
            action_time TEXT NOT NULL
        )
    ''')

    sample_students = [
        ('23265A6605', 0),
        ('23265A6604', 0),
        ('22261A6605', 0),
        ('22261A6635', 0),
        ('22261A6640', 0),
        ('22261A6643', 0)
    ]

    for rollno, approved in sample_students:
        c.execute(
            'INSERT OR IGNORE INTO students (rollno, approved) VALUES (?, ?)',
            (rollno, approved)
        )

    conn.commit()
    conn.close()


# ---------------- EXCEL DATA ----------------
def get_student_details(rollno):
    if not os.path.exists(EXCEL_FILE):
        return None

    try:
        wb = load_workbook(EXCEL_FILE, data_only=True)
        ws = wb.active

        headers = [str(cell.value).strip().lower() if cell.value else "" for cell in ws[1]]
        col_map = {header: index for index, header in enumerate(headers)}

        roll_col = col_map.get('roll number')
        name_col = col_map.get('name')
        father_col = col_map.get('father name')
        attendance_col = col_map.get('attendance')
        branch_col = col_map.get('branch')
        gmail_col = col_map.get('gmail')
        number_col = col_map.get('number')

        if roll_col is None:
            return None

        for row in ws.iter_rows(min_row=2, values_only=True):
            excel_roll = str(row[roll_col]).strip() if row[roll_col] is not None else ""

            if excel_roll.upper() == rollno.upper():
                attendance_value = row[attendance_col] if attendance_col is not None else ""

                if attendance_value is None or attendance_value == "":
                    attendance_display = "N/A"
                else:
                    attendance_display = f"{attendance_value}%"

                return {
                    "rollno": excel_roll,
                    "name": str(row[name_col]).strip() if name_col is not None and row[name_col] is not None else "N/A",
                    "father_name": str(row[father_col]).strip() if father_col is not None and row[father_col] is not None else "N/A",
                    "attendance": attendance_display,
                    "branch": str(row[branch_col]).strip() if branch_col is not None and row[branch_col] is not None else "N/A",
                    "email": str(row[gmail_col]).strip() if gmail_col is not None and row[gmail_col] is not None else "N/A",
                    "phone": str(row[number_col]).strip() if number_col is not None and row[number_col] is not None else "N/A"
                }

    except Exception as e:
        print("Error reading Excel:", e)

    return None


# ---------------- IMAGE HANDLING ----------------
def find_student_photo(rollno):
    possible_names = [
        f"{rollno}.jpg",
        f"{rollno}.jpeg",
        f"{rollno}.png",
        f"{rollno.lower()}.jpg",
        f"{rollno.lower()}.jpeg",
        f"{rollno.lower()}.png",
        f"{rollno.upper()}.jpg",
        f"{rollno.upper()}.jpeg",
        f"{rollno.upper()}.png",
    ]

    for filename in possible_names:
        full_path = os.path.join(STATIC_FOLDER, filename)
        if os.path.exists(full_path):
            return filename

    return None


# ---------------- LOG HELPERS ----------------
def log_action(rollno, action_type):
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()

    now = datetime.now()
    action_date = now.strftime('%Y-%m-%d')
    action_time = now.strftime('%H:%M:%S')

    c.execute('''
        INSERT INTO gatepass_logs (rollno, action_type, action_date, action_time)
        VALUES (?, ?, ?, ?)
    ''', (rollno, action_type, action_date, action_time))

    conn.commit()
    conn.close()


def get_action_summary(action_type):
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    c = conn.cursor()

    today = datetime.now().strftime('%Y-%m-%d')

    c.execute('''
        SELECT COUNT(*) as count
        FROM gatepass_logs
        WHERE action_type = ? AND action_date = ?
    ''', (action_type, today))
    today_count = c.fetchone()['count']

    c.execute('''
        SELECT action_date, rollno, action_time
        FROM gatepass_logs
        WHERE action_type = ?
        ORDER BY action_date DESC, action_time DESC
    ''', (action_type,))
    rows = c.fetchall()

    grouped = {}
    for row in rows:
        action_date = row['action_date']
        if action_date not in grouped:
            grouped[action_date] = []
        grouped[action_date].append({
            'rollno': row['rollno'],
            'time': row['action_time']
        })

    datewise_logs = []
    for action_date, items in grouped.items():
        datewise_logs.append({
            'date': action_date,
            'count': len(items),
            'rollnos': items
        })

    conn.close()

    return {
        'today_count': today_count,
        'datewise_logs': datewise_logs
    }


def generate_csv_report(action_type, title_text):
    summary = get_action_summary(action_type)

    output = io.StringIO()
    writer = csv.writer(output)

    writer.writerow([title_text])
    writer.writerow([])

    writer.writerow(["Today's Count", summary['today_count']])
    writer.writerow([])

    writer.writerow(["Date", "Daily Count", "Roll Number", "Time"])

    for item in summary['datewise_logs']:
        for row in item['rollnos']:
            writer.writerow([item['date'], item['count'], row['rollno'], row['time']])

    csv_data = output.getvalue()
    output.close()
    return csv_data


# ---------------- NETWORK IP ----------------
def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


# ---------------- ROUTES ----------------
@app.route('/')
def home():
    return redirect(url_for('hod'))


@app.route('/hod', methods=['GET', 'POST'])
def hod():
    message = ''
    student = None
    photo = None
    current_rollno = ''

    if request.method == 'POST':
        current_rollno = request.form['rollno'].strip().upper()
        action = request.form.get('action')

        if not current_rollno:
            message = "Please enter a roll number."
            hod_summary = get_action_summary('HOD')
            return render_template(
                'hod.html',
                message=message,
                student=student,
                photo=photo,
                current_rollno=current_rollno,
                summary=hod_summary
            )

        student = get_student_details(current_rollno)
        photo = find_student_photo(current_rollno)

        if not student:
            message = "Student details not found in Excel."
            hod_summary = get_action_summary('HOD')
            return render_template(
                'hod.html',
                message=message,
                student=student,
                photo=photo,
                current_rollno=current_rollno,
                summary=hod_summary
            )

        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute('SELECT approved FROM students WHERE rollno=?', (current_rollno,))
        row = c.fetchone()

        if not row:
            conn.close()
            message = "Student not found in database."
            hod_summary = get_action_summary('HOD')
            return render_template(
                'hod.html',
                message=message,
                student=student,
                photo=photo,
                current_rollno=current_rollno,
                summary=hod_summary
            )

        if action == 'check':
            if row[0] == 1:
                message = f"Student details displayed. Roll Number {current_rollno} is already approved."
            else:
                message = f"Student details displayed for Roll Number {current_rollno}."

        elif action == 'approve':
            if row[0] == 0:
                c.execute('UPDATE students SET approved=1 WHERE rollno=?', (current_rollno,))
                conn.commit()
                log_action(current_rollno, 'HOD')
                message = f"{current_rollno} approved by HOD"
            else:
                message = f"{current_rollno} already approved"

        conn.close()

    hod_summary = get_action_summary('HOD')
    return render_template(
        'hod.html',
        message=message,
        student=student,
        photo=photo,
        current_rollno=current_rollno,
        summary=hod_summary
    )


@app.route('/security', methods=['GET', 'POST'])
def security():
    message = ''
    photo = ''
    student = None
    current_rollno = ''

    if request.method == 'POST':
        current_rollno = request.form['rollno'].strip().upper()

        if not current_rollno:
            message = "Please enter a roll number."
            security_summary = get_action_summary('SECURITY')
            return render_template(
                'security.html',
                message=message,
                photo=photo,
                student=student,
                current_rollno=current_rollno,
                summary=security_summary
            )

        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute('SELECT approved FROM students WHERE rollno=?', (current_rollno,))
        row = c.fetchone()

        if row:
            if row[0] == 1:
                message = 'APPROVED'

                found_photo = find_student_photo(current_rollno)
                if found_photo:
                    photo = found_photo

                student = get_student_details(current_rollno)

                c.execute('UPDATE students SET approved=0 WHERE rollno=?', (current_rollno,))
                conn.commit()

                log_action(current_rollno, 'SECURITY')
            else:
                message = 'NOT APPROVED YET'
        else:
            message = 'Student not found'

        conn.close()

    security_summary = get_action_summary('SECURITY')
    return render_template(
        'security.html',
        message=message,
        photo=photo,
        student=student,
        current_rollno=current_rollno,
        summary=security_summary
    )


@app.route('/download/hod')
def download_hod_report():
    csv_data = generate_csv_report('HOD', 'HOD Approval Report')
    filename = f"hod_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"

    return Response(
        csv_data,
        mimetype='text/csv',
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


@app.route('/download/security')
def download_security_report():
    csv_data = generate_csv_report('SECURITY', 'Security Verification Report')
    filename = f"security_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"

    return Response(
        csv_data,
        mimetype='text/csv',
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


if __name__ == '__main__':
    init_db()

    local_ip = get_local_ip()

    print("\n================ SMART GATE PASS LINKS ================\n")
    print("HOD PANEL LINKS:")
    print("Laptop:  http://127.0.0.1:5000/hod")
    print(f"Network: http://{local_ip}:5000/hod\n")

    print("SECURITY PANEL LINKS:")
    print("Laptop:  http://127.0.0.1:5000/security")
    print(f"Network: http://{local_ip}:5000/security\n")
    print("======================================================\n")

    app.run(debug=True, host='0.0.0.0')