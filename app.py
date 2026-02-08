from flask import Flask, render_template, request, send_file
import sqlite3
import os
import re
import io
from io import BytesIO
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

TOTAL_HOURS = 6  # periods per day

# --------------------------------------------------
# DATABASE CONNECTION
# --------------------------------------------------
def get_db_connection():
    conn = sqlite3.connect("database.db")
    conn.row_factory = sqlite3.Row
    return conn

# --------------------------------------------------
# AUTO CLEAR DATABASE
# --------------------------------------------------
def clear_timetable_data():
    conn = get_db_connection()
    conn.execute("DELETE FROM timetable")
    conn.commit()
    conn.close()

# --------------------------------------------------
# HOME PAGE – FACULTY DROPDOWN
# --------------------------------------------------
@app.route("/")
def index():
    conn = get_db_connection()
    faculties = conn.execute("""
        SELECT DISTINCT faculty
        FROM timetable
        ORDER BY faculty
    """).fetchall()
    conn.close()
    return render_template("index.html", faculties=faculties)

# --------------------------------------------------
# UPLOAD MULTIPLE EXCEL FILES
# --------------------------------------------------
@app.route("/upload", methods=["GET", "POST"])
def upload():
    if request.method == "POST":
        files = request.files.getlist("files[]")

        if not files:
            return "❌ No files uploaded"

        clear_timetable_data()

        for file in files:
            if file.filename.endswith(".xlsx"):
                path = os.path.join(UPLOAD_FOLDER, file.filename)
                file.save(path)
                extract_excel_data(path)

        return "✅ All Excel timetables uploaded and processed successfully"

    return render_template("upload.html")

# --------------------------------------------------
# RESULT PAGE (FACULTY / ALL)
# --------------------------------------------------
@app.route("/result", methods=["POST"])
def result():
    selected = request.form["faculty"]

    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    HOURS = list(range(1, TOTAL_HOURS + 1))

    TIME_MAP = {
        1: "9:30–10:30",
        2: "10:30–11:30",
        3: "11:40–12:40",
        4: "12:40–1:40",
        5: "2:15–3:15",
        6: "3:15–4:15"
    }

    conn = get_db_connection()

    # -------- ALL FACULTIES --------
    if selected.lower() == "all":
        faculties = conn.execute(
            "SELECT DISTINCT faculty FROM timetable ORDER BY faculty"
        ).fetchall()

        all_results = {}

        for f in faculties:
            faculty_name = f["faculty"]

            rows = conn.execute("""
                SELECT day, hour FROM timetable WHERE faculty = ?
            """, (faculty_name,)).fetchall()

            busy = {}
            for r in rows:
                busy.setdefault(r["day"], set()).add(r["hour"])

            daywise = {d: [] for d in DAYS}

            for day in DAYS:
                free = [h for h in HOURS if h not in busy.get(day, set())]
                for i in range(len(free) - 2):
                    if free[i+1] == free[i] + 1 and free[i+2] == free[i] + 2:
                        start = TIME_MAP[free[i]].split("–")[0]
                        end = TIME_MAP[free[i+2]].split("–")[1]
                        daywise[day].append(f"{start} – {end}")

            all_results[faculty_name] = daywise

        conn.close()
        return render_template("result_all.html", all_results=all_results)

    # -------- SINGLE FACULTY --------
    rows = conn.execute("""
        SELECT day, hour FROM timetable WHERE faculty = ?
    """, (selected,)).fetchall()

    conn.close()

    busy = {}
    for r in rows:
        busy.setdefault(r["day"], set()).add(r["hour"])

    daywise = {d: {"one": [], "three": []} for d in DAYS}

    for day in DAYS:
        free = [h for h in HOURS if h not in busy.get(day, set())]

        for h in free:
            daywise[day]["one"].append(TIME_MAP[h])

        for i in range(len(free) - 2):
            if free[i+1] == free[i] + 1 and free[i+2] == free[i] + 2:
                start = TIME_MAP[free[i]].split("–")[0]
                end = TIME_MAP[free[i+2]].split("–")[1]
                daywise[day]["three"].append(f"{start} – {end}")

    return render_template("result.html", faculty=selected, daywise=daywise)

# --------------------------------------------------
# FACULTIES FREE BETWEEN 2:15 – 4:15
# --------------------------------------------------
@app.route("/free_215_415", methods=["POST"])
def free_215_415():
    selected_day = request.form["day"]

    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    REQUIRED = {5, 6}  # 2:15–4:15

    conn = get_db_connection()
    faculties = conn.execute("""
        SELECT DISTINCT faculty FROM timetable ORDER BY faculty
    """).fetchall()

    days_to_check = DAYS if selected_day == "all" else [selected_day]
    result = {}

    for day in days_to_check:
        free_faculties = []

        for f in faculties:
            faculty = f["faculty"]
            rows = conn.execute("""
                SELECT hour FROM timetable WHERE faculty = ? AND day = ?
            """, (faculty, day)).fetchall()

            busy_hours = {r["hour"] for r in rows}

            if REQUIRED.isdisjoint(busy_hours):
                free_faculties.append(faculty)

        result[day] = free_faculties

    conn.close()
    return render_template(
        "free_215_415.html",
        result=result,
        selected_day=selected_day
    )

# --------------------------------------------------
# DOWNLOAD EXCEL – FREE BETWEEN 2:15–4:15 (ALL DAYS)
# -------------------------------------------------

@app.route("/download_free_215_415_excel")
def download_free_215_415_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
    import io

    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    REQUIRED = {5, 6}  # 2:15–4:15

    conn = get_db_connection()
    faculties = conn.execute("""
        SELECT DISTINCT faculty FROM timetable ORDER BY faculty
    """).fetchall()

    # -------- Collect free faculties day-wise --------
    daywise_free = {day: [] for day in DAYS}

    for day in DAYS:
        for f in faculties:
            faculty = f["faculty"]

            rows = conn.execute("""
                SELECT hour FROM timetable WHERE faculty = ? AND day = ?
            """, (faculty, day)).fetchall()

            busy_hours = {r["hour"] for r in rows}

            if REQUIRED.isdisjoint(busy_hours):
                daywise_free[day].append(faculty)

    conn.close()

    # -------- Create Excel --------
    wb = Workbook()
    ws = wb.active
    ws.title = "Free_215_415"

    # Header row (days)
    for col, day in enumerate(DAYS, start=1):
        cell = ws.cell(row=1, column=col)
        cell.value = day
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # Find max rows needed
    max_len = max(len(v) for v in daywise_free.values())

    # Fill faculty names column-wise
    for col, day in enumerate(DAYS, start=1):
        for row in range(max_len):
            value = daywise_free[day][row] if row < len(daywise_free[day]) else ""
            cell = ws.cell(row=row + 2, column=col)
            cell.value = value
            cell.alignment = Alignment(horizontal="center")

    # Column widths
    for col in range(1, 7):
        ws.column_dimensions[chr(64 + col)].width = 22

    # Save to memory
    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)

    return send_file(
        stream,
        as_attachment=True,
        download_name="Faculty_Free_2_15_to_4_15_All_Days.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )



# --------------------------------------------------
# EXCEL EXTRACTION
# --------------------------------------------------
def extract_excel_data(excel_path):
    conn = get_db_connection()
    cur = conn.cursor()

    wb = load_workbook(excel_path)
    sheet = wb.active

    hour_map = {i: i - 1 for i in range(2, 2 + TOTAL_HOURS)}

    IGNORE = {"sports", "library", "free", "lunch", "-", "--", "seminar", "workshop"}

    for r in range(2, sheet.max_row + 1):
        day = sheet.cell(r, 1).value
        if not day:
            continue
        day = str(day).strip().title()

        for col, hour in hour_map.items():
            cell = sheet.cell(r, col).value
            if not cell:
                continue

            value = str(cell).strip()
            low = value.lower()
            if low in IGNORE:
                continue

            is_lab = "lab" in low

            if "(" in value and ")" in value:
                faculty_part = re.search(r"\((.*?)\)", value).group(1)
            elif "–" in value:
                faculty_part = value.split("–", 1)[1]
            else:
                faculty_part = value

            for f in re.split(r"/|,|&", faculty_part):
                faculty = re.sub(r"[^A-Za-z.\s]", "", f).strip()
                if not faculty or faculty.lower() in IGNORE:
                    continue

                cur.execute("""
                    INSERT OR IGNORE INTO timetable
                    (faculty, day, hour, status)
                    VALUES (?, ?, ?, 'Busy')
                """, (faculty, day, hour))

                if is_lab and hour < TOTAL_HOURS:
                    cur.execute("""
                        INSERT OR IGNORE INTO timetable
                        (faculty, day, hour, status)
                        VALUES (?, ?, ?, 'Busy')
                    """, (faculty, day, hour + 1))

    conn.commit()
    conn.close()







@app.route("/download_3hr_free_slots_excel")
def download_3hr_free_slots_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
    import io

    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    HOURS = list(range(1, TOTAL_HOURS + 1))

    TIME_MAP = {
        1: "9:30–10:30",
        2: "10:30–11:30",
        3: "11:40–12:40",
        4: "12:40–1:40",
        5: "2:15–3:15",
        6: "3:15–4:15"
    }

    conn = get_db_connection()
    faculties = conn.execute("""
        SELECT DISTINCT faculty FROM timetable ORDER BY faculty
    """).fetchall()

    # -------- Collect 3-hour slots faculty-wise --------
    wb = Workbook()
    ws = wb.active
    ws.title = "Three_Hour_Free_Slots"

    # Header
    headers = ["Faculty Name"] + DAYS
    ws.append(headers)

    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    for f in faculties:
        faculty = f["faculty"]
        row_data = [faculty]

        rows = conn.execute("""
            SELECT day, hour FROM timetable WHERE faculty = ?
        """, (faculty,)).fetchall()

        busy = {}
        for r in rows:
            busy.setdefault(r["day"], set()).add(r["hour"])

        for day in DAYS:
            free = [h for h in HOURS if h not in busy.get(day, set())]
            slots = []

            for i in range(len(free) - 2):
                if free[i+1] == free[i] + 1 and free[i+2] == free[i] + 2:
                    start = TIME_MAP[free[i]].split("–")[0]
                    end = TIME_MAP[free[i+2]].split("–")[1]
                    slots.append(f"{start} – {end}")

            # New-line separation (no column overflow)
            row_data.append("\n".join(slots))

        ws.append(row_data)

    # Formatting
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

    ws.column_dimensions["A"].width = 25
    for col in ["B", "C", "D", "E", "F", "G"]:
        ws.column_dimensions[col].width = 22

    conn.close()

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)

    return send_file(
        stream,
        as_attachment=True,
        download_name="All_Faculties_3_Hour_Free_Slots.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )





# --------------------------------------------------
# NEW FEATURE: FACULTIES FREE BETWEEN 9:30–1:40
# --------------------------------------------------
@app.route("/free_930_140", methods=["POST"])
def free_930_140():
    selected_day = request.form["day"]

    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    REQUIRED = {1, 2, 3, 4}  # 9:30–1:40

    conn = get_db_connection()
    faculties = conn.execute("""
        SELECT DISTINCT faculty FROM timetable ORDER BY faculty
    """).fetchall()

    days_to_check = DAYS if selected_day == "all" else [selected_day]
    result = {}

    for day in days_to_check:
        free_faculties = []

        for f in faculties:
            faculty = f["faculty"]
            rows = conn.execute("""
                SELECT hour FROM timetable WHERE faculty = ? AND day = ?
            """, (faculty, day)).fetchall()

            busy_hours = {r["hour"] for r in rows}

            # faculty must be free for ALL required hours
            if REQUIRED.isdisjoint(busy_hours):
                free_faculties.append(faculty)

        result[day] = free_faculties

    conn.close()
    return render_template(
        "free_930_140.html",
        result=result,
        selected_day=selected_day
    )





@app.route("/download_free_930_140_excel")
def download_free_930_140_excel():

    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    REQUIRED = {1, 2, 3, 4}  # 9:30 – 1:40

    conn = get_db_connection()

    # Collect free faculties per day
    day_wise = {day: [] for day in DAYS}

    faculties = conn.execute("""
        SELECT DISTINCT faculty FROM timetable ORDER BY faculty
    """).fetchall()

    for day in DAYS:
        for f in faculties:
            faculty = f["faculty"]

            rows = conn.execute("""
                SELECT hour FROM timetable
                WHERE faculty = ? AND day = ?
            """, (faculty, day)).fetchall()

            busy_hours = {r["hour"] for r in rows}

            if REQUIRED.isdisjoint(busy_hours):
                day_wise[day].append(faculty)

    conn.close()

    # CREATE EXCEL
    wb = Workbook()
    ws = wb.active
    ws.title = "Free_9_30_to_1_40"

    # HEADER ROW
    ws.append(DAYS)

    # MAX ROWS NEEDED
    max_len = max(len(v) for v in day_wise.values())

    # FILL DATA COLUMN-WISE (IMPORTANT)
    for i in range(max_len):
        row = []
        for day in DAYS:
            if i < len(day_wise[day]):
                row.append(day_wise[day][i])
            else:
                row.append("")
        ws.append(row)

    # SAVE
    output = BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        download_name="Faculty_Free_9_30_to_1_40_All_Days.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )










# --------------------------------------------------
# RUN
# --------------------------------------------------
if __name__ == "__main__":
    app.run()
