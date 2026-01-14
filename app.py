from flask import Flask, render_template, request, jsonify, url_for
import openpyxl
import os
import datetime

app = Flask(__name__)
EXCEL_FILE = "ToDoList.xlsx"
SECTIONS = ["To Do", "In Progress", "Completed"]
MARKER_FILE = "last_run.txt"


def init_excel():
    """Ensure the Excel file exists."""
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]
        wb.save(EXCEL_FILE)


def get_sheets():
    """Return all sheet names."""
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    return wb.sheetnames


def load_tasks():
    """
    Load tasks from Excel into a dict of:
    { sheet_name: { "To Do": [...], "In Progress": [...], "Completed": [...] } }
    Each task: {title, notes, severity, due_date}
    """
    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)
    tasks = {}
    for sheet in wb.sheetnames:
        tasks[sheet] = {sec: [] for sec in SECTIONS}
        ws = wb[sheet]
        # Header expected: Section, Task, Notes, Severity, DueDate
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row:
                continue

            # Backward compatible: 3 columns (old) or 5 columns (new)
            if len(row) >= 5:
                section, title, notes, severity, due_date = row[:5]
            elif len(row) == 3:
                section, title, notes = row
                severity, due_date = "", ""
            else:
                continue

            if not title:
                continue

            sec = section if section in SECTIONS else "To Do"
            tasks[sheet][sec].append(
                {
                    "title": title,
                    "notes": notes or "",
                    "severity": severity or "",
                    "due_date": due_date or "",
                }
            )
    return tasks


def save_tasks(tasks):
    """Persist tasks back to Excel."""
    init_excel()
    wb = openpyxl.Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    for sheet, sections in tasks.items():
        ws = wb.create_sheet(title=sheet)
        ws.append(["Section", "Task", "Notes", "Severity", "DueDate"])
        for section in SECTIONS:
            for task in sections.get(section, []):
                ws.append(
                    [
                        section,
                        task.get("title", ""),
                        task.get("notes", ""),
                        task.get("severity", ""),
                        task.get("due_date", ""),
                    ]
                )
    wb.save(EXCEL_FILE)


def clear_completed_if_new_day(tasks):
    """
    Once per day, clear the 'Completed' column on all sheets.
    Uses a marker file with today's date.
    """
    today = datetime.date.today().isoformat()
    last_run = None
    if os.path.exists(MARKER_FILE):
        with open(MARKER_FILE, "r") as f:
            last_run = f.read().strip()

    if last_run != today:
        for sheet in tasks:
            tasks[sheet]["Completed"] = []
        save_tasks(tasks)
        with open(MARKER_FILE, "w") as f:
            f.write(today)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/tasks", methods=["GET", "POST"])
def tasks_api():
    if request.method == "GET":
        tasks = load_tasks()
        clear_completed_if_new_day(tasks)
        return jsonify(tasks)

    # POST: save tasks
    tasks = request.get_json(force=True) or {}
    # Normalize structure server-side
    for sheet, sections in list(tasks.items()):
        if sheet is None:
            continue
        if not isinstance(sections, dict):
            tasks[sheet] = {sec: [] for sec in SECTIONS}
            continue
        for sec in SECTIONS:
            tasks[sheet].setdefault(sec, [])
    save_tasks(tasks)
    return jsonify({"status": "success"})


@app.route("/api/sheets", methods=["GET", "POST", "DELETE"])
def sheets_api():
    if request.method == "GET":
        return jsonify(get_sheets())

    data = request.get_json(force=True) or {}
    sheet_name = (data.get("name") or "").strip()
    if not sheet_name:
        return jsonify({"status": "error", "message": "Sheet name required"}), 400

    init_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE)

    if request.method == "POST":
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(title=sheet_name)
            ws.append(["Section", "Task", "Notes", "Severity", "DueDate"])
            wb.save(EXCEL_FILE)
        return jsonify({"status": "added", "sheets": wb.sheetnames})

    if request.method == "DELETE":
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
            wb.save(EXCEL_FILE)
        return jsonify({"status": "removed", "sheets": wb.sheetnames})


if __name__ == "__main__":
    init_excel()
    # For local use, 127.0.0.1:5000 is fine; debug=True enables auto-reload [web:14].
    app.run(debug=True)
