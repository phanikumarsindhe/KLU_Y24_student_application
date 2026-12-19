import csv
import io
import json
import re
import sqlite3
from pathlib import Path

from openpyxl import load_workbook


SCHEMA = """
CREATE TABLE IF NOT EXISTS admins (
    id INTEGER PRIMARY KEY,
    username TEXT NOT NULL UNIQUE,
    password_hash TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS students (
    reg_no TEXT PRIMARY KEY,
    serial TEXT,
    name TEXT NOT NULL,
    mode TEXT,
    gender TEXT,
    category TEXT,
    domicile TEXT,
    nationality TEXT,
    residence TEXT,
    cgpa TEXT,
    backlog_count TEXT,
    student_mobile TEXT,
    aadhaar TEXT,
    father_name TEXT,
    parent_contact TEXT,
    counsellor_emp_no TEXT,
    counsellor_name TEXT,
    counsellor_contact TEXT,
    student_status TEXT,
    status_reason TEXT
);
CREATE TABLE IF NOT EXISTS placement_tracks (
    reg_no TEXT NOT NULL REFERENCES students(reg_no) ON DELETE CASCADE,
    track TEXT NOT NULL,
    PRIMARY KEY (reg_no, track)
);
CREATE TABLE IF NOT EXISTS backlog_records (
    id INTEGER PRIMARY KEY,
    reg_no TEXT NOT NULL,
    student_name TEXT,
    counsellor_emp_no TEXT,
    counsellor_name TEXT,
    backlog_count TEXT,
    course_code TEXT,
    grade_status TEXT,
    backlog_category TEXT,
    academic_year TEXT,
    semester TEXT,
    attempt TEXT,
    parent_communication TEXT,
    remarks TEXT
);
CREATE TABLE IF NOT EXISTS pending_items (
    id INTEGER PRIMARY KEY,
    list_type TEXT NOT NULL,
    reg_no TEXT NOT NULL,
    student_name TEXT,
    counsellor_emp_no TEXT,
    counsellor_name TEXT
);
CREATE TABLE IF NOT EXISTS supplemental_records (
    source TEXT NOT NULL,
    reg_no TEXT NOT NULL,
    row_number INTEGER NOT NULL,
    data_json TEXT NOT NULL,
    PRIMARY KEY (source, reg_no, row_number)
);
CREATE TABLE IF NOT EXISTS supplemental_sources (
    source TEXT PRIMARY KEY,
    columns_json TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS honors_students (
    reg_no TEXT PRIMARY KEY,
    student_name TEXT,
    row_number INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS registration_courses (
    row_number INTEGER PRIMARY KEY,
    data_json TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS student_overrides (
    reg_no TEXT NOT NULL,
    field TEXT NOT NULL,
    value TEXT,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (reg_no, field)
);
CREATE INDEX IF NOT EXISTS idx_students_name ON students(name);
CREATE INDEX IF NOT EXISTS idx_backlogs_reg ON backlog_records(reg_no);
CREATE INDEX IF NOT EXISTS idx_pending_reg ON pending_items(reg_no);
CREATE INDEX IF NOT EXISTS idx_supplemental_reg ON supplemental_records(source, reg_no);
CREATE INDEX IF NOT EXISTS idx_student_overrides_reg ON student_overrides(reg_no);
"""

STUDENT_OVERRIDE_FIELDS = (
    "name", "mode", "gender", "category", "domicile", "nationality", "residence",
    "cgpa", "backlog_count", "student_mobile", "aadhaar", "father_name",
    "parent_contact", "counsellor_emp_no", "counsellor_name", "counsellor_contact",
    "student_status", "status_reason",
)


def clean(value):
    if value is None:
        return None
    value = str(value).strip()
    return value if value and value not in {"\xa0", "None"} else None


def ensure_student_status_columns(db):
    columns = {row[1] for row in db.execute("PRAGMA table_info(students)").fetchall()}
    if "student_status" not in columns:
        db.execute("ALTER TABLE students ADD COLUMN student_status TEXT")
    if "status_reason" not in columns:
        db.execute("ALTER TABLE students ADD COLUMN status_reason TEXT")


def normalize_student_status(value):
    value = clean(value)
    if not value:
        return None
    normalized = re.sub(r"[\s_-]+", " ", value).strip().lower()
    if normalized in {"drop out", "dropout"}:
        return "Dropout"
    if normalized == "left":
        return "Left"
    if normalized == "expired":
        return "Expired"
    return value


def extract_first_sheet_statuses(workbook):
    sheet = workbook.worksheets[0]
    headers = [
        clean(cell)
        for cell in next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
    ]
    reg_index = next(
        (
            index for index, header in enumerate(headers)
            if header and re.sub(r"[^a-z0-9]", "", header.lower()) in {
                "regno", "registrationno", "registrationnumber",
                "studentnumber", "studentid",
            }
        ),
        None,
    )
    status_index = 18
    if reg_index is None or status_index >= sheet.max_column:
        return {}
    statuses = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        reg_no = clean(row[reg_index]) if reg_index < len(row) else None
        status = normalize_student_status(
            row[status_index] if status_index < len(row) else None
        )
        if reg_no:
            statuses[str(reg_no)] = status
    return statuses


def extract_honors_students(workbook):
    sheet = next(
        (sheet for sheet in workbook.worksheets if sheet.title.strip().casefold() == "honors"),
        None,
    )
    if sheet is None:
        return []
    headers = [
        clean(cell)
        for cell in next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
    ]
    normalized = {
        re.sub(r"[^a-z0-9]", "", header.casefold()): index
        for index, header in enumerate(headers) if header
    }
    reg_index = next(
        (normalized[key] for key in ("universityid", "regno", "registrationnumber") if key in normalized),
        None,
    )
    name_index = next(
        (normalized[key] for key in ("name", "studentname") if key in normalized),
        None,
    )
    if reg_index is None:
        raise ValueError("The Honors sheet is missing a University ID column.")
    records = []
    for row_number, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
        reg_no = clean(row[reg_index]) if reg_index < len(row) else None
        if reg_no:
            records.append({
                "reg_no": str(reg_no),
                "student_name": clean(row[name_index]) if name_index is not None and name_index < len(row) else None,
                "row_number": row_number,
            })
    return records


def extract_registration_courses(source):
    workbook = _open_workbook(source)
    try:
        sheet = workbook.worksheets[0]
        header_row = None
        columns = []
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), values_only=True), 1
        ):
            candidate = [clean(cell) for cell in row]
            normalized = {
                re.sub(r"[^a-z0-9]", "", header.casefold())
                for header in candidate if header
            }
            if {"coursebucket", "coursecode", "coursename"} <= normalized:
                header_row = row_number
                columns = [
                    header or f"Column {index + 1}"
                    for index, header in enumerate(candidate)
                ]
                break
        if header_row is None:
            raise ValueError("The 3-2 course workbook is missing its course catalog headers.")
        records = []
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1
        ):
            data = {
                column: clean(row[index]) if index < len(row) else None
                for index, column in enumerate(columns)
            }
            if data.get("COURSE CODE") or data.get("Course Code"):
                records.append({"row_number": row_number, "data": data})
        if not records:
            raise ValueError("No course records were found in the 3-2 course workbook.")
        return columns, records
    finally:
        workbook.close()


def extract_cluster_records(source):
    workbook = _open_workbook(source)
    try:
        sheet = workbook.worksheets[0]
        header_row = None
        columns = []
        normalized_headers = {}
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), values_only=True), 1
        ):
            candidate = [clean(cell) for cell in row]
            normalized = {
                re.sub(r"[^a-z0-9]", "", header.casefold()): index
                for index, header in enumerate(candidate) if header
            }
            if {
                "universityid", "name", "coursecode", "coursedesc",
                "cluster", "section",
            } <= normalized.keys():
                header_row = row_number
                columns = [
                    header or f"Column {index + 1}"
                    for index, header in enumerate(candidate)
                ]
                normalized_headers = normalized
                break
        if header_row is None:
            raise ValueError(
                "The cluster-wise workbook is missing student, course, cluster, or section columns."
            )
        reg_column = normalized_headers["universityid"]
        records = []
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1
        ):
            reg_no = clean(row[reg_column]) if reg_column < len(row) else None
            data = {
                column: clean(row[index]) if index < len(row) else None
                for index, column in enumerate(columns)
            }
            if reg_no and data.get("Cluster") and data.get("CourseCode"):
                cluster_key = re.sub(r"[^a-z0-9]", "", data["Cluster"].casefold())
                if cluster_key not in {"cluster1", "cluster2"}:
                    raise ValueError(
                        f"Unknown cluster '{data['Cluster']}' in row {row_number}."
                    )
                data["Cluster"] = f"Cluster {cluster_key[-1]}"
                records.append({
                    "reg_no": str(reg_no),
                    "row_number": row_number,
                    "data_json": json.dumps(data, ensure_ascii=True),
                })
        if not records:
            raise ValueError("No student cluster assignments were found in the cluster-wise workbook.")
        return columns, records
    finally:
        workbook.close()


def replace_registration_courses(database_path, records):
    db = sqlite3.connect(database_path)
    try:
        db.execute("CREATE TABLE IF NOT EXISTS registration_courses (row_number INTEGER PRIMARY KEY, data_json TEXT NOT NULL)")
        with db:
            db.execute("DELETE FROM registration_courses")
            db.executemany(
                "INSERT INTO registration_courses (row_number, data_json) VALUES (?, ?)",
                [
                    (record["row_number"], json.dumps(record["data"], ensure_ascii=True))
                    for record in records
                ],
            )
    finally:
        db.close()


def load_rows(sheet, header_row, required_headers):
    header = [clean(cell) for cell in next(sheet.iter_rows(
        min_row=header_row, max_row=header_row, values_only=True
    ))]
    normalized = {name.lower(): index for index, name in enumerate(header) if name}
    missing = [name for name in required_headers if name.lower() not in normalized]
    if missing:
        raise ValueError(f"Sheet '{sheet.title}' is missing columns: {', '.join(missing)}")
    for row in sheet.iter_rows(min_row=header_row + 1, values_only=True):
        yield {name.lower(): clean(row[index]) for name, index in normalized.items()}


def value(row, key):
    return row.get(key.lower())


def _open_workbook(source):
    if isinstance(source, bytes):
        source = io.BytesIO(source)
    elif not hasattr(source, "read"):
        source = Path(source)
        if not source.is_file():
            raise FileNotFoundError(f"Workbook not found: {source}")
    return load_workbook(source, read_only=True, data_only=True)


def extract_supplemental_records(source, source_name):
    workbook = _open_workbook(source)
    try:
        sheet = workbook.worksheets[0]
        registration_names = {
            "rollnumber", "rollno", "regno", "registrationno", "registrationnumber",
            "studentnumber", "studentid", "registrationid", "universityid",
        }
        name_names = {"studentname", "nameofstudent", "name"}
        header_row = None
        columns = []
        reg_index = None
        name_index = None
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 30), values_only=True), 1
        ):
            candidate = [clean(cell) for cell in row]
            normalized = [
                re.sub(r"[^a-z0-9]", "", (header or "").lower())
                for header in candidate
            ]
            found = next(
                (index for index, header in enumerate(normalized) if header in registration_names),
                None,
            )
            if found is not None:
                header_row = row_number
                reg_index = found
                name_index = next(
                    (index for index, header in enumerate(normalized) if header in name_names),
                    None,
                )
                columns = []
                used = set()
                for index, header in enumerate(candidate):
                    if not header:
                        header = f"Column {index + 1}"
                    base = header
                    suffix = 2
                    while header.lower() in used:
                        header = f"{base} ({suffix})"
                        suffix += 1
                    used.add(header.lower())
                    columns.append(header)
                break
        if header_row is None or reg_index is None:
            raise ValueError(
                f"The first sheet of the {source_name} workbook has no recognizable "
                "roll-number/registration-number column."
            )

        records = []
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1
        ):
            reg_no = clean(row[reg_index]) if reg_index < len(row) else None
            if not reg_no:
                continue
            data = {
                column: clean(row[index]) if index < len(row) else None
                for index, column in enumerate(columns)
                if index < len(row) or column
            }
            records.append({
                "reg_no": reg_no,
                "student_name": (
                    clean(row[name_index])
                    if name_index is not None and name_index < len(row)
                    else None
                ),
                "row_number": row_number,
                "data_json": json.dumps(data, ensure_ascii=True),
            })
        if not records:
            raise ValueError(f"No roll-number records were found in the {source_name} workbook.")
        return columns, records
    finally:
        workbook.close()


def extract_supplemental_csv_records(source, source_name):
    source = Path(source)
    raw_data = source.read_bytes()
    try:
        text = raw_data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw_data.decode("cp1252")
    rows = list(csv.reader(io.StringIO(text)))
    registration_names = {
        "rollnumber", "rollno", "regno", "registrationno", "registrationnumber",
        "studentnumber", "studentid", "registrationid", "universityid",
    }
    name_names = {"studentname", "nameofstudent", "name"}
    header_row = None
    columns = []
    reg_index = None
    name_index = None
    for row_number, row in enumerate(rows[:30], 1):
        normalized = [
            re.sub(r"[^a-z0-9]", "", (header or "").lower())
            for header in row
        ]
        found = next(
            (index for index, header in enumerate(normalized) if header in registration_names),
            None,
        )
        if found is None:
            continue
        header_row = row_number
        reg_index = found
        name_index = next(
            (index for index, header in enumerate(normalized) if header in name_names),
            None,
        )
        used = set()
        for index, header in enumerate(row):
            header = clean(header) or f"Column {index + 1}"
            base = header
            suffix = 2
            while header.lower() in used:
                header = f"{base} ({suffix})"
                suffix += 1
            used.add(header.lower())
            columns.append(header)
        break
    if header_row is None or reg_index is None:
        raise ValueError(
            f"The {source_name} CSV has no recognizable roll-number/registration-number column."
        )

    records = []
    for row_number, row in enumerate(rows[header_row:], header_row + 1):
        reg_no = clean(row[reg_index]) if reg_index < len(row) else None
        if not reg_no:
            continue
        data = {
            column: clean(row[index]) if index < len(row) else None
            for index, column in enumerate(columns)
        }
        records.append({
            "reg_no": reg_no,
            "student_name": (
                clean(row[name_index])
                if name_index is not None and name_index < len(row)
                else None
            ),
            "row_number": row_number,
            "data_json": json.dumps(data, ensure_ascii=True),
        })
    if not records:
        raise ValueError(f"No roll-number records were found in the {source_name} CSV.")
    return columns, records


def extract_registered_course_records(source):
    source = Path(source)
    if source.suffix.casefold() in {".xlsx", ".xlsm"}:
        return extract_supplemental_records(source, "registered courses")
    return extract_supplemental_csv_records(source, "registered courses")


def replace_supplemental_records(database_path, datasets):
    db = sqlite3.connect(database_path)
    try:
        db.executescript(SCHEMA)
        with db:
            for source, columns, records in datasets:
                db.execute("DELETE FROM supplemental_records WHERE source = ?", (source,))
                db.execute("DELETE FROM supplemental_sources WHERE source = ?", (source,))
                db.execute(
                    "INSERT INTO supplemental_sources (source, columns_json) VALUES (?, ?)",
                    (source, json.dumps(columns, ensure_ascii=True)),
                )
                db.executemany(
                    """INSERT INTO supplemental_records (source, reg_no, row_number, data_json)
                       VALUES (?, ?, ?, ?)""",
                    [
                        (source, record["reg_no"], record["row_number"], record["data_json"])
                        for record in records
                    ],
                )
    finally:
        db.close()


def import_workbook(workbook_path, database_path):
    workbook = _open_workbook(workbook_path)
    try:
        first_sheet_statuses = extract_first_sheet_statuses(workbook)
        honors = extract_honors_students(workbook)
        sheets = {sheet.title.strip().lower(): sheet for sheet in workbook.worksheets}
        main_sheet = sheets.get("y24 counselling data")
        tracks_sheet = sheets.get("hte htr hti students list")
        mode_sheet = sheets.get("crt & non crt list")
        backlog_sheet = sheets.get("backlogs & dt data")
        pending_sheets = [
            (name, sheet)
            for name, sheet in sheets.items()
            if "pending lsit" in name
        ]
        if any(sheet is None for sheet in (main_sheet, tracks_sheet, mode_sheet, backlog_sheet)):
            raise ValueError("Workbook is missing one or more required student data sheets.")

        students = list(load_rows(main_sheet, 1, ["Reg.No", "NAME OF THE STUDENT"]))
        tracks = list(load_rows(tracks_sheet, 2, ["STUDENT_ID", "STUDENT NAME", "ADMITTED BRANCH"]))
        modes = list(load_rows(mode_sheet, 2, ["Reg.No", "NAME OF THE STUDENT", "Mode"]))
        mode_records = [
            {
                "reg_no": str(value(row, "Reg.No")),
                "row_number": row_number,
                "data_json": json.dumps(
                    {"Mode": value(row, "Mode")},
                    ensure_ascii=True,
                ),
            }
            for row_number, row in enumerate(modes, 3)
            if value(row, "Reg.No") and value(row, "Mode")
        ]
        backlogs = list(load_rows(backlog_sheet, 1, ["Student Number", "Student Name", "Course Code"]))
        pending = []
        for list_type, sheet in pending_sheets:
            header_row = next(
                index for index, row in enumerate(sheet.iter_rows(values_only=True), 1)
                if any(clean(cell) and str(clean(cell)).lower() == "reg.no" for cell in row)
            )
            pending.extend(
                (list_type, row)
                for row in load_rows(sheet, header_row, ["Reg.No", "NAME OF THE STUDENT"])
            )

        database_path = Path(database_path)
        database_path.parent.mkdir(parents=True, exist_ok=True)
        db = sqlite3.connect(database_path)
        db.execute("PRAGMA foreign_keys = ON")
        try:
            db.executescript(SCHEMA)
            ensure_student_status_columns(db)
            with db:
                for table in ("placement_tracks", "backlog_records", "pending_items", "students"):
                    db.execute(f"DELETE FROM {table}")
                db.execute("DELETE FROM honors_students")
                db.execute(
                    "DELETE FROM supplemental_records WHERE source = 'crt_students'"
                )
                db.execute(
                    """INSERT OR REPLACE INTO supplemental_sources (source, columns_json)
                       VALUES ('crt_students', ?)""",
                    (json.dumps(["Mode"]),),
                )
                db.executemany(
                    """INSERT INTO supplemental_records
                       (source, reg_no, row_number, data_json)
                       VALUES ('crt_students', ?, ?, ?)""",
                    [
                        (row["reg_no"], row["row_number"], row["data_json"])
                        for row in mode_records
                    ],
                )
                db.executemany(
                    """INSERT INTO honors_students (reg_no, student_name, row_number)
                       VALUES (?, ?, ?)""",
                    [
                        (row["reg_no"], row["student_name"], row["row_number"])
                        for row in honors
                    ],
                )
                imported_students = 0
                imported_tracks = 0
                for row in students:
                    reg_no = value(row, "Reg.No")
                    name = value(row, "NAME OF THE STUDENT")
                    if not reg_no or not name:
                        continue
                    status = first_sheet_statuses.get(str(reg_no))
                    db.execute(
                        """INSERT INTO students VALUES (
                            ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                        )""",
                        (
                            reg_no, value(row, "S.No"), name, value(row, "Mode"),
                            value(row, "Gender"), value(row, "Category"),
                            value(row, "State of Domicile"), value(row, "Nationality"),
                            value(row, "Hostler/ DayScholar"), value(row, "CGPA"),
                            value(row, "Backlog Count"), value(row, "Student Mobile Number"),
                            value(row, "AAdhar Number"), value(row, "Father Name"),
                            value(row, "Parent Contact No"), value(row, "Emp No"),
                            value(row, "Counsellor Name"), value(row, "Counsellor Contact Number"),
                            status, status,
                        ),
                    )
                    imported_students += 1

                for row in tracks:
                    reg_no = value(row, "STUDENT_ID")
                    track = value(row, "ADMITTED BRANCH")
                    if reg_no and track and track.upper() in {"HTE", "HTR", "HTI"}:
                        exists = db.execute(
                            "SELECT 1 FROM students WHERE reg_no = ?", (reg_no,)
                        ).fetchone()
                        if not exists:
                            db.execute(
                                "INSERT INTO students (reg_no, name) VALUES (?, ?)",
                                (reg_no, value(row, "STUDENT NAME") or reg_no),
                            )
                            imported_students += 1
                        db.execute(
                            "INSERT OR IGNORE INTO placement_tracks (reg_no, track) VALUES (?, ?)",
                            (reg_no, track.upper()),
                        )
                        imported_tracks += 1

                for row in modes:
                    reg_no, mode = value(row, "Reg.No"), value(row, "Mode")
                    if reg_no and mode and mode.upper() != "#N/A" and db.execute(
                        "SELECT 1 FROM students WHERE reg_no = ?", (reg_no,)
                    ).fetchone():
                        db.execute(
                            "UPDATE students SET mode = ?, cgpa = COALESCE(?, cgpa) WHERE reg_no = ?",
                            (mode, value(row, "CGPA"), reg_no),
                        )

                for row in backlogs:
                    reg_no = value(row, "Student Number")
                    if not reg_no:
                        continue
                    db.execute(
                        """INSERT INTO backlog_records (
                            reg_no, student_name, counsellor_emp_no, counsellor_name,
                            backlog_count, course_code, grade_status, backlog_category,
                            academic_year, semester, attempt, parent_communication, remarks
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                        (
                            reg_no, value(row, "Student Name"), value(row, "Counsellor Emp No"),
                            value(row, "Counsellor Name"), value(row, "Backlog Count"),
                            value(row, "Course Code"), value(row, "Grade / Status"),
                            value(row, "Backlog Category"), value(row, "Academic Year"),
                            value(row, "Semester"), value(row, "Attempt"),
                            value(row, "Parents Communication(Yes/No)"), value(row, "Remarks"),
                        ),
                    )

                for list_type, row in pending:
                    reg_no = value(row, "Reg.No")
                    if reg_no:
                        db.execute(
                            """INSERT INTO pending_items
                               (list_type, reg_no, student_name, counsellor_emp_no, counsellor_name)
                               VALUES (?, ?, ?, ?, ?)""",
                            (
                                list_type, reg_no, value(row, "NAME OF THE STUDENT"),
                                value(row, "Emp No"), value(row, "Counsellor Name"),
                            ),
                        )

                overrides = db.execute(
                    "SELECT reg_no, field, value FROM student_overrides"
                ).fetchall()
                for reg_no, field, override_value in overrides:
                    if field in STUDENT_OVERRIDE_FIELDS:
                        db.execute(
                            f"UPDATE students SET {field} = ? WHERE reg_no = ?",
                            (override_value, reg_no),
                        )

            return (
                f"Imported {imported_students} searchable students ({len(students)} with master details), "
                f"{imported_tracks} placement rows, "
                f"{len(backlogs)} backlog rows, and {len(pending)} pending-course rows "
                f"into {database_path}."
            )
        finally:
            db.close()
    finally:
        workbook.close()
