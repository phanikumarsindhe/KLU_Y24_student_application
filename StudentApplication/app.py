import csv
import io
import json
import os
import secrets
import sqlite3
import re
from functools import wraps
from pathlib import Path
from urllib.parse import urlparse

from flask import (
    Flask,
    Response,
    abort,
    flash,
    g,
    redirect,
    render_template,
    request,
    session,
    url_for,
)
from werkzeug.security import check_password_hash, generate_password_hash

from data_import import (
    SCHEMA,
    ensure_student_status_columns,
    extract_cluster_records,
    extract_registered_course_records,
    extract_registration_courses,
    extract_supplemental_records,
    import_workbook,
    replace_registration_courses,
    replace_supplemental_records,
)


ROOT = Path(__file__).resolve().parent
INSTANCE = ROOT / "instance"
DB_PATH = INSTANCE / "students.sqlite3"
LOCAL_DATA_CONFIG_PATH = ROOT / "config.json"
DEFAULT_DATA_DIRECTORY = Path(r"D:\Y24")
DEFAULT_MASTER_WORKBOOK = "Y24 STUDNETS MASTER DATA.xlsx"
DEFAULT_REGISTERED_COURSES_CSV = "StudentRegisteredCoursesList_1797221862.csv.xlsx"
DEFAULT_SPECIALIZATIONS_WORKBOOK = "Y24 3-1 Courses Specialization courses.xlsx"
DEFAULT_THREE_TWO_COURSES_WORKBOOK = "Y24_3_1_Evensem_subjects.xlsx"
DEFAULT_CLUSTER_DATA_WORKBOOK = "Y24 3-1 Courses Cluster wise Data.xlsx"
DEFAULT_PHYSICS_COMPLETED_WORKBOOK = "physics_y24_completed.xlsx"
STUDENT_EDITABLE_FIELDS = (
    "name",
    "mode",
    "gender",
    "category",
    "domicile",
    "nationality",
    "residence",
    "cgpa",
    "backlog_count",
    "student_mobile",
    "aadhaar",
    "father_name",
    "parent_contact",
    "counsellor_emp_no",
    "counsellor_name",
    "counsellor_contact",
    "student_status",
    "status_reason",
)
SORT_COLUMNS = {
    "reg_no": "s.reg_no COLLATE NOCASE",
    "name": "s.name COLLATE NOCASE",
    "mode": "s.mode COLLATE NOCASE",
    "cgpa": "CAST(s.cgpa AS REAL)",
}


def sort_clause(default, allowed):
    key = request.args.get("sort", default)
    if key not in allowed:
        key = default
    direction = request.args.get("direction", "asc").lower()
    if direction not in {"asc", "desc"}:
        direction = "asc"
    return f"{allowed[key]} {direction.upper()}", key, direction


def sort_link(
    endpoint, sort_key, current_sort, direction,
    sort_param="sort", direction_param="direction", **filters
):
    next_direction = "desc" if current_sort == sort_key and direction == "asc" else "asc"
    filters[sort_param] = sort_key
    filters[direction_param] = next_direction
    return url_for(endpoint, **filters)


def normalized_person_name(name):
    return re.sub(r"[^a-z0-9]", "", (name or "").lower())


def is_excluded_student_status(status):
    normalized = re.sub(r"[\s_-]+", "", str(status or "")).upper()
    return normalized in {"LEFT", "EXPIRED", "DROPOUT"}


def active_student_condition(alias="s"):
    return (
        f"UPPER(REPLACE(REPLACE(REPLACE(TRIM(COALESCE({alias}.student_status, '')), "
        "' ', ''), '-', ''), '_', '')) NOT IN ('LEFT', 'EXPIRED', 'DROPOUT')"
    )


def specialization_key(value):
    normalized = re.sub(r"\band\b", "", (value or "").casefold())
    key = re.sub(r"[^a-z0-9]", "", normalized)
    if key == "datascienceengineeringforai":
        return "dataengineeringforai"
    return key


def course_field(course, name):
    normalized_name = re.sub(r"[^a-z0-9]", "", name.casefold())
    return next(
        (
            value for key, value in course.items()
            if re.sub(r"[^a-z0-9]", "", key.casefold()) == normalized_name
            or (
                normalized_name == "specialization"
                and re.sub(r"[^a-z0-9]", "", key.casefold()) == "specalization"
            )
        ),
        None,
    )


def required_registration_courses(courses, specialization, is_hti, is_honors):
    selected = []
    student_specialization = specialization_key(specialization)
    for course in courses:
        bucket = (course_field(course, "Course Bucket") or "").strip().upper()
        category = (course_field(course, "Course Category") or "").strip().upper()
        course_specialization = course_field(course, "Specialization") or ""
        if bucket in {"C0", "C3", "C5"}:
            selected.append(course)
        elif bucket in {"C1", "C2"} and student_specialization and (
            specialization_key(course_specialization) == student_specialization
        ):
            selected.append(course)
        elif bucket == "C6" and (
            (is_hti and category == "HIC")
            or (is_honors and specialization_key(course_specialization) == "honors")
        ):
            selected.append(course)
    bucket_order = {"C0": 0, "C1": 1, "C2": 2, "C3": 3, "C5": 4, "C6": 5}
    selected.sort(
        key=lambda course: (
            bucket_order.get((course_field(course, "Course Bucket") or "").upper(), 6),
            str(course_field(course, "Course Code") or "").casefold(),
        )
    )
    return selected


def course_measure(course, field):
    value = course_field(course, field)
    if value is None or str(value).strip() == "":
        return 0.0
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError as error:
        code = course_field(course, "Course Code") or "unknown course"
        raise ValueError(
            f"Course {code} has a non-numeric {field} value: {value!r}."
        ) from error


def registration_course_load(required_courses, registration_rows, catalog_by_code):
    required_by_code = {
        str(course_field(course, "Course Code") or "").strip().upper(): course
        for course in required_courses
        if course_field(course, "Course Code")
    }
    registered_by_code = {}
    registered_components = {}
    for row in registration_rows:
        code = str(row.get("CourseCode") or "").strip().upper()
        if not code:
            continue
        registered_by_code[code] = catalog_by_code.get(code)
        component = str(row.get("LTPS") or "").strip().upper()
        if code in catalog_by_code and component in {"L", "T", "P", "S"}:
            registered_components.setdefault(code, set()).add(component)

    required_credits = sum(
        course_measure(course, "CR") for course in required_by_code.values()
    )
    required_hours = sum(
        course_measure(course, "CH") for course in required_by_code.values()
    )
    registered_credits = sum(
        course_measure(course, "CR")
        for course in registered_by_code.values()
        if course is not None
    )
    registered_hours = sum(
        course_measure(catalog_by_code[code], component)
        for code, components in registered_components.items()
        for component in components
    )
    credit_variance = registered_credits - required_credits
    hour_variance = registered_hours - required_hours

    def display(value, signed=False):
        if abs(value) < 1e-9:
            value = 0
        return f"{value:+g}" if signed else f"{value:g}"

    return {
        "required_credits": required_credits,
        "registered_credits": registered_credits,
        "required_hours": required_hours,
        "registered_hours": registered_hours,
        "credit_variance": credit_variance,
        "hour_variance": hour_variance,
        "display": {
            "required_credits": display(required_credits),
            "registered_credits": display(registered_credits),
            "required_hours": display(required_hours),
            "registered_hours": display(registered_hours),
            "credit_variance": display(credit_variance, signed=True),
            "hour_variance": display(hour_variance, signed=True),
        },
    }


def course_sections(course, cluster):
    section_range = (1, 31) if cluster == "1" else (51, 74)
    sections = []
    for column, count in course.items():
        match = re.fullmatch(r"S-(\d+)", column.strip(), re.IGNORECASE)
        if not match or not section_range[0] <= int(match.group(1)) <= section_range[1]:
            continue
        if count is None or str(count).strip() in {"", "0", "0.0"}:
            continue
        sections.append((int(match.group(1)), column.strip()))
    return ", ".join(section for _, section in sorted(sections))


def preferred_student_cluster(records):
    clusters = {
        str(record.get("Cluster") or "").strip()
        for record in records
        if str(record.get("Cluster") or "").strip() in {"Cluster 1", "Cluster 2"}
    }
    pe1_clusters = {
        str(record.get("Cluster") or "").strip()
        for record in records
        if str(record.get("Bucket Group") or "").strip().upper() == "PE1"
        and str(record.get("Cluster") or "").strip() in {"Cluster 1", "Cluster 2"}
    }
    if len(pe1_clusters) == 1:
        return next(iter(pe1_clusters))
    if not pe1_clusters and len(clusters) == 1:
        return next(iter(clusters))
    return None


def registration_section_number(section):
    match = re.match(r"^\s*S-(\d+)(?:-|$)", str(section or ""), re.IGNORECASE)
    return int(match.group(1)) if match else None


def registration_student_context(db, reg_no):
    student = db.execute(
        "SELECT reg_no, name, counsellor_name, student_status FROM students WHERE reg_no = ?",
        (reg_no,),
    ).fetchone()
    if student is None or is_excluded_student_status(student["student_status"]):
        return None
    specialization_row = db.execute(
        """SELECT data_json FROM supplemental_records
           WHERE source = 'specializations' AND reg_no = ?
           ORDER BY row_number LIMIT 1""",
        (reg_no,),
    ).fetchone()
    specialization = ""
    if specialization_row:
        specialization_data = json.loads(specialization_row["data_json"])
        specialization = next(
            (
                value for key, value in specialization_data.items()
                if re.sub(r"[^a-z0-9]", "", key.casefold()) == "specialization"
            ),
            "",
        ) or ""
    is_hti = db.execute(
        """SELECT 1 FROM placement_tracks
           WHERE reg_no = ? AND UPPER(TRIM(track)) = 'HTI'""",
        (reg_no,),
    ).fetchone() is not None
    is_honors = db.execute(
        "SELECT 1 FROM honors_students WHERE reg_no = ?", (reg_no,)
    ).fetchone() is not None
    cluster_rows = db.execute(
        """SELECT data_json FROM supplemental_records
           WHERE source = 'cluster_assignments' AND reg_no = ?""",
        (reg_no,),
    ).fetchall()
    cluster = preferred_student_cluster(
        [json.loads(row["data_json"]) for row in cluster_rows]
    )
    return {
        "student": student,
        "specialization": specialization,
        "is_hti": is_hti,
        "is_honors": is_honors,
        "cluster": cluster,
    }


def excluded_registration_students(db):
    return {
        str(row["reg_no"]).strip()
        for row in db.execute(
            """SELECT DISTINCT reg_no FROM placement_tracks
               WHERE UPPER(TRIM(track)) IN ('HTI', 'HTE', 'HTR')"""
        )
    }


def registered_3_2_student_ids(db):
    return {
        str(row["reg_no"]).strip()
        for row in db.execute(
            """SELECT DISTINCT reg_no FROM supplemental_records
               WHERE source = 'courses'
                 AND json_extract(data_json, '$.AcademicYear') = '2026-2027'
                 AND LOWER(TRIM(COALESCE(
                     json_extract(data_json, '$.Semester'), ''
                 ))) = 'even sem'
                 AND TRIM(COALESCE(
                     json_extract(data_json, '$."Study Year"'), ''
                 )) = '3'
                 AND UPPER(TRIM(COALESCE(
                     json_extract(data_json, '$.CourseCode'), ''
                 ))) <> 'VAC-3'
                 AND TRIM(reg_no) <> ''"""
        )
    }


def counsellor_registration_counts(db, registered_student_ids):
    tracks_by_student = {}
    for row in db.execute(
        """SELECT DISTINCT reg_no, UPPER(TRIM(track)) AS track
           FROM placement_tracks
           WHERE UPPER(TRIM(track)) IN ('HTE', 'HTR', 'HTI')"""
    ):
        reg_no = str(row["reg_no"]).strip()
        tracks_by_student.setdefault(reg_no, set()).add(row["track"])
    groups = {}
    counted_student_ids = set()

    def get_group(name):
        display_name = str(name or "").strip() or "Unassigned"
        identity = normalized_person_name(display_name) or "unassigned"
        return groups.setdefault(
            identity,
            {
                "name": display_name,
                "name_counts": {},
                "registered": 0,
                "pending": 0,
                "total": 0,
                "regular": 0,
                "hte": 0,
                "htr": 0,
                "hti": 0,
            },
        )

    def add_student(reg_no, counsellor_name):
        group = get_group(counsellor_name)
        counsellor_name = str(counsellor_name or "").strip()
        if counsellor_name:
            group["name_counts"][counsellor_name] = (
                group["name_counts"].get(counsellor_name, 0) + 1
            )
        group["registered" if reg_no in registered_student_ids else "pending"] += 1
        group["total"] += 1
        tracks = tracks_by_student.get(reg_no, set())
        if tracks:
            for track in tracks:
                group[track.lower()] += 1
        else:
            group["regular"] += 1

    excluded_status_ids = {
        str(row["reg_no"]).strip()
        for row in db.execute(
            f"SELECT reg_no FROM students s WHERE NOT ({active_student_condition('s')})"
        )
    }
    for student in db.execute(
        f"""SELECT reg_no, name, counsellor_name FROM students s
            WHERE {active_student_condition('s')}"""
    ):
        reg_no = str(student["reg_no"]).strip()
        counted_student_ids.add(reg_no)
        add_student(reg_no, student["counsellor_name"])

    for reg_no in registered_student_ids - counted_student_ids - excluded_status_ids:
        add_student(reg_no, "Unassigned")

    counsellors = []
    for identity, group in groups.items():
        name = (
            "Unassigned"
            if identity == "unassigned"
            else sorted(
                group["name_counts"],
                key=lambda value: (-group["name_counts"][value], value.casefold()),
            )[0]
        )
        counsellors.append({
            "name": name,
            "registered": group["registered"],
            "pending": group["pending"],
            "total": group["total"],
            "regular": group["regular"],
            "hte": group["hte"],
            "htr": group["htr"],
            "hti": group["hti"],
        })
    counsellors.sort(key=lambda group: group["name"].casefold())
    return counsellors


DEVIATION_REPORT_COLUMNS = (
    "ProfileID",
    "University ID",
    "Name",
    "CourseCode",
    "LTPS",
    "CourseDesc",
    "Bucket Group",
    "Course Nature",
    "AcademicYear",
    "Semester",
    "Study Year",
    "Section",
    "RegisterDate",
    "course ref id",
    "Offered To",
    "Offered By",
    "Required Credits (CR)",
    "Registered Credits (CR)",
    "Required Course Hours (CH)",
    "Registered Course Hours (L+T+P+S)",
    "Credit Difference",
    "Course Hour Difference",
    "remarks",
)


def analyze_3_2_registrations(db, registration_rows, catalog):
    registration_rows = [
        row for row in registration_rows
        if str(row.get("CourseCode") or "").strip().upper() != "VAC-3"
    ]
    catalog = [
        course for course in catalog
        if str(course_field(course, "Course Code") or "").strip().upper() != "VAC-3"
    ]
    catalog_by_code = {
        str(course_field(course, "Course Code") or "").strip().upper(): course
        for course in catalog
        if course_field(course, "Course Code")
    }
    excluded_tracks = excluded_registration_students(db)
    excluded_statuses = {
        str(row["reg_no"]).strip()
        for row in db.execute(
            f"SELECT reg_no FROM students s WHERE NOT ({active_student_condition('s')})"
        )
    }
    completed_physics_students = {
        str(row["reg_no"]).strip()
        for row in db.execute(
            "SELECT reg_no FROM supplemental_records WHERE source = 'physics_completed'"
        )
    }
    physics_course = catalog_by_code.get("22PH1005")
    registrations_by_student = {}
    for row in registration_rows:
        reg_no = str(row.get("University ID") or "").strip()
        if (
            reg_no
            and reg_no not in excluded_tracks
            and reg_no not in excluded_statuses
        ):
            registrations_by_student.setdefault(reg_no, []).append(row)

    findings = []
    student_summaries = {}
    load_comparable_students = set()

    def add_finding(
        reg_no, name, category, code="", bucket="", component="", cluster="",
        details="", source_record=None, catalog_course=None, suggested_course=None,
        component_records=None, specialization="",
    ):
        findings.append({
            "reg_no": reg_no,
            "name": name or "—",
            "category": category,
            "course_code": code or "—",
            "bucket": bucket or "—",
            "component": component or "—",
            "cluster": cluster or "—",
            "details": details,
            "source_record": source_record,
            "catalog_course": catalog_course,
            "suggested_course": suggested_course,
            "component_records": component_records or [],
            "specialization": specialization,
            "course_load": student_summaries.get(reg_no, {}).get("course_load", {}),
        })

    for reg_no, rows in registrations_by_student.items():
        context = registration_student_context(db, reg_no)
        student = context["student"] if context else None
        name = (student["name"] if student else None) or rows[0].get("Name") or "—"
        specialization = context["specialization"] if context else ""
        cluster = context["cluster"] if context else None
        if context and specialization:
            load_comparable_students.add(reg_no)
        cluster_number = cluster.rsplit(" ", 1)[-1] if cluster else ""
        selected_codes = {
            str(row.get("CourseCode") or "").strip().upper()
            for row in rows
            if row.get("CourseCode")
        }
        required_courses = (
            required_registration_courses(
                catalog, specialization, context["is_hti"], context["is_honors"]
            )
            if context
            else []
        )
        if reg_no not in completed_physics_students and physics_course:
            required_courses.append(physics_course)
        course_load = registration_course_load(required_courses, rows, catalog_by_code)
        if not context or not specialization:
            for field in (
                "required_credits", "required_hours", "credit_variance", "hour_variance"
            ):
                course_load["display"][field] = "—"
        student_summaries[reg_no] = {
            "reg_no": reg_no,
            "name": name,
            "specialization": specialization or "—",
            "cluster": cluster or "—",
            "registered_course_count": len(selected_codes),
            "finding_counts": {},
            "course_load": course_load,
        }
        grouped_courses = {}
        specialization_checked = set()

        if not context:
            add_finding(
                reg_no, name, "Needs review", details="Student profile was not found.",
                source_record=rows[0],
            )
        if context and not specialization:
            add_finding(
                reg_no, name, "Needs review",
                details="Specialization is unavailable; PE2/PE3 selections cannot be verified.",
                source_record=rows[0],
            )
        if context and not cluster:
            add_finding(
                reg_no, name, "Needs review",
                details="A unique cluster could not be determined from the student's PE1 record.",
                source_record=rows[0],
            )

        for row in rows:
            code = str(row.get("CourseCode") or "").strip().upper()
            if not code:
                continue
            bucket = str(row.get("Bucket Group") or "").strip().upper()
            component = str(row.get("LTPS") or "").strip().upper()
            section = str(row.get("Section") or "").strip()
            course = catalog_by_code.get(code)
            grouped_courses.setdefault(code, []).append((component, section))

            if bucket in {"PE2", "PE3"} and specialization and code not in specialization_checked:
                specialization_checked.add(code)
                if course is None:
                    add_finding(
                        reg_no, name, "Wrong specialization",
                        code, bucket, component, cluster,
                        "Selected specialization course is not present in the 3-2 catalog.",
                        source_record=row,
                        specialization=specialization,
                    )
                else:
                    course_bucket = str(course_field(course, "Course Bucket") or "").strip().upper()
                    course_specialization = course_field(course, "Specialization") or ""
                    expected_bucket = {"PE2": "C1", "PE3": "C2"}[bucket]
                    suggested_course = next(
                        (
                            candidate for candidate in catalog
                            if str(course_field(candidate, "Course Bucket") or "").strip().upper()
                            == expected_bucket
                            and specialization_key(
                                course_field(candidate, "Specialization") or ""
                            ) == specialization_key(specialization)
                        ),
                        None,
                    )
                    if (
                        course_bucket != expected_bucket
                        or specialization_key(course_specialization)
                        != specialization_key(specialization)
                    ):
                        add_finding(
                            reg_no, name, "Wrong specialization",
                            code, bucket, component, cluster,
                            f"Catalog specialization: {course_specialization or 'not specified'}; "
                            f"student specialization: {specialization}.",
                            source_record=row,
                            catalog_course=course,
                            suggested_course=suggested_course,
                            specialization=specialization,
                        )

            if course and cluster_number:
                section_number = registration_section_number(section)
                allowed_sections = set(course_sections(course, cluster_number).split(", "))
                selected_base = f"S-{section_number}" if section_number is not None else ""
                if not selected_base or selected_base not in allowed_sections:
                    allowed_text = ", ".join(sorted(
                        allowed_sections,
                        key=lambda item: int(item[2:]) if item[2:].isdigit() else item,
                    )) or "none listed"
                    add_finding(
                        reg_no, name, "Wrong cluster section",
                        code, bucket, component, cluster,
                        f"Selected {section or 'no section'}; available in {cluster}: {allowed_text}.",
                        source_record=row,
                        catalog_course=course,
                        specialization=specialization,
                    )

        for code, component_rows in grouped_courses.items():
            component_sections = {}
            for component, section in component_rows:
                number = registration_section_number(section)
                if component and number is not None:
                    component_sections.setdefault(component, set()).add(number)
            selected_sections = {
                number for numbers in component_sections.values() for number in numbers
            }
            if len(selected_sections) > 1:
                breakdown = ", ".join(
                    f"{component}: {', '.join(f'S-{number}' for number in sorted(numbers))}"
                    for component, numbers in sorted(component_sections.items())
                )
                add_finding(
                    reg_no, name, "Component section mismatch",
                    code, component=", ".join(sorted(component_sections)), cluster=cluster,
                    details=f"Components for this course use different sections ({breakdown}).",
                    source_record=next(
                        (row for row in rows
                         if str(row.get("CourseCode") or "").strip().upper() == code),
                        None,
                    ),
                    catalog_course=catalog_by_code.get(code),
                    component_records=[
                        {
                            "component": component,
                            "section": section,
                        }
                        for component, section in component_rows
                    ],
                    specialization=specialization,
                )

        if context:
            for course in required_courses:
                code = str(course_field(course, "Course Code") or "").strip().upper()
                if code and code not in selected_codes:
                    details = (
                        "Engineering Physics (22PH1005) is not registered in the "
                        "2026-2027 Even Sem, Year 3 export."
                        if code == "22PH1005"
                        else "Required by the 3-2 catalog and student category, but not found in the registration export."
                    )
                    add_finding(
                        reg_no, name, "Required course missing", code,
                        str(course_field(course, "Course Bucket") or ""),
                        cluster=cluster,
                        details=details,
                        catalog_course=course,
                        specialization=specialization,
                    )

    for reg_no, summary in student_summaries.items():
        rows = registrations_by_student[reg_no]
        selected_codes = {
            str(row.get("CourseCode") or "").strip().upper() for row in rows
        }
        physics_is_missing = (
            reg_no not in completed_physics_students
            and "22PH1005" not in selected_codes
            and not any(
                finding["reg_no"] == reg_no
                and finding["category"] == "Required course missing"
                and finding["course_code"] == "22PH1005"
                for finding in findings
            )
        )
        if physics_is_missing:
            add_finding(
                reg_no,
                summary["name"],
                "Required course missing",
                "22PH1005",
                str(course_field(physics_course, "Course Bucket") or "Basic Sciences"),
                cluster=summary["cluster"],
                details=(
                    "Engineering Physics (22PH1005) is not registered in the "
                    "2026-2027 Even Sem, Year 3 export."
                ),
                catalog_course=physics_course,
            )
        course_load = summary["course_load"]
        if reg_no in load_comparable_students and (
            abs(course_load["credit_variance"]) > 1e-9
            or abs(course_load["hour_variance"]) > 1e-9
        ):
            add_finding(
                reg_no,
                summary["name"],
                "Course load mismatch",
                "COURSE LOAD",
                details=(
                    f"Required courses total {course_load['display']['required_credits']} CR "
                    f"and {course_load['display']['required_hours']} CH; registered catalog "
                    f"courses total {course_load['display']['registered_credits']} CR and "
                    f"{course_load['display']['registered_hours']} hours from L+T+P+S."
                ),
            )

    category_order = (
        "Wrong specialization",
        "Wrong cluster section",
        "Component section mismatch",
        "Required course missing",
        "Course load mismatch",
        "Needs review",
    )
    findings.sort(
        key=lambda item: (
            category_order.index(item["category"]),
            item["name"].casefold(),
            item["reg_no"].casefold(),
            item["course_code"].casefold(),
        )
    )
    counts = {
        category: sum(finding["category"] == category for finding in findings)
        for category in category_order
    }
    for finding in findings:
        summary = student_summaries[finding["reg_no"]]
        category = finding["category"]
        summary["finding_counts"][category] = (
            summary["finding_counts"].get(category, 0) + 1
        )
    for summary in student_summaries.values():
        summary["finding_count"] = sum(summary["finding_counts"].values())
    sorted_student_summaries = sorted(
        student_summaries.values(),
        key=lambda summary: (summary["name"].casefold(), summary["reg_no"].casefold()),
    )
    return {
        "student_count": len(registrations_by_student),
        "registration_row_count": len(registration_rows),
        "findings": findings,
        "counts": counts,
        "student_counts": {
            category: len({
                finding["reg_no"] for finding in findings
                if finding["category"] == category
            })
            for category in category_order
        },
        "students": sorted_student_summaries,
    }


def deviation_report_rows(analysis):
    bucket_labels = {
        "C0": "SDC",
        "C1": "PE2",
        "C2": "PE3",
        "C3": "PCC",
        "C5": "VALUE ADDED",
    }

    def catalog_components(course):
        return ", ".join(
            component for component in ("L", "T", "P", "S")
            if course_field(course, component) not in (None, "", 0, "0", "0.0")
        )

    def report_row(finding, remarks, source=None, course=None, code=None, component=None, section=None):
        source = source or {}
        course = course or {}
        course_load = finding["course_load"]
        course_bucket = str(course_field(course, "Course Bucket") or "").strip().upper()
        category = str(course_field(course, "Course Category") or "").strip().upper()
        bucket_group = (
            bucket_labels.get(course_bucket)
            or {
                "HFC": "HFC",
                "HIC": "HIF",
                "HEC": "HEF",
                "HRC": "HRC",
                "BSC": "Basic Sciences",
            }.get(category)
            or course_bucket
        )
        return {
            "ProfileID": source.get("ProfileID") or "",
            "University ID": finding["reg_no"],
            "Name": finding["name"] if finding["name"] != "—" else source.get("Name") or "",
            "CourseCode": code or source.get("CourseCode") or course_field(course, "Course Code") or "",
            "LTPS": component if component is not None else source.get("LTPS") or catalog_components(course),
            "CourseDesc": source.get("CourseDesc") or course_field(course, "Course Name") or "",
            "Bucket Group": source.get("Bucket Group") or bucket_group,
            "Course Nature": source.get("Course Nature") or "",
            "AcademicYear": source.get("AcademicYear") or "2026-2027",
            "Semester": source.get("Semester") or "Even Sem",
            "Study Year": source.get("Study Year") or "3",
            "Section": section if section is not None else source.get("Section") or "",
            "RegisterDate": source.get("RegisterDate") or "",
            "course ref id": source.get("course ref id") or "",
            "Offered To": source.get("Offered To") or course_field(course, "Offered To") or "",
            "Offered By": source.get("Offered By") or course_field(course, "Offered By") or "",
            "Required Credits (CR)": course_load["display"]["required_credits"],
            "Registered Credits (CR)": course_load["display"]["registered_credits"],
            "Required Course Hours (CH)": course_load["display"]["required_hours"],
            "Registered Course Hours (L+T+P+S)": course_load["display"]["registered_hours"],
            "Credit Difference": course_load["display"]["credit_variance"],
            "Course Hour Difference": course_load["display"]["hour_variance"],
            "remarks": remarks,
        }

    rows = []
    for finding in analysis["findings"]:
        category = finding["category"]
        source = finding["source_record"]
        course = finding["catalog_course"]
        code = finding["course_code"]
        course_name = (
            (source or {}).get("CourseDesc")
            or course_field(course or {}, "Course Name")
            or code
        )
        specialization = finding["specialization"]

        if category == "Wrong specialization":
            selected_name = (source or {}).get("CourseDesc") or course_name
            selected_specialization = course_field(course or {}, "Specialization")
            suggested = finding["suggested_course"]
            if suggested:
                suggested_name = course_field(suggested, "Course Name") or ""
                suggested_code = course_field(suggested, "Course Code") or ""
                remarks = (
                    f"1. Remove {selected_name} ({code}); it belongs to "
                    f"{selected_specialization or 'another specialization'}. Add "
                    f"{suggested_name} ({suggested_code}) for specialization "
                    f"{specialization}."
                )
            else:
                remarks = (
                    f"1. Remove {selected_name} ({code}) and select the "
                    f"{finding['bucket']} course for specialization {specialization}; "
                    "the matching course was not found in the catalog."
                )
            rows.append(report_row(finding, remarks, source=source, course=course))
        elif category == "Wrong cluster section":
            remarks = (
                f"2. {finding['details']} Select a section offered for {course_name} "
                f"({code}) in {finding['cluster']}."
            )
            rows.append(report_row(finding, remarks, source=source, course=course))
        elif category == "Component section mismatch":
            component_records = finding["component_records"]
            component_text = ", ".join(
                f"{item['component']}: {item['section']}"
                for item in component_records
            )
            remarks = (
                f"3. {course_name} ({code}) has different component sections in "
                f"{finding['cluster']}: {component_text}. Align all L/T/P/S "
                "components to the same section within this cluster."
            )
            rows.append(report_row(
                finding,
                remarks,
                source=source,
                course=course,
                component=", ".join(
                    sorted({item["component"] for item in component_records})
                ),
                section=component_text,
            ))
        elif category == "Required course missing":
            remarks = (
                f"4. Add {course_name} ({code})"
                + (f" for specialization {specialization}" if specialization else "")
                + "; it is required by the 3-2 course catalog and is not in the registration."
            )
            rows.append(report_row(finding, remarks, course=course))
        elif category == "Course load mismatch":
            rows.append(report_row(
                finding,
                f"6. {finding['details']}",
                source={"CourseDesc": "Required vs registered course load"},
                code="COURSE LOAD",
            ))
        else:
            remarks = f"5. Review registration: {finding['details']}"
            rows.append(report_row(finding, remarks, source=source))

    rows.sort(
        key=lambda row: (
            str(row["Name"]).casefold(),
            str(row["University ID"]).casefold(),
            str(row["CourseCode"]).casefold(),
            str(row["remarks"]).casefold(),
        )
    )
    return rows


def connect_db(database_path=DB_PATH):
    database_path = Path(database_path)
    database_path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(database_path)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    return connection


def initialize_db(database_path):
    db = connect_db(database_path)
    try:
        db.executescript(SCHEMA)
        ensure_student_status_columns(db)
        db.commit()
    finally:
        db.close()


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if "admin_id" not in session:
            return redirect(url_for("login", next=request.full_path))
        return view(*args, **kwargs)

    return wrapped


def create_app(config=None):
    app = Flask(__name__)
    local_config = {}
    if LOCAL_DATA_CONFIG_PATH.is_file():
        local_config = json.loads(LOCAL_DATA_CONFIG_PATH.read_text(encoding="utf-8"))
        if not isinstance(local_config, dict):
            raise ValueError("config.json must contain a JSON object.")

    def local_setting(config_name, environment_name, default):
        return os.environ.get(environment_name) or local_config.get(config_name) or default

    app.config.update(
        SECRET_KEY=os.environ.get("SECRET_KEY"),
        DATABASE=DB_PATH,
        LOCAL_DATA_DIRECTORY=Path(local_setting(
            "DATA_DIRECTORY", "STUDENT_DATA_DIR", str(DEFAULT_DATA_DIRECTORY)
        )),
        LOCAL_MASTER_WORKBOOK=local_setting(
            "MASTER_WORKBOOK", "STUDENT_MASTER_WORKBOOK", DEFAULT_MASTER_WORKBOOK
        ),
        LOCAL_REGISTERED_COURSES_CSV=local_setting(
            "REGISTERED_COURSES_CSV", "STUDENT_COURSES_CSV", DEFAULT_REGISTERED_COURSES_CSV
        ),
        LOCAL_SPECIALIZATIONS_WORKBOOK=local_setting(
            "SPECIALIZATIONS_WORKBOOK", "STUDENT_SPECIALIZATIONS_WORKBOOK",
            DEFAULT_SPECIALIZATIONS_WORKBOOK,
        ),
        LOCAL_THREE_TWO_COURSES_WORKBOOK=local_setting(
            "THREE_TWO_COURSES_WORKBOOK", "STUDENT_THREE_TWO_COURSES_WORKBOOK",
            DEFAULT_THREE_TWO_COURSES_WORKBOOK,
        ),
        LOCAL_CLUSTER_DATA_WORKBOOK=local_setting(
            "CLUSTER_DATA_WORKBOOK", "STUDENT_CLUSTER_DATA_WORKBOOK",
            DEFAULT_CLUSTER_DATA_WORKBOOK,
        ),
        LOCAL_PHYSICS_COMPLETED_WORKBOOK=local_setting(
            "PHYSICS_COMPLETED_WORKBOOK", "STUDENT_PHYSICS_COMPLETED_WORKBOOK",
            DEFAULT_PHYSICS_COMPLETED_WORKBOOK,
        ),
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_SECURE=os.environ.get("COOKIE_SECURE", "").lower() == "true",
        MAX_CONTENT_LENGTH=2 * 1024 * 1024,
    )
    if config:
        app.config.update(config)
    initialize_db(app.config["DATABASE"])

    @app.before_request
    def connect_request_db():
        g.db = connect_db(app.config["DATABASE"])

    @app.teardown_request
    def close_request_db(_error=None):
        db = g.pop("db", None)
        if db is not None:
            db.close()

    @app.context_processor
    def inject_template_values():
        return {
            "csrf_token": session.setdefault("csrf_token", secrets.token_hex(24)),
            "admin_username": session.get("admin_username"),
            "sort_link": sort_link,
        }

    @app.route("/login", methods=["GET", "POST"])
    def login():
        if request.method == "POST":
            if request.form.get("csrf_token") != session.get("csrf_token"):
                abort(400)
            username = request.form.get("username", "").strip()
            password = request.form.get("password", "")
            admin = g.db.execute(
                "SELECT id, username, password_hash FROM admins WHERE username = ?",
                (username,),
            ).fetchone()
            if admin and check_password_hash(admin["password_hash"], password):
                session.clear()
                session["admin_id"] = admin["id"]
                session["admin_username"] = admin["username"]
                destination = request.args.get("next", "")
                parsed = urlparse(destination)
                if destination.startswith("/") and not parsed.netloc:
                    return redirect(destination)
                return redirect(url_for("dashboard"))
            flash("Invalid username or password.", "error")
        return render_template("login.html")

    @app.post("/logout")
    @login_required
    def logout():
        if request.form.get("csrf_token") != session.get("csrf_token"):
            abort(400)
        session.clear()
        return redirect(url_for("login"))

    @app.get("/")
    @login_required
    def dashboard():
        counts = {
            "students": g.db.execute(
                f"SELECT COUNT(*) FROM students s WHERE {active_student_condition('s')}"
            ).fetchone()[0],
            "hte": g.db.execute(
                f"""SELECT COUNT(DISTINCT p.reg_no) FROM placement_tracks p
                    JOIN students s USING (reg_no)
                    WHERE UPPER(TRIM(p.track)) = 'HTE' AND {active_student_condition('s')}"""
            ).fetchone()[0],
            "htr": g.db.execute(
                f"""SELECT COUNT(DISTINCT p.reg_no) FROM placement_tracks p
                    JOIN students s USING (reg_no)
                    WHERE UPPER(TRIM(p.track)) = 'HTR' AND {active_student_condition('s')}"""
            ).fetchone()[0],
            "hti": g.db.execute(
                f"""SELECT COUNT(DISTINCT p.reg_no) FROM placement_tracks p
                    JOIN students s USING (reg_no)
                    WHERE UPPER(TRIM(p.track)) = 'HTI' AND {active_student_condition('s')}"""
            ).fetchone()[0],
            "crt": g.db.execute(
                f"""SELECT COUNT(*) FROM students s
                    WHERE UPPER(TRIM(s.mode)) = 'CRT' AND {active_student_condition('s')}"""
            ).fetchone()[0],
            "non_crt": g.db.execute(
                f"""SELECT COUNT(*) FROM students s
                    WHERE UPPER(TRIM(s.mode)) = 'NON CRT' AND {active_student_condition('s')}"""
            ).fetchone()[0],
            "backlogs": g.db.execute(
                f"""SELECT COUNT(*) FROM backlog_records b
                    WHERE NOT EXISTS (
                        SELECT 1 FROM students s WHERE s.reg_no = b.reg_no
                          AND NOT ({active_student_condition('s')})
                    )"""
            ).fetchone()[0],
        }
        counts["available"] = g.db.execute(
            f"""SELECT COUNT(*) FROM students s
                WHERE {active_student_condition('s')}
                  AND NOT EXISTS (
                    SELECT 1 FROM placement_tracks p
                    WHERE p.reg_no = s.reg_no
                      AND UPPER(TRIM(p.track)) IN ('HTE', 'HTR', 'HTI')
                  )"""
        ).fetchone()[0]
        return render_template("dashboard.html", counts=counts)

    @app.get("/students")
    @login_required
    def students():
        query = request.args.get("q", "").strip()
        mode = request.args.get("mode", "").strip()
        gender = request.args.get("gender", "").strip()
        status = request.args.get("status", "").strip().lower()
        order, sort, direction = sort_clause("name", SORT_COLUMNS)
        conditions = [
            active_student_condition("s"),
            """NOT EXISTS (
                SELECT 1 FROM placement_tracks p
                WHERE p.reg_no = s.reg_no
                  AND UPPER(TRIM(p.track)) IN ('HTE', 'HTR', 'HTI')
            )"""
        ]
        params = []
        if query:
            conditions.append("(s.reg_no LIKE ? OR s.name LIKE ?)")
            params.extend((f"%{query}%", f"%{query}%"))
        if mode:
            conditions.append("UPPER(TRIM(COALESCE(s.mode, ''))) = UPPER(?)")
            params.append(mode)
        if gender:
            conditions.append("UPPER(TRIM(COALESCE(s.gender, ''))) = UPPER(?)")
            params.append(gender)
        if status == "inactive":
            conditions.append(
                "UPPER(TRIM(COALESCE(s.student_status, ''))) NOT IN ('', 'ACTIVE')"
            )
        elif status == "active":
            conditions.append(
                "(s.student_status IS NULL OR TRIM(s.student_status) = '' "
                "OR UPPER(TRIM(s.student_status)) = 'ACTIVE')"
            )
        where = f"WHERE {' AND '.join(conditions)}" if conditions else ""
        records = g.db.execute(
            f"""SELECT s.reg_no, s.name, s.mode, s.cgpa, s.counsellor_name
                FROM students s {where} ORDER BY {order}, s.reg_no LIMIT 500""",
            params,
        ).fetchall()
        modes = g.db.execute(
            f"""SELECT DISTINCT s.mode FROM students s
                WHERE TRIM(COALESCE(s.mode, '')) <> ''
                  AND {active_student_condition('s')} ORDER BY s.mode"""
        ).fetchall()
        genders = g.db.execute(
            f"""SELECT DISTINCT s.gender FROM students s
                WHERE TRIM(COALESCE(s.gender, '')) <> ''
                  AND {active_student_condition('s')} ORDER BY s.gender"""
        ).fetchall()
        return render_template(
            "students.html", query=query, mode=mode, gender=gender, status=status,
            modes=modes, genders=genders,
            sort=sort, direction=direction, students=records,
        )

    @app.get("/students/<reg_no>")
    @login_required
    def student_detail(reg_no):
        student = g.db.execute(
            f"SELECT * FROM students s WHERE s.reg_no = ? AND {active_student_condition('s')}",
            (reg_no,),
        ).fetchone()
        if student is None:
            abort(404)
        tracks = g.db.execute(
            "SELECT track FROM placement_tracks WHERE reg_no = ? ORDER BY track",
            (reg_no,),
        ).fetchall()
        backlog_query = request.args.get("backlog_q", "").strip()
        backlog_order, backlog_sort, backlog_direction = sort_clause("year", {
            "course": "course_code COLLATE NOCASE",
            "status": "grade_status COLLATE NOCASE",
            "year": "academic_year COLLATE NOCASE",
            "semester": "semester COLLATE NOCASE",
            "attempt": "CAST(attempt AS INTEGER)",
        })
        backlog_conditions = ["reg_no = ?"]
        backlog_params = [reg_no]
        if backlog_query:
            backlog_conditions.append(
                "(course_code LIKE ? OR grade_status LIKE ? OR backlog_category LIKE ? "
                "OR academic_year LIKE ? OR semester LIKE ?)"
            )
            backlog_params.extend([f"%{backlog_query}%"] * 5)
        backlogs = g.db.execute(
            f"""SELECT * FROM backlog_records WHERE {' AND '.join(backlog_conditions)}
                ORDER BY {backlog_order}, id""",
            backlog_params,
        ).fetchall()
        pending = g.db.execute(
            """SELECT list_type FROM pending_items WHERE reg_no = ?
               GROUP BY list_type ORDER BY list_type""",
            (reg_no,),
        ).fetchall()
        is_honors = g.db.execute(
            "SELECT 1 FROM honors_students WHERE reg_no = ?", (reg_no,)
        ).fetchone() is not None
        student_cluster = registration_student_context(g.db, reg_no)["cluster"]
        supplemental = {}
        for source in ("courses", "specializations"):
            metadata = g.db.execute(
                "SELECT columns_json FROM supplemental_sources WHERE source = ?", (source,)
            ).fetchone()
            rows = g.db.execute(
                """SELECT data_json FROM supplemental_records
                   WHERE source = ? AND reg_no = ? ORDER BY row_number""",
                (source, reg_no),
            ).fetchall()
            prefix = "course" if source == "courses" else "specialization"
            columns = json.loads(metadata["columns_json"]) if metadata else []
            query = request.args.get(f"{prefix}_q", "").strip()
            sort = request.args.get(f"{prefix}_sort", "reg_no")
            direction = request.args.get(f"{prefix}_direction", "asc").lower()
            if direction not in {"asc", "desc"}:
                direction = "asc"
            if sort not in {"reg_no", *columns}:
                sort = "reg_no"
            records = [json.loads(row["data_json"]) for row in rows]
            if query:
                records = [
                    record for record in records
                    if query.casefold() in " ".join(
                        str(item or "") for item in record.values()
                    ).casefold()
                ]
            records.sort(
                key=lambda record: str(
                    reg_no if sort == "reg_no" else record.get(sort) or ""
                ).casefold(),
                reverse=direction == "desc",
            )
            supplemental[source] = {
                "columns": columns,
                "records": records,
                "query": query,
                "sort": sort,
                "direction": direction,
            }
        return render_template(
            "student_detail.html",
            student=student,
            tracks=tracks,
            backlogs=backlogs,
            backlog_query=backlog_query,
            backlog_sort=backlog_sort,
            backlog_direction=backlog_direction,
            pending=pending,
            is_honors=is_honors,
            student_cluster=student_cluster,
            registered_courses=supplemental["courses"],
            specializations=supplemental["specializations"],
        )

    @app.get("/honors")
    @login_required
    def honors():
        query = request.args.get("q", "").strip()
        where_conditions = [
            """NOT EXISTS (
                SELECT 1 FROM students hidden
                WHERE hidden.reg_no = h.reg_no
                  AND NOT (""" + active_student_condition("hidden") + """)
            )"""
        ]
        params = []
        if query:
            where_conditions.append(
                "(h.reg_no LIKE ? OR COALESCE(s.name, h.student_name, '') LIKE ?)"
            )
            params.extend((f"%{query}%", f"%{query}%"))
        records = g.db.execute(
            f"""SELECT h.reg_no, COALESCE(s.name, h.student_name) AS name,
                       (s.reg_no IS NOT NULL) AS has_profile
                FROM honors_students h LEFT JOIN students s USING (reg_no)
                WHERE {' AND '.join(where_conditions)}
                ORDER BY name COLLATE NOCASE, h.reg_no""",
            params,
        ).fetchall()
        return render_template("honors.html", query=query, students=records)

    @app.get("/cluster-students")
    @login_required
    def cluster_students():
        query = request.args.get("roll_no", request.args.get("q", "")).strip()
        cluster_filter = request.args.get("cluster", "").strip()
        if cluster_filter not in {"Cluster 1", "Cluster 2"}:
            cluster_filter = ""
        source_rows = g.db.execute(
            f"""SELECT reg_no, data_json FROM supplemental_records
                WHERE source = 'cluster_assignments'
                  AND NOT EXISTS (
                    SELECT 1 FROM students hidden
                    WHERE hidden.reg_no = supplemental_records.reg_no
                      AND NOT ({active_student_condition('hidden')})
                  )
                ORDER BY row_number"""
        ).fetchall()
        catalog = [(row["reg_no"], json.loads(row["data_json"])) for row in source_rows]
        records_by_student = {}
        for reg_no, data in catalog:
            records_by_student.setdefault(reg_no, []).append(data)
        student_clusters = {
            reg_no: preferred_student_cluster(records)
            for reg_no, records in records_by_student.items()
        }
        sort = request.args.get("sort", "name")
        allowed_sorts = {"reg_no", "name", "cluster", "course_count"}
        if sort not in allowed_sorts:
            sort = "name"
        direction = request.args.get("direction", "asc").lower()
        if direction not in {"asc", "desc"}:
            direction = "asc"
        profile_names = {
            row["reg_no"]: row["name"]
            for row in g.db.execute(
                f"""SELECT reg_no, name FROM students s
                    WHERE {active_student_condition('s')}"""
            ).fetchall()
        }
        grouped = {}
        for reg_no, data in catalog:
            cluster = student_clusters.get(reg_no)
            if not cluster or str(data.get("Cluster") or "").strip() != cluster:
                continue
            if cluster_filter and cluster != cluster_filter:
                continue
            if query and query.casefold() not in reg_no.casefold():
                continue
            student_name = profile_names.get(reg_no) or data.get("Name") or ""
            course_code = data.get("CourseCode") or ""
            course_name = data.get("CourseDesc") or ""
            section = data.get("Section") or ""

            key = (reg_no, cluster)
            student = grouped.setdefault(
                key,
                {
                    "reg_no": reg_no,
                    "name": student_name,
                    "cluster": cluster,
                    "has_profile": reg_no in profile_names,
                    "courses": {},
                },
            )
            course_key = (
                course_code,
                data.get("AcademicYear") or "",
                data.get("Semester") or "",
            )
            course = student["courses"].setdefault(
                course_key,
                {
                    "code": course_code,
                    "name": course_name,
                    "bucket": data.get("Bucket Group") or "",
                    "nature": data.get("Course Nature") or "",
                    "academic_year": data.get("AcademicYear") or "",
                    "semester": data.get("Semester") or "",
                    "study_year": data.get("Study Year") or "",
                    "sections": set(),
                    "components": set(),
                },
            )
            if section:
                course["sections"].add(section)
            component = data.get("LTPS")
            if component:
                course["components"].add(component)

        students = []
        for student in grouped.values():
            student["courses"] = sorted(
                (
                    {
                        **course,
                        "sections": ", ".join(sorted(
                            course["sections"],
                            key=lambda section: [
                                int(part) if part.isdigit() else part
                                for part in re.split(r"(\d+)", section.casefold())
                            ],
                        )),
                        "components": ", ".join(sorted(course["components"])),
                    }
                    for course in student["courses"].values()
                ),
                key=lambda course: (course["code"].casefold(), course["name"].casefold()),
            )
            student["course_count"] = len(student["courses"])
            students.append(student)
        sort_values = {
            "reg_no": lambda student: student["reg_no"].casefold(),
            "name": lambda student: student["name"].casefold(),
            "cluster": lambda student: student["cluster"].casefold(),
            "course_count": lambda student: student["course_count"],
        }
        students.sort(
            key=sort_values[sort],
            reverse=direction == "desc",
        )
        cluster_counts = {
            cluster: len({
                student["reg_no"] for student in students
                if student["cluster"] == cluster
            })
            for cluster in ("Cluster 1", "Cluster 2")
        }
        return render_template(
            "cluster_students.html",
            query=query,
            cluster_filter=cluster_filter,
            sort=sort,
            direction=direction,
            students=students,
            cluster_counts=cluster_counts,
        )

    @app.get("/registration-3-2")
    @login_required
    def registration_3_2():
        query_reg_no = request.args.get("reg_no", "").strip()
        selected_specialization = request.args.get("specialization", "").strip()
        show_registration_status = request.args.get("view") == "registration-status"
        selected_registration_status = request.args.get(
            "registration_status", "registered"
        ).strip().lower()
        if selected_registration_status not in {"registered", "pending"}:
            selected_registration_status = "registered"
        registration_status_query = request.args.get("status_q", "").strip()
        registered_student_ids = registered_3_2_student_ids(g.db)
        registration_status_counts = {"registered": 0, "pending": 0}
        registration_status_students = []
        if show_registration_status:
            roster = g.db.execute(
                f"""SELECT s.reg_no, s.serial, s.name, s.counsellor_name
                    FROM students s
                    WHERE s.serial IS NOT NULL AND TRIM(s.serial) <> ''
                      AND {active_student_condition('s')}
                    ORDER BY CAST(s.serial AS INTEGER), s.reg_no"""
            )
            for item in roster:
                reg_no = str(item["reg_no"]).strip()
                status_key = (
                    "registered" if reg_no in registered_student_ids else "pending"
                )
                registration_status_counts[status_key] += 1
                if status_key != selected_registration_status:
                    continue
                if registration_status_query and registration_status_query.casefold() not in (
                    f"{reg_no} {item['name'] or ''}".casefold()
                ):
                    continue
                registration_status_students.append({
                    "serial": item["serial"],
                    "reg_no": reg_no,
                    "name": item["name"],
                    "counsellor_name": item["counsellor_name"],
                    "status": status_key,
                })
        cluster = request.args.get("cluster", "").strip()
        if cluster not in {"1", "2"}:
            cluster = ""
        catalog = [
            json.loads(row["data_json"])
            for row in g.db.execute(
                "SELECT data_json FROM registration_courses ORDER BY row_number"
            ).fetchall()
        ]
        specializations = sorted(
            {
                str(course_field(course, "Specialization")).strip()
                for course in catalog
                if course_field(course, "Specialization")
                and specialization_key(course_field(course, "Specialization")) != "honors"
            },
            key=str.casefold,
        )
        if any(
            specialization_key(course_field(course, "Specialization")) == "honors"
            for course in catalog
        ):
            specializations.append("Honors")

        counsellor_groups = {}
        for row in g.db.execute(
            f"""SELECT counsellor_name FROM students s
                WHERE counsellor_name IS NOT NULL AND TRIM(counsellor_name) <> ''
                  AND {active_student_condition('s')}"""
        ):
            name = row["counsellor_name"].strip()
            identity = normalized_person_name(name)
            group = counsellor_groups.setdefault(identity, {})
            group[name] = group.get(name, 0) + 1
        counsellors = [
            {
                "identity": identity,
                "name": sorted(names, key=lambda name: (-names[name], name.casefold()))[0],
            }
            for identity, names in counsellor_groups.items()
        ]
        counsellors.sort(key=lambda item: item["name"].casefold())
        selected_counsellor = request.args.get("counsellor", "").strip()
        if selected_counsellor not in counsellor_groups:
            selected_counsellor = ""

        student = None
        is_registered = False
        student_specialization = ""
        student_cluster = ""
        is_hti = False
        is_honors = False
        if query_reg_no:
            context = registration_student_context(g.db, query_reg_no)
            if context:
                student = context["student"]
                is_registered = query_reg_no in registered_student_ids
                student_specialization = context["specialization"]
                student_cluster = context["cluster"] or ""
                if student_cluster:
                    cluster = student_cluster.rsplit(" ", 1)[-1]
                is_hti = context["is_hti"]
                is_honors = context["is_honors"]
        elif selected_specialization:
            if specialization_key(selected_specialization) == "honors":
                is_honors = True
            else:
                selected_specialization = next(
                    (
                        item for item in specializations
                        if specialization_key(item) == specialization_key(selected_specialization)
                    ),
                    "",
                )

        active_specialization = (
            student_specialization if student else selected_specialization
        )
        records = (
            required_registration_courses(
                catalog, active_specialization, is_hti, is_honors
            )
            if student or selected_specialization
            else []
        )
        if cluster:
            for course in records:
                course["sections"] = course_sections(course, cluster)
        counsellor_students = []
        if selected_counsellor:
            roster = g.db.execute(
                f"""SELECT reg_no FROM students s
                   WHERE counsellor_name IS NOT NULL AND TRIM(counsellor_name) <> ''
                     AND {active_student_condition('s')}
                   ORDER BY reg_no"""
            ).fetchall()
            for roster_student in roster:
                context = registration_student_context(g.db, roster_student["reg_no"])
                if not context or normalized_person_name(
                    context["student"]["counsellor_name"]
                ) != selected_counsellor:
                    continue
                student_courses = required_registration_courses(
                    catalog,
                    context["specialization"],
                    context["is_hti"],
                    context["is_honors"],
                )
                student_cluster = context["cluster"]
                if student_cluster:
                    cluster_number = student_cluster.rsplit(" ", 1)[-1]
                    student_courses = [
                        {
                            **course,
                            "sections": course_sections(course, cluster_number),
                        }
                        for course in student_courses
                    ]
                counsellor_students.append(
                    {
                        **context,
                        "is_registered": roster_student["reg_no"]
                        in registered_student_ids,
                        "courses": student_courses,
                    }
                )
        return render_template(
            "registration_3_2.html",
            reg_no=query_reg_no,
            show_registration_status=show_registration_status,
            selected_registration_status=selected_registration_status,
            registration_status_query=registration_status_query,
            registration_status_counts=registration_status_counts,
            registration_status_students=registration_status_students,
            student=student,
            is_registered=is_registered,
            student_cluster=student_cluster,
            specialization=selected_specialization,
            cluster=cluster,
            active_specialization=active_specialization,
            specializations=specializations,
            records=records,
            is_hti=is_hti,
            is_honors=is_honors,
            counsellors=counsellors,
            selected_counsellor=selected_counsellor,
            counsellor_students=counsellor_students,
        )

    @app.get("/registration-analysis")
    @login_required
    def registration_analysis():
        rows = [
            json.loads(row["data_json"])
            for row in g.db.execute(
                """SELECT data_json FROM supplemental_records
                   WHERE source = 'courses' ORDER BY row_number"""
            )
        ]
        cohort_rows = [
            row for row in rows
            if str(row.get("AcademicYear") or "").strip() == "2026-2027"
            and str(row.get("Semester") or "").strip().casefold() == "even sem"
            and str(row.get("Study Year") or "").strip() == "3"
        ]
        catalog = [
            json.loads(row["data_json"])
            for row in g.db.execute(
                "SELECT data_json FROM registration_courses ORDER BY row_number"
            )
        ]
        analysis = analyze_3_2_registrations(g.db, cohort_rows, catalog)

        query = request.args.get("q", "").strip()
        view = request.args.get("view", "")
        show_students = view == "students"
        show_counsellors = view == "counsellors"
        issue_type = request.args.get("issue", "").strip()
        issue_types = tuple(analysis["counts"])
        if issue_type not in issue_types:
            issue_type = ""
        if show_students or show_counsellors:
            issue_type = ""
        findings = analysis["findings"]
        if issue_type:
            findings = [
                finding for finding in findings
                if finding["category"] == issue_type
            ]
        if query:
            findings = [
                finding for finding in findings
                if query.casefold() in " ".join(
                    str(value or "")
                    for value in (
                        finding["reg_no"], finding["name"], finding["course_code"],
                        finding["details"],
                    )
                ).casefold()
            ]
        students = analysis["students"]
        if query:
            students = [
                student for student in students
                if query.casefold() in " ".join(
                    (
                        student["reg_no"],
                        student["name"],
                        student["specialization"],
                        student["cluster"],
                    )
                ).casefold()
            ]
        registered_student_ids = {
            str(row.get("University ID") or "").strip()
            for row in cohort_rows
            if str(row.get("CourseCode") or "").strip().upper() != "VAC-3"
            and str(row.get("University ID") or "").strip()
        }
        counsellor_rows = counsellor_registration_counts(
            g.db, registered_student_ids
        )
        if query and show_counsellors:
            counsellor_rows = [
                counsellor for counsellor in counsellor_rows
                if query.casefold() in counsellor["name"].casefold()
            ]
        counsellor_totals = {
            "registered": sum(row["registered"] for row in counsellor_rows),
            "pending": sum(row["pending"] for row in counsellor_rows),
            "total": sum(row["total"] for row in counsellor_rows),
            "regular": sum(row["regular"] for row in counsellor_rows),
            "hte": sum(row["hte"] for row in counsellor_rows),
            "htr": sum(row["htr"] for row in counsellor_rows),
            "hti": sum(row["hti"] for row in counsellor_rows),
        }
        if show_students or show_counsellors:
            findings = []
        issue_cards = [
            {
                "category": category,
                "students": analysis["student_counts"][category],
                "findings": analysis["counts"][category],
            }
            for category in issue_types
        ]
        return render_template(
            "registration_analysis.html",
            analysis=analysis,
            findings=findings,
            students=students,
            query=query,
            issue_type=issue_type,
            issue_types=issue_types,
            issue_cards=issue_cards,
            show_students=show_students,
            show_counsellors=show_counsellors,
            counsellor_rows=counsellor_rows,
            counsellor_totals=counsellor_totals,
        )

    @app.get("/registration-deviations")
    @login_required
    def registration_deviations():
        rows = [
            json.loads(row["data_json"])
            for row in g.db.execute(
                """SELECT data_json FROM supplemental_records
                   WHERE source = 'courses' ORDER BY row_number"""
            )
        ]
        cohort_rows = [
            row for row in rows
            if str(row.get("AcademicYear") or "").strip() == "2026-2027"
            and str(row.get("Semester") or "").strip().casefold() == "even sem"
            and str(row.get("Study Year") or "").strip() == "3"
            and str(row.get("CourseCode") or "").strip()
        ]
        catalog = [
            json.loads(row["data_json"])
            for row in g.db.execute(
                "SELECT data_json FROM registration_courses ORDER BY row_number"
            )
        ]
        report_rows = deviation_report_rows(
            analyze_3_2_registrations(g.db, cohort_rows, catalog)
        )
        query = request.args.get("q", "").strip()
        if query:
            report_rows = [
                row for row in report_rows
                if query.casefold() in " ".join(
                    str(value or "") for value in row.values()
                ).casefold()
            ]
        if request.args.get("download") == "csv":
            output = io.StringIO(newline="")
            writer = csv.writer(output)
            writer.writerow(DEVIATION_REPORT_COLUMNS)
            writer.writerows(
                [row.get(column, "") for column in DEVIATION_REPORT_COLUMNS]
                for row in report_rows
            )
            return Response(
                "\ufeff" + output.getvalue(),
                mimetype="text/csv; charset=utf-8",
                headers={
                    "Content-Disposition":
                        "attachment; filename=registration-deviations-2026-2027.csv"
                },
            )
        return render_template(
            "registration_deviations.html",
            columns=DEVIATION_REPORT_COLUMNS,
            records=report_rows,
            query=query,
            student_count=len({row["University ID"] for row in report_rows}),
        )

    @app.route("/students/<reg_no>/edit", methods=["GET", "POST"])
    @login_required
    def edit_student(reg_no):
        student = g.db.execute(
            f"SELECT * FROM students s WHERE s.reg_no = ? AND {active_student_condition('s')}",
            (reg_no,),
        ).fetchone()
        if student is None:
            abort(404)
        if request.method == "POST":
            if request.form.get("csrf_token") != session.get("csrf_token"):
                abort(400)
            values = {
                field: request.form.get(field, student[field] or "").strip() or None
                for field in STUDENT_EDITABLE_FIELDS
            }
            if not values["name"]:
                flash("Student name is required.", "error")
                return render_template("edit_student.html", student=student, fields=STUDENT_EDITABLE_FIELDS), 400
            assignments = ", ".join(f"{field} = ?" for field in STUDENT_EDITABLE_FIELDS)
            g.db.execute(
                f"UPDATE students SET {assignments} WHERE reg_no = ?",
                (*values.values(), reg_no),
            )
            g.db.executemany(
                """INSERT INTO student_overrides (reg_no, field, value)
                   VALUES (?, ?, ?)
                   ON CONFLICT(reg_no, field) DO UPDATE SET
                       value = excluded.value, updated_at = CURRENT_TIMESTAMP""",
                [(reg_no, field, value) for field, value in values.items()],
            )
            g.db.commit()
            flash("Student details updated.", "success")
            return redirect(url_for("student_detail", reg_no=reg_no))
        return render_template("edit_student.html", student=student, fields=STUDENT_EDITABLE_FIELDS)

    @app.get("/placement")
    @login_required
    def placement():
        track = request.args.get("track", "").upper()
        if track not in {"HTE", "HTR", "HTI"}:
            track = ""
        query = request.args.get("q", "").strip()
        mode = request.args.get("mode", "").strip()
        order, sort, direction = sort_clause("name", SORT_COLUMNS)
        records = []
        if track:
            conditions = ["p.track = ?", active_student_condition("s")]
            params = [track]
            if query:
                conditions.append("(s.reg_no LIKE ? OR s.name LIKE ?)")
                params.extend((f"%{query}%", f"%{query}%"))
            if mode:
                conditions.append("UPPER(TRIM(COALESCE(s.mode, ''))) = UPPER(?)")
                params.append(mode)
            records = g.db.execute(
                f"""SELECT s.reg_no, s.name, s.mode, s.cgpa, p.track
                   FROM placement_tracks p JOIN students s USING (reg_no)
                   WHERE {' AND '.join(conditions)} ORDER BY {order}, s.reg_no""",
                params,
            ).fetchall()
        modes = g.db.execute(
            f"""SELECT DISTINCT s.mode FROM students s
                WHERE TRIM(COALESCE(s.mode, '')) <> ''
                  AND {active_student_condition('s')} ORDER BY s.mode"""
        ).fetchall()
        return render_template(
            "placement.html", track=track, query=query, mode=mode, modes=modes,
            sort=sort, direction=direction, students=records,
        )

    @app.get("/employment")
    @login_required
    def employment():
        mode = request.args.get("category", request.args.get("mode", "")).upper()
        if mode in {"NONCRT", "NON-CRT"}:
            mode = "NON CRT"
        if mode not in {"CRT", "NON CRT"}:
            mode = ""
        query = request.args.get("q", "").strip()
        sort = request.args.get("sort", "serial")
        if sort not in {"serial", "reg_no", "name"}:
            sort = "serial"
        direction = request.args.get("direction", "asc").lower()
        if direction not in {"asc", "desc"}:
            direction = "asc"
        order = {
            "serial": "CAST(s.serial AS INTEGER)",
            "reg_no": "s.reg_no COLLATE NOCASE",
            "name": "s.name COLLATE NOCASE",
        }[sort]
        crt_student_modes = {
            str(row["reg_no"]).strip(): str(
                json.loads(row["data_json"]).get("Mode") or ""
            ).strip()
            for row in g.db.execute(
                """SELECT reg_no, data_json FROM supplemental_records
                   WHERE source = 'crt_students'"""
            )
        }
        crt_student_ids = {
            reg_no
            for reg_no, mode_value in crt_student_modes.items()
            if re.sub(r"[^a-z0-9]", "", mode_value.casefold()) == "crt"
        }
        cluster_records = {}
        for row in g.db.execute(
            """SELECT reg_no, data_json FROM supplemental_records
               WHERE source = 'cluster_assignments' ORDER BY row_number"""
        ):
            cluster_records.setdefault(str(row["reg_no"]).strip(), []).append(
                json.loads(row["data_json"])
            )
        records = []
        for student in g.db.execute(
            f"""SELECT s.reg_no, s.serial, s.name
               FROM students s
               WHERE s.serial IS NOT NULL AND TRIM(s.serial) <> ''
                 AND {active_student_condition('s')}
               ORDER BY CAST(s.serial AS INTEGER), s.reg_no"""
        ):
            reg_no = str(student["reg_no"]).strip()
            student_mode = "CRT" if reg_no in crt_student_ids else "NON CRT"
            if mode and student_mode != mode:
                continue
            searchable = f"{reg_no} {student['name'] or ''}".casefold()
            if query and query.casefold() not in searchable:
                continue
            records.append({
                "serial": student["serial"],
                "reg_no": reg_no,
                "name": student["name"],
                "category": student_mode,
                "cluster": preferred_student_cluster(
                    cluster_records.get(reg_no, [])
                ) or "—",
            })
        if sort == "serial":
            records.sort(
                key=lambda student: (
                    int(float(student["serial"])),
                    student["reg_no"],
                ),
                reverse=direction == "desc",
            )
        else:
            records.sort(
                key=lambda student: (
                    str(student[sort] or "").casefold(),
                    student["reg_no"],
                ),
                reverse=direction == "desc",
            )
        roster_student_ids = {
            str(row["reg_no"]).strip()
            for row in g.db.execute(
                f"""SELECT reg_no FROM students s
                    WHERE serial IS NOT NULL AND TRIM(serial) <> ''
                      AND {active_student_condition('s')}"""
            )
        }
        total_crt = len(crt_student_ids & roster_student_ids)
        total_students = len(roster_student_ids)
        return render_template(
            "employment.html", mode=mode, query=query, sort=sort, direction=direction,
            students=records, total_crt=total_crt,
            total_non_crt=total_students - total_crt, total_students=total_students,
        )

    @app.get("/backlogs")
    @login_required
    def backlogs():
        category = request.args.get("category", "").lower()
        if category not in {"backlog", "detained"}:
            category = ""
        query = request.args.get("q", "").strip()
        academic_year = request.args.get("academic_year", "").strip()
        status = request.args.get("status", "").strip()
        sort_columns = {
            "reg_no": "b.reg_no COLLATE NOCASE",
            "student": "COALESCE(s.name, b.student_name) COLLATE NOCASE",
            "course": "b.course_code COLLATE NOCASE",
            "status": "b.grade_status COLLATE NOCASE",
            "year": "b.academic_year COLLATE NOCASE",
        }
        order, sort, direction = sort_clause("student", sort_columns)
        records = []
        if category:
            conditions = [
                """((? = 'detained' AND
                    (UPPER(b.grade_status) = 'DT' OR LOWER(b.backlog_category) LIKE '%detain%'))
                  OR (? = 'backlog' AND COALESCE(UPPER(b.grade_status), '') <> 'DT'
                    AND COALESCE(LOWER(b.backlog_category), '') NOT LIKE '%detain%'))""",
                """NOT EXISTS (
                    SELECT 1 FROM students hidden
                    WHERE hidden.reg_no = b.reg_no
                      AND NOT (""" + active_student_condition("hidden") + """)
                )""",
            ]
            params = [category, category]
            if query:
                conditions.append("(b.reg_no LIKE ? OR COALESCE(s.name, b.student_name, '') LIKE ? OR b.course_code LIKE ?)")
                params.extend((f"%{query}%", f"%{query}%", f"%{query}%"))
            if academic_year:
                conditions.append("b.academic_year = ?")
                params.append(academic_year)
            if status:
                conditions.append("UPPER(COALESCE(b.grade_status, '')) = UPPER(?)")
                params.append(status)
            matched = g.db.execute(
                f"""SELECT b.*, s.name AS profile_name
                   FROM backlog_records b LEFT JOIN students s USING (reg_no)
                   WHERE {' AND '.join(conditions)} ORDER BY {order}, b.id""",
                params,
            ).fetchall()
            grouped = {}
            for row in matched:
                if row["reg_no"] not in grouped:
                    grouped[row["reg_no"]] = {
                        "reg_no": row["reg_no"],
                        "profile_name": row["profile_name"],
                        "student_name": row["student_name"],
                        "course_count": 0,
                        "courses": set(),
                        "statuses": set(),
                        "years": set(),
                        "semesters": set(),
                        "attempts": set(),
                        "parent_communication": set(),
                        "remarks": set(),
                    }
                item = grouped[row["reg_no"]]
                item["course_count"] += 1
                for field, key in (
                    ("course_code", "courses"),
                    ("grade_status", "statuses"),
                    ("academic_year", "years"),
                    ("semester", "semesters"),
                    ("attempt", "attempts"),
                    ("parent_communication", "parent_communication"),
                    ("remarks", "remarks"),
                ):
                    value = row[field]
                    if value:
                        item[key].add(str(value).strip())
            records = list(grouped.values())
            for item in records:
                for key in (
                    "courses", "statuses", "years", "semesters",
                    "attempts", "parent_communication", "remarks",
                ):
                    item[key] = ", ".join(sorted(item[key], key=str.lower))
            sort_getters = {
                "reg_no": lambda item: item["reg_no"].lower(),
                "student": lambda item: (
                    item["profile_name"] or item["student_name"] or ""
                ).lower(),
                "course": lambda item: item["courses"].lower(),
                "status": lambda item: item["statuses"].lower(),
                "year": lambda item: item["years"].lower(),
            }
            records.sort(
                key=sort_getters.get(sort, sort_getters["student"]),
                reverse=direction == "desc",
            )
        years = g.db.execute(
            f"""SELECT DISTINCT b.academic_year FROM backlog_records b
                WHERE b.academic_year IS NOT NULL
                  AND NOT EXISTS (
                    SELECT 1 FROM students hidden
                    WHERE hidden.reg_no = b.reg_no
                      AND NOT ({active_student_condition('hidden')})
                  )
                ORDER BY b.academic_year DESC"""
        ).fetchall()
        statuses = g.db.execute(
            f"""SELECT DISTINCT b.grade_status FROM backlog_records b
                WHERE b.grade_status IS NOT NULL
                  AND NOT EXISTS (
                    SELECT 1 FROM students hidden
                    WHERE hidden.reg_no = b.reg_no
                      AND NOT ({active_student_condition('hidden')})
                  )
                ORDER BY b.grade_status"""
        ).fetchall()
        return render_template(
            "backlogs.html", category=category, query=query, academic_year=academic_year,
            status=status, years=years, statuses=statuses, sort=sort, direction=direction,
            records=records,
        )

    @app.get("/counsellors")
    @login_required
    def counsellors():
        query = request.args.get("q", "").strip()
        sort = request.args.get("sort", "name")
        direction = request.args.get("direction", "asc").lower()
        if direction not in {"asc", "desc"}:
            direction = "asc"
        if sort not in {"emp_no", "name", "students"}:
            sort = "name"
        grouped = {}
        for student in g.db.execute(
            f"""SELECT counsellor_emp_no, counsellor_name, counsellor_contact
                FROM students s
                WHERE counsellor_name IS NOT NULL AND TRIM(counsellor_name) <> ''
                  AND {active_student_condition('s')}"""
        ):
            identity = normalized_person_name(student["counsellor_name"])
            group = grouped.setdefault(
                identity,
                {"names": {}, "employee_numbers": set(), "contacts": set(), "student_count": 0},
            )
            group["names"][student["counsellor_name"].strip()] = (
                group["names"].get(student["counsellor_name"].strip(), 0) + 1
            )
            if student["counsellor_emp_no"]:
                group["employee_numbers"].add(student["counsellor_emp_no"].strip())
            if student["counsellor_contact"]:
                group["contacts"].add(student["counsellor_contact"].strip())
            group["student_count"] += 1

        records = []
        for identity, group in grouped.items():
            record = {
                "identity": identity,
                "counsellor_name": sorted(
                    group["names"], key=lambda name: (-group["names"][name], name.casefold())
                )[0],
                "counsellor_emp_no": ", ".join(sorted(group["employee_numbers"])),
                "counsellor_contact": ", ".join(sorted(group["contacts"])),
                "student_count": group["student_count"],
            }
            searchable = " ".join(
                [
                    record["counsellor_name"],
                    record["counsellor_emp_no"],
                    record["counsellor_contact"],
                ]
            )
            if not query or query.casefold() in searchable.casefold():
                records.append(record)
        sort_value = {
            "emp_no": lambda row: row["counsellor_emp_no"].casefold(),
            "name": lambda row: row["counsellor_name"].casefold(),
            "students": lambda row: row["student_count"],
        }[sort]
        records.sort(key=sort_value, reverse=direction == "desc")
        selected = request.args.get("key", "").strip()
        roster_query = request.args.get("roster_q", "").strip()
        roster_sort = request.args.get("roster_sort", "name")
        roster_direction = request.args.get("roster_direction", "asc").lower()
        if roster_direction not in {"asc", "desc"}:
            roster_direction = "asc"
        if roster_sort not in {"reg_no", "name", "mode", "cgpa"}:
            roster_sort = "name"
        roster = []
        if selected:
            roster = [
                dict(student)
                for student in g.db.execute(
                    f"""SELECT reg_no, name, mode, cgpa, counsellor_emp_no, counsellor_name
                        FROM students s
                        WHERE counsellor_name IS NOT NULL
                          AND {active_student_condition('s')}"""
                )
                if normalized_person_name(student["counsellor_name"]) == selected
                and (
                    not roster_query
                    or roster_query.casefold()
                    in " ".join(
                        str(student[field] or "")
                        for field in ("reg_no", "name", "mode")
                    ).casefold()
                )
            ]
            roster_value = {
                "reg_no": lambda row: row["reg_no"].casefold(),
                "name": lambda row: row["name"].casefold(),
                "mode": lambda row: (row["mode"] or "").casefold(),
                "cgpa": lambda row: float(row["cgpa"]) if row["cgpa"] else float("-inf"),
            }[roster_sort]
            roster.sort(key=roster_value, reverse=roster_direction == "desc")
        return render_template(
            "counsellors.html", counsellors=records, query=query, selected=selected,
            sort=sort, direction=direction, roster=roster, roster_query=roster_query,
            roster_sort=roster_sort, roster_direction=roster_direction,
        )

    @app.get("/sharepoint")
    def sharepoint_legacy_redirect():
        return redirect(url_for("local_data"))

    @app.get("/data-source")
    @login_required
    def local_data():
        return render_template(
            "data_source.html",
            data_directory=app.config["LOCAL_DATA_DIRECTORY"],
            master_workbook=app.config["LOCAL_MASTER_WORKBOOK"],
            registered_courses_csv=app.config["LOCAL_REGISTERED_COURSES_CSV"],
            specializations_workbook=app.config["LOCAL_SPECIALIZATIONS_WORKBOOK"],
            three_two_courses_workbook=app.config["LOCAL_THREE_TWO_COURSES_WORKBOOK"],
            cluster_data_workbook=app.config["LOCAL_CLUSTER_DATA_WORKBOOK"],
            physics_completed_workbook=app.config["LOCAL_PHYSICS_COMPLETED_WORKBOOK"],
        )

    @app.post("/data-source/sync")
    @login_required
    def local_data_sync():
        if request.form.get("csrf_token") != session.get("csrf_token"):
            abort(400)
        data_directory = Path(app.config["LOCAL_DATA_DIRECTORY"])
        master_path = data_directory / app.config["LOCAL_MASTER_WORKBOOK"]
        courses_path = data_directory / app.config["LOCAL_REGISTERED_COURSES_CSV"]
        specializations_path = data_directory / app.config["LOCAL_SPECIALIZATIONS_WORKBOOK"]
        three_two_courses_path = data_directory / app.config["LOCAL_THREE_TWO_COURSES_WORKBOOK"]
        cluster_data_path = data_directory / app.config["LOCAL_CLUSTER_DATA_WORKBOOK"]
        physics_completed_path = (
            data_directory / app.config["LOCAL_PHYSICS_COMPLETED_WORKBOOK"]
        )
        try:
            for source_path in (
                master_path, courses_path, specializations_path, three_two_courses_path,
                cluster_data_path, physics_completed_path,
            ):
                if not source_path.is_file():
                    raise FileNotFoundError(f"Local data file not found: {source_path}")
            courses = extract_registered_course_records(courses_path)
            specializations = extract_supplemental_records(
                specializations_path, "specializations"
            )
            _, three_two_courses = extract_registration_courses(three_two_courses_path)
            cluster_data = extract_cluster_records(cluster_data_path)
            physics_completed = extract_supplemental_records(
                physics_completed_path, "completed Engineering Physics"
            )
            summary = import_workbook(master_path, app.config["DATABASE"])
        except (OSError, RuntimeError, ValueError, sqlite3.Error) as error:
            flash(f"Local data sync failed: {error}", "error")
            return redirect(url_for("local_data"))
        replace_supplemental_records(
            app.config["DATABASE"],
            [
                ("courses", *courses),
                ("specializations", *specializations),
                ("cluster_assignments", *cluster_data),
                ("physics_completed", *physics_completed),
            ],
        )
        replace_registration_courses(app.config["DATABASE"], three_two_courses)
        flash(
            f"{summary} Supplemental rows: {len(courses[1])} registered courses; "
            f"{len(specializations[1])} specializations and "
            f"{len(three_two_courses)} 3-2 course options and "
            f"{len(cluster_data[1])} cluster course rows imported from local files. "
            "CRT/Non-CRT classifications were refreshed from the master workbook.",
            "success",
        )
        return redirect(url_for("local_data"))

    def supplemental_page(source, title, endpoint):
        source_row = g.db.execute(
            "SELECT columns_json FROM supplemental_sources WHERE source = ?", (source,)
        ).fetchone()
        columns = json.loads(source_row["columns_json"]) if source_row else []
        query = request.args.get("q", "").strip()
        sort = request.args.get("sort", "reg_no")
        direction = request.args.get("direction", "asc").lower()
        if direction not in {"asc", "desc"}:
            direction = "asc"
        where = (
            "source = ? AND NOT EXISTS ("
            "SELECT 1 FROM students hidden "
            "WHERE hidden.reg_no = supplemental_records.reg_no "
            f"AND NOT ({active_student_condition('hidden')}))"
        )
        params = [source]
        course_filters = {}
        filter_options = {}
        if source == "courses":
            filter_fields = {
                "academic_year": "AcademicYear",
                "study_year": "Study Year",
                "semester": "Semester",
            }
            for parameter, column in filter_fields.items():
                selected = request.args.get(parameter, "").strip()
                course_filters[parameter] = selected
                json_path = '$."' + column + '"'
                if selected:
                    where = " AND ".join((where, "json_extract(data_json, ?) = ?"))
                    params.extend((json_path, selected))
                filter_options[parameter] = [
                    row[0]
                    for row in g.db.execute(
                        """SELECT DISTINCT json_extract(data_json, ?) AS value
                           FROM supplemental_records
                           WHERE source = ? AND json_extract(data_json, ?) IS NOT NULL
                             AND json_extract(data_json, ?) != ''
                           ORDER BY value COLLATE NOCASE""",
                        (json_path, source, json_path, json_path),
                    ).fetchall()
                ]
        column_map = {column: column for column in columns}
        if sort not in {"reg_no", *column_map}:
            sort = "reg_no"
        if query:
            where += " AND (reg_no LIKE ? OR data_json LIKE ?)"
            params.extend((f"%{query}%", f"%{query}%"))
        if sort == "reg_no":
            order = f"reg_no COLLATE NOCASE {direction.upper()}"
        else:
            json_path = '$."' + sort.replace("\\", "\\\\").replace('"', '\\"') + '"'
            order = f"json_extract(data_json, ?) COLLATE NOCASE {direction.upper()}"
            params.append(json_path)
        records = g.db.execute(
            f"""SELECT reg_no, data_json,
                       EXISTS(SELECT 1 FROM students s WHERE s.reg_no = supplemental_records.reg_no)
                           AS has_profile
                FROM supplemental_records
                WHERE {where} ORDER BY {order}, reg_no LIMIT 500""",
            params,
        ).fetchall()
        registration_column = next(
            (
                column for column in columns
                if "".join(character for character in column.lower() if character.isalnum())
                in {"rollnumber", "rollno", "regno", "registrationno", "registrationnumber", "studentnumber", "studentid", "registrationid"}
            ),
            None,
        )
        rows = [
            {
                "reg_no": row["reg_no"],
                "data": json.loads(row["data_json"]),
                "has_profile": bool(row["has_profile"]),
            }
            for row in records
        ]
        return render_template(
            "supplemental.html", title=title, endpoint=endpoint, query=query,
            columns=columns, records=rows, sort=sort, direction=direction,
            registration_column=registration_column, course_filters=course_filters,
            filter_options=filter_options,
        )

    @app.get("/courses")
    @login_required
    def registered_courses():
        return supplemental_page("courses", "Registered courses", "registered_courses")

    @app.get("/specializations")
    @login_required
    def specializations():
        return supplemental_page(
            "specializations", "Student specializations", "specializations"
        )

    return app


app = create_app()


def main():
    import argparse
    from getpass import getpass

    parser = argparse.ArgumentParser(description="KL University CSIT student management")
    commands = parser.add_subparsers(dest="command", required=True)
    import_command = commands.add_parser("import-data", help="Import a local Excel workbook")
    import_command.add_argument(
        "workbook", help="Local workbook path to import into the student database"
    )
    admin_command = commands.add_parser("create-admin", help="Create or update an admin login")
    admin_command.add_argument("--username", required=True)
    commands.add_parser("run", help="Start the local web server")
    args = parser.parse_args()

    if args.command == "import-data":
        print(import_workbook(args.workbook, DB_PATH))
    elif args.command == "create-admin":
        username = args.username.strip()
        if not username:
            parser.error("Admin username must not be empty.")
        password = getpass("Admin password (minimum 12 characters): ")
        if len(password) < 12:
            parser.error("Admin password must be at least 12 characters.")
        with connect_db(DB_PATH) as db:
            db.execute(
                """INSERT INTO admins (username, password_hash) VALUES (?, ?)
                   ON CONFLICT(username) DO UPDATE SET password_hash = excluded.password_hash""",
                (username, generate_password_hash(password)),
            )
        print(f"Admin account '{username}' is ready.")
    elif args.command == "run":
        if not app.config["SECRET_KEY"]:
            parser.error("Set SECRET_KEY to a long, random value before starting the server.")
        app.run(host="0.0.0.0", port=5000, debug=False)


if __name__ == "__main__":
    main()
