import json
import csv
import io
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from werkzeug.security import generate_password_hash

from app import create_app
from data_import import (
    extract_cluster_records,
    extract_registered_course_records,
    extract_registration_courses,
    extract_supplemental_csv_records,
    extract_supplemental_records,
    import_workbook,
    replace_registration_courses,
    replace_supplemental_records,
)


class StudentPortalTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.workbook_path = self.root / "sample.xlsx"
        self.database_path = self.root / "students.sqlite3"
        self._create_workbook()
        import_workbook(self.workbook_path, self.database_path)
        self.cluster_data_path = self._create_cluster_workbook()
        cluster_data = extract_cluster_records(self.cluster_data_path)
        courses = self._create_supplemental_workbook(
            "Roll Number", "Course Code", "Course Title",
            ["1234567890", "CS101", "Foundations"],
        )
        self._append_workbook_row(courses, ["1234567890", "CS102", "Data Structures"])
        self.courses_csv_path = self.root / "courses.csv"
        with self.courses_csv_path.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow([
                "University ID", "Name", "CourseCode", "CourseDesc",
                "AcademicYear", "Study Year", "Semester",
            ])
            writer.writerow([
                "1234567890", "Test Student", "CS101", "Foundations",
                "2025-2026", "2", "Even Sem",
            ])
            writer.writerow([
                "1234567890", "Test Student", "CS102", "Data Structures",
                "2026-2027", "3", "Odd Sem",
            ])
        self.three_two_courses_path = self._create_registration_courses_workbook()
        self.physics_completed_path = self._create_supplemental_workbook(
            "University ID", "Name", ["1234567892", "Second Student"],
        )
        specializations = self._create_supplemental_workbook(
            "Registration No", "Specialization",
            row=["1234567890", "Artificial Intelligence"],
        )
        replace_supplemental_records(
            self.database_path,
            [
                (
                    "courses",
                    *extract_supplemental_csv_records(
                        self.courses_csv_path, "registered courses"
                    ),
                ),
                (
                    "specializations",
                    *extract_supplemental_records(specializations, "specializations"),
                ),
                ("cluster_assignments", *cluster_data),
                (
                    "physics_completed",
                    *extract_supplemental_records(
                        self.physics_completed_path, "completed Engineering Physics"
                    ),
                ),
            ],
        )
        _, registration_courses = extract_registration_courses(self.three_two_courses_path)
        replace_registration_courses(self.database_path, registration_courses)
        db = sqlite3.connect(self.database_path)
        try:
            db.execute(
                "INSERT INTO admins (username, password_hash) VALUES (?, ?)",
                ("admin", generate_password_hash("test-password-123")),
            )
            db.commit()
        finally:
            db.close()
        self.app = create_app(
            {
                "TESTING": True,
                "SECRET_KEY": "test-key",
                "DATABASE": self.database_path,
                "LOCAL_DATA_DIRECTORY": self.root,
                "LOCAL_MASTER_WORKBOOK": self.workbook_path.name,
                "LOCAL_REGISTERED_COURSES_CSV": self.courses_csv_path.name,
                "LOCAL_SPECIALIZATIONS_WORKBOOK": specializations.name,
                "LOCAL_THREE_TWO_COURSES_WORKBOOK": self.three_two_courses_path.name,
                "LOCAL_CLUSTER_DATA_WORKBOOK": self.cluster_data_path.name,
                "LOCAL_PHYSICS_COMPLETED_WORKBOOK": self.physics_completed_path.name,
            }
        )
        self.client = self.app.test_client()

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_local_data_paths_load_from_config(self):
        config_path = self.root / "config.json"
        config_path.write_text(json.dumps({
            "DATA_DIRECTORY": str(self.root),
            "MASTER_WORKBOOK": "master.xlsx",
            "REGISTERED_COURSES_CSV": "courses.csv",
            "SPECIALIZATIONS_WORKBOOK": "specializations.xlsx",
            "THREE_TWO_COURSES_WORKBOOK": "Y24_3_1_Evensem_subjects.xlsx",
            "CLUSTER_DATA_WORKBOOK": "Y24 3-1 Courses Cluster wise Data.xlsx",
            "PHYSICS_COMPLETED_WORKBOOK": "physics_y24_completed.xlsx",
        }), encoding="utf-8")
        with patch("app.LOCAL_DATA_CONFIG_PATH", config_path):
            configured_app = create_app({
                "TESTING": True,
                "SECRET_KEY": "test-key",
                "DATABASE": self.database_path,
            })

        self.assertEqual(configured_app.config["LOCAL_DATA_DIRECTORY"], self.root)
        self.assertEqual(configured_app.config["LOCAL_MASTER_WORKBOOK"], "master.xlsx")
        self.assertEqual(configured_app.config["LOCAL_REGISTERED_COURSES_CSV"], "courses.csv")
        self.assertEqual(
            configured_app.config["LOCAL_SPECIALIZATIONS_WORKBOOK"], "specializations.xlsx"
        )
        self.assertEqual(
            configured_app.config["LOCAL_THREE_TWO_COURSES_WORKBOOK"],
            "Y24_3_1_Evensem_subjects.xlsx",
        )
        self.assertEqual(
            configured_app.config["LOCAL_CLUSTER_DATA_WORKBOOK"],
            "Y24 3-1 Courses Cluster wise Data.xlsx",
        )
        self.assertEqual(
            configured_app.config["LOCAL_PHYSICS_COMPLETED_WORKBOOK"],
            "physics_y24_completed.xlsx",
        )

    def test_local_data_sync_imports_all_sources(self):
        self._login()
        self.client.get("/data-source")
        with self.client.session_transaction() as browser_session:
            csrf_token = browser_session["csrf_token"]
        response = self.client.post(
            "/data-source/sync", data={"csrf_token": csrf_token}
        )

        self.assertEqual(response.status_code, 302)
        self.assertIn("/data-source", response.headers["Location"])
        db = sqlite3.connect(self.database_path)
        try:
            courses = db.execute(
                "SELECT COUNT(*) FROM supplemental_records WHERE source = 'courses'"
            ).fetchone()[0]
            specializations = db.execute(
                "SELECT COUNT(*) FROM supplemental_records WHERE source = 'specializations'"
            ).fetchone()[0]
            registration_courses = db.execute(
                "SELECT COUNT(*) FROM registration_courses"
            ).fetchone()[0]
            cluster_records = db.execute(
                "SELECT COUNT(*) FROM supplemental_records WHERE source = 'cluster_assignments'"
            ).fetchone()[0]
            physics_completed = db.execute(
                "SELECT COUNT(*) FROM supplemental_records WHERE source = 'physics_completed'"
            ).fetchone()[0]
            crt_students = db.execute(
                "SELECT COUNT(*) FROM supplemental_records WHERE source = 'crt_students'"
            ).fetchone()[0]
        finally:
            db.close()
        self.assertEqual(courses, 2)
        self.assertEqual(specializations, 1)
        self.assertEqual(registration_courses, 9)
        self.assertEqual(cluster_records, 4)
        self.assertEqual(physics_completed, 1)
        self.assertEqual(crt_students, 2)

    def test_registered_course_export_imports_excel_with_csv_suffix(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([
            "University ID", "Name", "CourseCode", "LTPS", "Section", "Semester",
        ])
        sheet.append([1234567890, "Test Student", "C000", "L", "S-1-MA", "Even Sem"])
        path = self.root / "StudentRegisteredCoursesList_1797221862.csv.xlsx"
        workbook.save(path)
        workbook.close()

        columns, records = extract_registered_course_records(path)

        self.assertIn("University ID", columns)
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["reg_no"], "1234567890")
        self.assertEqual(json.loads(records[0]["data_json"])["CourseCode"], "C000")

    def _create_workbook(self):
        workbook = Workbook()
        students = workbook.active
        students.title = "Y24 COUNSELLING DATA"
        students.append([
            "S.No", "Reg.No", "NAME OF THE STUDENT", "Mode", "Gender", "Category",
            "State of Domicile", "Nationality", "Hostler/ DayScholar", "CGPA",
            "Backlog Count", "Student Mobile Number", "AAdhar Number", "Father Name",
            "Parent Contact No", "Emp No", "Counsellor Name", "Counsellor Contact Number",
        ])
        students.append([
            1, 1234567890, "Test Student", "CRT", "Female", "OC", "Test State", "India",
            "Hostler", 9.1, 1, 9000000000, "1111 2222 3333", "Parent", 9111111111,
            123, "Counsellor Test", 9222222222,
        ])
        students.append([
            2, 1234567892, "Second Student", "NON CRT", "Male", "OC", "Test State",
            "India", "DayScholar", 8.8, 0, 9000000001, None, "Parent Two", 9111111112,
            124, "Counsellor Test", 9333333333,
        ])

        honors = workbook.create_sheet("Honors")
        honors.append(["S.No", "University ID", "Name"])
        honors.append([1, 1234567890, "Test Student"])

        tracks = workbook.create_sheet("HTE HTR HTI Students List")
        tracks.append(["Y24 Placement"])
        tracks.append(["Sl No", "REG", "STUDENT_ID", "STUDENT NAME", "ADMITTED BRANCH"])
        tracks.append([])
        tracks.append([1, "Y24", 1234567890, "Test Student", "HTE"])
        tracks.append([2, "Y24", 1234567891, "Supplemental Student", "HTR"])
        tracks.append([3, "Y24", 1234567892, "Second Student", "HTI"])

        modes = workbook.create_sheet("CRT & NON CRT LIST")
        modes.append(["Y24 classification"])
        modes.append(["S.No", "Reg.No", "NAME OF THE STUDENT", "Mode", "CGPA"])
        modes.append([1, 1234567890, "Test Student", "CRT", 9.1])
        modes.append([2, 1234567892, "Second Student", "NON CRT", 8.8])

        social = workbook.create_sheet("SOCIAL INTERNSHIP PENDING LSIT")
        social.append(["Pending"])
        social.append([])
        social.append(["S.NO.", "Reg.No", "NAME OF THE STUDENT", "Emp No", "Counsellor Name"])
        social.append([1, 1234567890, "Test Student", 123, "Counsellor Test"])

        cert = workbook.create_sheet("CC COURSE PENDING LSIT")
        cert.append(["Pending"])
        cert.append(["S.No", "Reg.No", "NAME OF THE STUDENT", "Emp No", "Counsellor Name"])

        backlog = workbook.create_sheet("Backlogs & DT Data")
        backlog.append([
            "Sno.", "Student Number", "Student Name", "Counsellor Emp No",
            "Counsellor Name", "Backlog Count", "Course Code", "Grade / Status",
            "Backlog Category", "Academic Year", "Semester", "Attempt",
            "Parents Communication(Yes/No)", "Remarks",
        ])
        backlog.append([
            1, 1234567890, "Test Student", 123, "Counsellor Test", 1, "CS101",
            "F", "Fail (F)", "2025-2026", "Odd Sem", 1, "Yes", "Follow up",
        ])
        backlog.append([
            2, 1234567890, "Test Student", 123, "Counsellor Test", 1, "CS102",
            None, None, "2025-2026", "Odd Sem", 1, None, None,
        ])
        workbook.save(self.workbook_path)

    def _create_registration_courses_workbook(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([
            "Course Bucket", "COHORT", "SPECALIZATION", "COURSE CODE",
            "COURSE NAME", "Course Category", "L", "T", "P", "S", "CR", "CH",
            "OFFERED BY", "OFFERED TO", "Cluster-1 Sections", "Cluster-2 Sections",
            "S-1", "S-2", "S-51", "S-52",
        ])
        sheet.append(["C0", "E01", None, "C000", "Common C0", "SDC", 1, 0, 0, 2, 2, 3, "CSIT", "CSIT", 2, 2, 10, 5, 7, 8])
        sheet.append(["C1", "E01", "Artificial Intelligence", "C101", "Specialization C1", "PE-2", 3, 0, 0, 0, 3, 3, "CSIT", "CSIT", 1, 0, 9, None, None, None])
        sheet.append(["C2", "E01", "Artificial Intelligence", "C201", "Specialization C2", "PE-3", 3, 0, 0, 0, 3, 3, "CSIT", "CSIT", 1, 0, None, 8, None, None])
        sheet.append(["C3", "E01", None, "C300", "Common C3", "PCC", 2, 1, 1, 0, 4, 4, "CSIT", "CSIT", 1, 1, 20, None, 15, None])
        sheet.append(["C5", "E01", None, "C500", "Common C5", "VAC", 0, 0, 0, 2, 1, 2, "CSIT", "CSIT", 1, 1, None, 10, None, 13])
        sheet.append(["C5", "E01", None, "VAC-3", "Value added course 3", "VAC", 0, 0, 0, 2, 0.5, 2, "CSIT", "CSIT", 1, 1, None, 10, None, 13])
        sheet.append(["C4", "E01", None, "22PH1005", "Engineering Physics", "Basic Sciences", 3, 0, 2, 0, 3, 5, "CSIT", "CSIT", 1, 1, 10, 5, 7, 8])
        sheet.append(["C6", "E01", "HONORS", "C601", "Honors course", "HFC", 3, 0, 1, 0, 3, 4, "CSIT", "CSIT", 1, 0, 40, None, None, None])
        sheet.append(["C6", "E01", None, "C602", "HTI course", "HIC", 0, 0, 3, 1, 3, 4, "CSIT", "CSIT", 0, 1, None, None, 2, None])
        path = self.root / "Y24_3_1_Evensem_subjects.xlsx"
        workbook.save(path)
        return path

    def _create_cluster_workbook(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([
            "University ID", "Name", "CourseCode", "CourseDesc", "Bucket Group",
            "Course Nature", "AcademicYear", "Semester", "Study Year", "Section",
            "LTPS", "Cluster",
        ])
        sheet.append([
            1234567890, "Test Student", "CS101", "Foundations", "PCC", "Regular",
            "2026-2027", "Odd Sem", "3", "S-1-MA", "L", "Cluster 1",
        ])
        sheet.append([
            1234567890, "Test Student", "CS101", "Foundations", "PCC", "Regular",
            "2026-2027", "Odd Sem", "3", "S-1-P", "P", "Cluster 1",
        ])
        sheet.append([
            1234567892, "Second Student", "CS201", "Data Structures", "PCC", "Regular",
            "2026-2027", "Odd Sem", "3", "S-51-MA", "L", "Cluster 2",
        ])
        sheet.append([
            1234567893, "Alpha Student", "CS301", "Database Systems", "PE1", "Regular",
            "2026-2027", "Odd Sem", "3", "S-2-MA", "L", "Cluster 1",
        ])
        path = self.root / "cluster.xlsx"
        workbook.save(path)
        return path

    def _create_supplemental_workbook(self, *headers_and_row, row=None):
        if row is None:
            *headers, row = headers_and_row
        else:
            headers = headers_and_row
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(headers)
        sheet.append(row)
        path = self.root / f"{headers[0].replace(' ', '_')}.xlsx"
        workbook.save(path)
        return path

    def _append_workbook_row(self, path, row):
        from openpyxl import load_workbook

        workbook = load_workbook(path)
        workbook.active.append(row)
        workbook.save(path)
        workbook.close()

    def _login(self):
        response = self.client.get("/login")
        with self.client.session_transaction() as session:
            token = session["csrf_token"]
        response = self.client.post(
            "/login",
            data={"csrf_token": token, "username": "admin", "password": "test-password-123"},
        )
        self.assertEqual(response.status_code, 302)

    def test_import_and_admin_only_access(self):
        response = self.client.get("/")
        self.assertEqual(response.status_code, 302)
        self._login()
        self.assertIn(b"Student overview", self.client.get("/").data)
        self.assertNotIn(b"Test Student", self.client.get("/students?q=1234567890").data)

    def test_profile_includes_all_imported_lists(self):
        self._login()
        response = self.client.get("/students/1234567890")
        self.assertEqual(response.status_code, 200)
        for value in (
            b"1111 2222 3333", b"HTE", b"Social Internship Pending", b"CS101", b"Honors",
        ):
            self.assertIn(value, response.data)
        filtered_profile = self.client.get(
            "/students/1234567890?course_q=CS102&course_sort=Course%20Code&course_direction=desc"
            "&specialization_q=Artificial&specialization_sort=Specialization"
        )
        self.assertIn(b"Data Structures", filtered_profile.data)
        self.assertNotIn(b"Foundations", filtered_profile.data)
        self.assertIn(b"Artificial Intelligence", filtered_profile.data)

    def test_profile_and_cluster_list_use_the_pe1_cluster(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.execute(
                """INSERT INTO supplemental_records
                   (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                (
                    "cluster_assignments",
                    "1234567890",
                    99,
                    json.dumps({
                        "Bucket Group": "PE1",
                        "CourseCode": "PE101",
                        "Cluster": "Cluster 2",
                    }),
                ),
            )
            db.commit()
        finally:
            db.close()
        self._login()

        response = self.client.get("/students/1234567890")
        cluster_page = self.client.get(
            "/cluster-students?roll_no=1234567890"
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn(
            b"<dt>Cluster</dt><dd><span class=\"chip\">Cluster 2</span></dd>",
            response.data,
        )
        self.assertNotIn(
            b"<dt>Cluster</dt><dd><span class=\"chip\">Cluster 1</span></dd>",
            response.data,
        )
        self.assertIn(b"<td><span class=\"chip\">Cluster 2</span></td>", cluster_page.data)
        self.assertNotIn(b"<td><span class=\"chip\">Cluster 1</span></td>", cluster_page.data)

    def test_honors_page_lists_workbook_students(self):
        self._login()
        response = self.client.get("/honors")
        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Test Student", response.data)
        self.assertIn(b"1234567890", response.data)

    def test_cluster_students_page_groups_course_components(self):
        self._login()
        all_clusters = self.client.get("/cluster-students")
        self.assertEqual(all_clusters.status_code, 200)
        self.assertIn(b"Cluster 1", all_clusters.data)
        self.assertIn(b"Cluster 2", all_clusters.data)
        self.assertIn(b"S-1-MA, S-1-P", all_clusters.data)
        self.assertIn(b"(L, P)", all_clusters.data)

        cluster_two = self.client.get(
            "/cluster-students?cluster=Cluster+2&roll_no=1234567892"
        )
        self.assertIn(b"Second Student", cluster_two.data)
        self.assertIn(b"Data Structures", cluster_two.data)
        self.assertNotIn(b"Test Student", cluster_two.data)
        self.assertIn(b'name="roll_no"', all_clusters.data)
        self.assertIn(b'name="cluster"', all_clusters.data)
        for removed_filter in (b"Study year", b"Course nature", b"Bucket group"):
            self.assertNotIn(removed_filter, all_clusters.data)
        roll_number_search = self.client.get(
            "/cluster-students?roll_no=1234567890"
        )
        self.assertIn(b"Test Student", roll_number_search.data)
        self.assertNotIn(b"Second Student", roll_number_search.data)
        ascending = self.client.get(
            "/cluster-students?cluster=Cluster+1&sort=name&direction=asc"
        ).data
        descending = self.client.get(
            "/cluster-students?cluster=Cluster+1&sort=name&direction=desc"
        ).data
        self.assertLess(ascending.index(b"Alpha Student"), ascending.index(b"Test Student"))
        self.assertLess(descending.index(b"Test Student"), descending.index(b"Alpha Student"))

    def test_employment_page_classifies_master_roster_and_shows_cluster(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.execute(
                "UPDATE students SET mode = 'NON CRT' WHERE reg_no = ?",
                ("1234567890",),
            )
            db.execute(
                "UPDATE students SET mode = 'CRT' WHERE reg_no = ?",
                ("1234567892",),
            )
            db.commit()
        finally:
            db.close()
        self._login()

        response = self.client.get("/employment")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"All master-list students", response.data)
        self.assertIn(b"Category (CRT/NONCRT)", response.data)
        compact_response = b"".join(response.data.split())
        self.assertIn(b"<td>1</td><tdclass=\"mono\">", compact_response)
        self.assertIn(b">1234567890</a></td><td>TestStudent</td>", compact_response)
        self.assertIn(b"<td>CRT</td><td>Cluster1</td>", compact_response)
        self.assertIn(b"<td>NON CRT</td><td>Cluster 2</td>", response.data)
        non_crt = self.client.get("/employment?category=NONCRT")
        self.assertNotIn(b"Test Student", non_crt.data)
        self.assertIn(b"Second Student", non_crt.data)

    def test_3_2_registration_courses_apply_student_rules(self):
        self._login()
        db = sqlite3.connect(self.database_path)
        try:
            db.execute(
                """INSERT INTO supplemental_records
                   (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                (
                    "cluster_assignments",
                    "1234567890",
                    99,
                    json.dumps({
                        "Bucket Group": "PE1",
                        "CourseCode": "PE101",
                        "Cluster": "Cluster 2",
                    }),
                ),
            )
            db.commit()
        finally:
            db.close()
        honors_student = self.client.get("/registration-3-2?reg_no=1234567890&cluster=1")
        self.assertEqual(honors_student.status_code, 200)
        for value in (b"Common C0", b"Specialization C1", b"Specialization C2",
                      b"Common C3", b"Common C5", b"Honors course"):
            self.assertIn(value, honors_student.data)
        self.assertIn(b"C601", honors_student.data)
        self.assertNotIn(b"C602", honors_student.data)
        self.assertIn(b">S-51, S-52</td>", honors_student.data)
        self.assertIn(b"Sections \xc2\xb7 Cluster 2", honors_student.data)
        self.assertNotIn(b"Sections \xc2\xb7 Cluster 1", honors_student.data)

        hti_student = self.client.get("/registration-3-2?reg_no=1234567892&cluster=2")
        self.assertIn(b"C602", hti_student.data)
        self.assertNotIn(b"C601", hti_student.data)
        self.assertIn(b">S-51, S-52</td>", hti_student.data)
        self.assertIn(b">S-52</td>", hti_student.data)

        specialization_view = self.client.get(
            "/registration-3-2?specialization=Artificial+Intelligence&cluster=2"
        )
        self.assertIn(b"Specialization C1", specialization_view.data)
        self.assertNotIn(b"HTI course", specialization_view.data)
        self.assertIn(b"Sections \xc2\xb7 Cluster 2", specialization_view.data)
        unselected_cluster = self.client.get(
            "/registration-3-2?specialization=Artificial+Intelligence"
        )
        self.assertIn(b"Choose a cluster above", unselected_cluster.data)

    def test_3_2_registration_lists_all_courses_for_counsellor_students(self):
        db = sqlite3.connect(self.database_path)
        try:
            for row_number, reg_no, name, course_code in (
                (980, "1234567890", "Test Student", "C000"),
                (981, "1234567892", "Second Student", "VAC-3"),
            ):
                db.execute(
                    """INSERT INTO supplemental_records
                       (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                    (
                        "courses",
                        reg_no,
                        row_number,
                        json.dumps({
                            "University ID": reg_no,
                            "Name": name,
                            "CourseCode": course_code,
                            "AcademicYear": "2026-2027",
                            "Semester": "Even Sem",
                            "Study Year": "3",
                        }),
                    ),
                )
            db.commit()
        finally:
            db.close()
        self._login()

        response = self.client.get(
            "/registration-3-2?counsellor=counsellortest&cluster=2"
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Test Student", response.data)
        self.assertIn(b"Second Student", response.data)
        self.assertIn(b"Common C0", response.data)
        self.assertIn(b"Honors course", response.data)
        self.assertIn(b"HTI course", response.data)
        self.assertIn(b"Sections \xc2\xb7 Cluster 1", response.data)
        self.assertIn(b">S-51, S-52</td>", response.data)
        self.assertIn(b"2 students", response.data)
        self.assertIn(b'body class="counsellor-print-page"', response.data)
        self.assertIn(b"Counsellor: Counsellor Test", response.data)
        self.assertIn(b"Print counsellor report", response.data)
        self.assertIn(b'class="registration-course-table"', response.data)
        self.assertIn(b'href="/registration-analysis"', response.data)
        self.assertIn(b'href="/registration-deviations"', response.data)
        self.assertIn(b'data-registration-state="registered"', response.data)
        self.assertIn(b'data-registration-state="pending"', response.data)

        registered_student = self.client.get(
            "/registration-3-2?reg_no=1234567890"
        )
        self.assertIn(b"Registered", registered_student.data)
        self.assertIn(b'data-registration-state="registered"', registered_student.data)
        pending_student = self.client.get(
            "/registration-3-2?reg_no=1234567892"
        )
        self.assertIn(b"Not registered", pending_student.data)
        self.assertIn(b'data-registration-state="pending"', pending_student.data)

        registration_page = self.client.get("/registration-3-2")
        self.assertIn(
            b'href="/registration-3-2?view=registration-status"',
            registration_page.data,
        )
        registered_list = self.client.get(
            "/registration-3-2?view=registration-status"
        )
        self.assertIn(b"Registered students", registered_list.data)
        self.assertIn(b"Test Student", registered_list.data)
        self.assertIn(b"Counsellor name", registered_list.data)
        self.assertIn(b"Counsellor Test", registered_list.data)
        self.assertNotIn(b"Second Student", registered_list.data)
        pending_list = self.client.get(
            "/registration-3-2?view=registration-status&registration_status=pending"
        )
        self.assertIn(b"Not registered students", pending_list.data)
        self.assertIn(b"Second Student", pending_list.data)
        self.assertIn(b"Counsellor Test", pending_list.data)
        self.assertNotIn(b"Test Student", pending_list.data)

    def test_registration_analysis_reports_wrong_and_missing_selections(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.execute("DELETE FROM placement_tracks WHERE reg_no = ?", ("1234567890",))
            db.execute(
                """UPDATE supplemental_records SET data_json = ?
                   WHERE source = 'specializations' AND reg_no = ?""",
                (
                    json.dumps({"Specialization": "Cyber Security and Blockchain Technology"}),
                    "1234567890",
                ),
            )
            db.execute(
                "INSERT INTO registration_courses (row_number, data_json) VALUES (?, ?)",
                (
                    50,
                    json.dumps({
                        "Course Bucket": "C1",
                        "SPECALIZATION": "Cyber Security and Blockchain Technology",
                        "COURSE CODE": "C102",
                        "COURSE NAME": "Cyber Security Basics",
                        "Course Category": "PE-2",
                        "S-1": 10,
                    }),
                ),
            )
            for row_number, component, section in (
                (901, "L", "S-1-MA"),
                (902, "P", "S-2-P"),
            ):
                db.execute(
                    """INSERT INTO supplemental_records
                       (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                    (
                        "courses",
                        "1234567890",
                        row_number,
                        json.dumps({
                            "University ID": "1234567890",
                            "Name": "Test Student",
                            "CourseCode": "C101",
                            "LTPS": component,
                            "Bucket Group": "PE2",
                            "AcademicYear": "2026-2027",
                            "Semester": "Even Sem",
                            "Study Year": "3",
                            "Section": section,
                        }),
                    ),
                )
            db.execute(
                """INSERT INTO supplemental_records
                   (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                (
                    "courses",
                    "9999999999",
                    903,
                    json.dumps({
                        "University ID": "9999999999",
                        "Name": "No Course Student",
                        "AcademicYear": "2026-2027",
                        "Semester": "Even Sem",
                        "Study Year": "3",
                    }),
                ),
            )
            db.commit()
        finally:
            db.close()
        self._login()

        response = self.client.get("/registration-analysis")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Wrong specialization", response.data)
        self.assertIn(b'<a class="stat-card stat-card-link" href="/registration-analysis?issue=Wrong+specialization">', response.data)
        self.assertIn(b'<span>Wrong specialization</span><strong>1</strong>', response.data)
        self.assertIn(b"Wrong cluster section", response.data)
        self.assertIn(b"Component section mismatch", response.data)
        self.assertIn(b"Required course missing", response.data)
        self.assertIn(b"C101", response.data)
        self.assertIn(b'href="/registration-analysis?issue=Wrong+specialization"', response.data)
        self.assertIn(b'href="/registration-analysis?view=students"', response.data)
        filtered = self.client.get(
            "/registration-analysis?issue=Component+section+mismatch&q=1234567890"
        )
        self.assertIn(b"Components for this course use different sections", filtered.data)
        self.assertIn(b'<td><span class="chip">Component section mismatch</span></td>', filtered.data)
        self.assertNotIn(b'<td><span class="chip">Wrong specialization</span></td>', filtered.data)
        student_list = self.client.get("/registration-analysis?view=students")
        self.assertIn(b"Analyzed students", student_list.data)
        self.assertIn(b"Test Student", student_list.data)
        self.assertIn(b"Wrong specialization", student_list.data)
        self.assertIn(b"Required CR / CH", student_list.data)
        self.assertIn(b"Registered CR / L+T+P+S", student_list.data)
        self.assertIn(b"Course load mismatch", response.data)
        report = self.client.get("/registration-deviations")
        self.assertEqual(report.status_code, 200)
        self.assertIn(b"Required vs registered course load", report.data)
        self.assertIn(b"Required Course Hours (CH)", report.data)
        for column in (
            b"ProfileID", b"University ID", b"CourseCode", b"LTPS",
            b"CourseDesc", b"Section", b"remarks",
        ):
            self.assertIn(column, report.data)
        self.assertIn(b"Remove Specialization C1 (C101)", report.data)
        self.assertIn(b"Add Cyber Security Basics (C102)", report.data)
        self.assertIn(b"Align all L/T/P/S components to the same section", report.data)
        self.assertNotIn(b"9999999999", report.data)
        filtered_report = self.client.get("/registration-deviations?q=C102")
        self.assertIn(b"Cyber Security Basics", filtered_report.data)
        csv_report = self.client.get("/registration-deviations?download=csv")
        self.assertEqual(csv_report.mimetype, "text/csv")
        self.assertIn("attachment; filename=registration-deviations-2026-2027.csv",
                      csv_report.headers["Content-Disposition"])
        csv_rows = list(csv.reader(io.StringIO(
            csv_report.get_data(as_text=True).lstrip("\ufeff")
        )))
        self.assertEqual(
            csv_rows[0],
            [
                "ProfileID", "University ID", "Name", "CourseCode", "LTPS",
                "CourseDesc", "Bucket Group", "Course Nature", "AcademicYear",
                "Semester", "Study Year", "Section", "RegisterDate",
                "course ref id", "Offered To", "Offered By",
                "Required Credits (CR)", "Registered Credits (CR)",
                "Required Course Hours (CH)", "Registered Course Hours (L+T+P+S)",
                "Credit Difference", "Course Hour Difference", "remarks",
            ],
        )
        self.assertTrue(any("Cyber Security Basics (C102)" in row[-1] for row in csv_rows[1:]))

    def test_registration_analysis_skips_vac3_and_checks_engineering_physics(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.execute("DELETE FROM placement_tracks WHERE reg_no = ?", ("1234567890",))
            db.execute(
                """INSERT INTO supplemental_records
                   (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                (
                    "courses",
                    "1234567890",
                    904,
                    json.dumps({
                        "University ID": "1234567890",
                        "Name": "Test Student",
                        "CourseCode": "VAC-3",
                        "LTPS": "S",
                        "Bucket Group": "C5",
                        "AcademicYear": "2026-2027",
                        "Semester": "Even Sem",
                        "Study Year": "3",
                        "Section": "S-2-S",
                    }),
                ),
            )
            db.execute(
                """INSERT INTO supplemental_records
                   (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                (
                    "courses",
                    "1234567890",
                    905,
                    json.dumps({
                        "University ID": "1234567890",
                        "Name": "Test Student",
                        "CourseCode": "C000",
                        "LTPS": "L",
                        "Bucket Group": "C0",
                        "AcademicYear": "2026-2027",
                        "Semester": "Even Sem",
                        "Study Year": "3",
                        "Section": "S-1-MA",
                    }),
                ),
            )
            db.commit()
        finally:
            db.close()
        self._login()

        analysis = self.client.get("/registration-analysis")
        self.assertEqual(analysis.status_code, 200)
        self.assertNotIn(b"VAC-3", analysis.data)

        physics_missing = self.client.get(
            "/registration-analysis?issue=Required+course+missing&q=1234567890"
        )
        self.assertIn(b"22PH1005", physics_missing.data)
        self.assertIn(b"Engineering Physics", physics_missing.data)

        physics_completed = self.client.get(
            "/registration-analysis?issue=Required+course+missing&q=1234567892"
        )
        self.assertNotIn(b"22PH1005", physics_completed.data)
        student_list = self.client.get("/registration-analysis?view=students")
        self.assertIn(b"Test Student", student_list.data)
        self.assertNotIn(b"Second Student", student_list.data)
        self.assertIn(b"19 / 24", student_list.data)
        self.assertIn(b"2 / 1", student_list.data)
        self.assertIn(b"-17 / -23", student_list.data)

    def test_registration_analysis_excludes_hte_htr_and_hti_students(self):
        db = sqlite3.connect(self.database_path)
        try:
            for row_number, reg_no, name in (
                (950, "1234567890", "Test Student"),
                (951, "1234567891", "Supplemental Student"),
                (952, "1234567892", "Second Student"),
            ):
                db.execute(
                    """INSERT INTO supplemental_records
                       (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                    (
                        "courses",
                        reg_no,
                        row_number,
                        json.dumps({
                            "University ID": reg_no,
                            "Name": name,
                            "CourseCode": "C000",
                            "LTPS": "L",
                            "Bucket Group": "C0",
                            "AcademicYear": "2026-2027",
                            "Semester": "Even Sem",
                            "Study Year": "3",
                            "Section": "S-1-MA",
                        }),
                    ),
                )
            db.commit()
        finally:
            db.close()
        self._login()

        students = self.client.get("/registration-analysis?view=students")
        for reg_no in (b"1234567890", b"1234567891", b"1234567892"):
            self.assertNotIn(reg_no, students.data)

        deviations = self.client.get("/registration-deviations")
        for reg_no in (b"1234567890", b"1234567891", b"1234567892"):
            self.assertNotIn(reg_no, deviations.data)

    def test_registration_analysis_shows_counsellor_registered_and_pending_counts(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.execute(
                "DELETE FROM placement_tracks WHERE reg_no IN (?, ?)",
                ("1234567890", "1234567892"),
            )
            db.execute(
                """INSERT INTO supplemental_records
                   (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                (
                    "courses",
                    "1234567890",
                    960,
                    json.dumps({
                        "University ID": "1234567890",
                        "Name": "Test Student",
                        "CourseCode": "C000",
                        "LTPS": "L",
                        "Bucket Group": "C0",
                        "AcademicYear": "2026-2027",
                        "Semester": "Even Sem",
                        "Study Year": "3",
                        "Section": "S-1-MA",
                    }),
                ),
            )
            db.commit()
        finally:
            db.close()
        self._login()

        response = self.client.get("/registration-analysis?view=counsellors")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Counsellor-wise registration counts", response.data)
        self.assertIn(b"Registered students", response.data)
        self.assertIn(b"Pending students", response.data)
        self.assertIn(b"<td>Counsellor Test</td><td>1</td>", response.data)
        self.assertIn(b"<td>1</td><td>2</td>", response.data)

    def test_counsellor_registration_counts_include_separate_placement_categories(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.execute(
                """UPDATE students SET name = ?, counsellor_name = ?
                   WHERE reg_no = ?""",
                ("Supplemental Student", "Counsellor Test", "1234567891"),
            )
            for row_number, reg_no, name in (
                (970, "1234567890", "Test Student"),
                (971, "1234567891", "Supplemental Student"),
                (972, "1234567892", "Second Student"),
            ):
                db.execute(
                    """INSERT INTO supplemental_records
                       (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                    (
                        "courses",
                        reg_no,
                        row_number,
                        json.dumps({
                            "University ID": reg_no,
                            "Name": name,
                            "CourseCode": "C000",
                            "LTPS": "L",
                            "AcademicYear": "2026-2027",
                            "Semester": "Even Sem",
                            "Study Year": "3",
                        }),
                    ),
                )
            db.commit()
        finally:
            db.close()
        self._login()

        response = self.client.get("/registration-analysis?view=counsellors")

        self.assertEqual(response.status_code, 200)
        for label in (
            b"All students",
            b"Regular students",
            b"HTE students",
            b"HTR students",
            b"HTI students",
        ):
            self.assertIn(label, response.data)
        compact_response = b"".join(response.data.split())
        self.assertIn(
            b"<td>CounsellorTest</td><td>3</td><td>0</td><td>3</td>"
            b"<td>0</td><td>1</td><td>1</td><td>1</td>",
            compact_response,
        )

    def test_registered_courses_filter_by_academic_year_study_year_and_semester(self):
        self._login()
        filtered = self.client.get(
            "/courses?q=1234567890&academic_year=2025-2026&study_year=2&semester=Even+Sem"
        )

        self.assertEqual(filtered.status_code, 200)
        self.assertIn(b'class="registered-course-table"', filtered.data)
        self.assertIn(b"CS101", filtered.data)
        self.assertNotIn(b"CS102", filtered.data)
        self.assertIn(b'value="2025-2026" selected', filtered.data)
        self.assertIn(b'value="2" selected', filtered.data)
        self.assertIn(b'value="Even Sem" selected', filtered.data)
        mismatch = self.client.get(
            "/courses?academic_year=2025-2026&study_year=3&semester=Even+Sem"
        )
        self.assertIn(b"No records match that search.", mismatch.data)

    def test_list_views_and_csrf_logout(self):
        self._login()
        dashboard = self.client.get("/").data
        self.assertIn(b">HTE<", dashboard)
        self.assertIn(b">HTR<", dashboard)
        self.assertIn(b">HTI<", dashboard)
        for excluded_status in (b"Dropout", b"Drop Out", b"Left", b"Expired"):
            self.assertNotIn(excluded_status, dashboard)
        self.assertIn(b"Currently available", dashboard)
        backlog_page = self.client.get("/backlogs?category=backlog").data
        self.assertIn(b"Backlog students", backlog_page)
        self.assertIn(b"CS101, CS102", backlog_page)
        for path in (
            "/placement?track=HTE",
            "/employment?mode=CRT",
            "/backlogs?category=backlog",
            "/counsellors?key=counsellortest",
        ):
            self.assertEqual(self.client.get(path).status_code, 200)
        self.assertIn(b"CS102", self.client.get("/backlogs?category=backlog").data)
        self.assertIn(b"Supplemental Student", self.client.get("/placement?track=HTR").data)
        self.assertNotIn(b"Supplemental Student", self.client.get("/students?q=1234567891").data)
        self.assertIn(b"Foundations", self.client.get("/courses?q=1234567890").data)
        self.assertIn(
            b"Artificial Intelligence",
            self.client.get("/specializations?q=1234567890").data,
        )
        self.assertEqual(self.client.get("/sharepoint").status_code, 302)
        local_data_page = self.client.get("/data-source")
        self.assertEqual(local_data_page.status_code, 200)
        self.assertIn(b"Local data source", local_data_page.data)
        self.assertEqual(self.client.get("/sharepoint/connect").status_code, 404)
        counsellor_response = self.client.get("/counsellors?q=Counsellor")
        self.assertEqual(counsellor_response.data.count(b"Counsellor Test"), 1)
        self.assertIn(b"2", counsellor_response.data)
        self.assertIn(b"123, 124", counsellor_response.data)
        roster_response = self.client.get(
            "/counsellors?key=counsellortest&roster_sort=reg_no&roster_direction=desc"
        )
        self.assertIn(b"Second Student", roster_response.data)
        self.assertIn(b"Test Student", roster_response.data)
        self.assertIn(b"1234567890", roster_response.data)
        for path in (
            "/students?mode=CRT&gender=Female&sort=cgpa&direction=desc",
            "/placement?track=HTE&q=Test&sort=cgpa&direction=desc",
            "/employment?mode=CRT&q=Test&sort=reg_no&direction=desc",
            "/backlogs?category=backlog&academic_year=2025-2026&status=F&sort=course&direction=desc",
            "/courses?q=1234567890&sort=CourseCode&direction=desc",
            "/specializations?q=1234567890&sort=Specialization&direction=desc",
        ):
            self.assertEqual(self.client.get(path).status_code, 200, path)
        courses_sorted = self.client.get(
            "/courses?q=1234567890&sort=CourseCode&direction=desc"
        ).data
        self.assertLess(courses_sorted.index(b"CS102"), courses_sorted.index(b"CS101"))
        with self.client.session_transaction() as session:
            token = session["csrf_token"]
        response = self.client.post("/logout", data={"csrf_token": token})
        self.assertEqual(response.status_code, 302)

    def test_left_expired_and_drop_out_students_are_hidden_across_pages(self):
        db = sqlite3.connect(self.database_path)
        try:
            db.executemany(
                "UPDATE students SET student_status = ? WHERE reg_no = ?",
                (
                    ("Left", "1234567890"),
                    ("Expired", "1234567892"),
                    ("Drop Out", "1234567891"),
                ),
            )
            for row_number, reg_no, name in (
                (1100, "1234567890", "Test Student"),
                (1101, "1234567892", "Second Student"),
                (1102, "1234567891", "Supplemental Student"),
            ):
                db.execute(
                    """INSERT INTO supplemental_records
                       (source, reg_no, row_number, data_json) VALUES (?, ?, ?, ?)""",
                    (
                        "courses",
                        reg_no,
                        row_number,
                        json.dumps({
                            "University ID": reg_no,
                            "Name": name,
                            "CourseCode": "C000",
                            "LTPS": "L",
                            "AcademicYear": "2026-2027",
                            "Semester": "Even Sem",
                            "Study Year": "3",
                        }),
                    ),
                )
            db.commit()
        finally:
            db.close()
        self._login()

        dashboard = self.client.get("/").data
        self.assertIn(b"<span>Total students</span><strong>0</strong>", dashboard)
        for excluded_status in (b"Dropout", b"Drop Out", b"Left", b"Expired"):
            self.assertNotIn(excluded_status, dashboard)

        hidden_views = (
            "/students",
            "/employment",
            "/honors",
            "/cluster-students",
            "/placement?track=HTR",
            "/courses",
            "/specializations",
            "/backlogs?category=backlog",
            "/counsellors?key=counsellortest",
            "/registration-3-2?reg_no=1234567890",
            "/registration-analysis?view=students",
            "/registration-deviations",
        )
        for path in hidden_views:
            response = self.client.get(path)
            self.assertEqual(response.status_code, 200, path)
            for name in (b"Test Student", b"Second Student", b"Supplemental Student"):
                self.assertNotIn(name, response.data, path)

        for reg_no in ("1234567890", "1234567891", "1234567892"):
            self.assertEqual(self.client.get(f"/students/{reg_no}").status_code, 404)
            self.assertEqual(
                self.client.get(f"/students/{reg_no}/edit").status_code, 404
            )

    def test_edit_student_requires_csrf_and_saves_changes(self):
        self._login()
        response = self.client.get("/students/1234567890/edit")
        self.assertEqual(response.status_code, 200)
        with self.client.session_transaction() as session:
            token = session["csrf_token"]
        response = self.client.post(
            "/students/1234567890/edit",
            data={"csrf_token": "invalid", "name": "Changed Name"},
        )
        self.assertEqual(response.status_code, 400)
        response = self.client.post(
            "/students/1234567890/edit",
            data={
                "csrf_token": token,
                "name": "Changed Name",
                "mode": "NON CRT",
                "gender": "Female",
                "cgpa": "9.50",
                "student_status": "Transferred",
                "status_reason": "Died",
            },
        )
        self.assertEqual(response.status_code, 302)
        db = sqlite3.connect(self.database_path)
        try:
            name, mode, cgpa, student_status, status_reason = db.execute(
                """SELECT name, mode, cgpa, student_status, status_reason
                   FROM students WHERE reg_no = '1234567890'"""
            ).fetchone()
        finally:
            db.close()
        self.assertEqual((name, mode, cgpa), ("Changed Name", "NON CRT", "9.50"))
        self.assertEqual((student_status, status_reason), ("Transferred", "Died"))
        db = sqlite3.connect(self.database_path)
        try:
            guardian = db.execute(
                "SELECT father_name FROM students WHERE reg_no = '1234567890'"
            ).fetchone()[0]
        finally:
            db.close()
        self.assertEqual(guardian, "Parent")
        import_workbook(self.workbook_path, self.database_path)
        db = sqlite3.connect(self.database_path)
        try:
            preserved = db.execute(
                """SELECT name, mode, cgpa, student_status, status_reason
                   FROM students WHERE reg_no = '1234567890'"""
            ).fetchone()
        finally:
            db.close()
        self.assertEqual(
            preserved,
            ("Changed Name", "NON CRT", "9.50", "Transferred", "Died"),
        )

    def test_local_courses_csv_extracts_records_by_university_id(self):
        csv_path = self.root / "courses.csv"
        csv_path.write_text(
            "University ID,Name,CourseCode\n1234567890,Test Student,CS103\n",
            encoding="utf-8-sig",
        )

        columns, records = extract_supplemental_csv_records(csv_path, "registered courses")

        self.assertEqual(columns, ["University ID", "Name", "CourseCode"])
        self.assertEqual(records[0]["reg_no"], "1234567890")
        self.assertEqual(records[0]["student_name"], "Test Student")


if __name__ == "__main__":
    unittest.main()
