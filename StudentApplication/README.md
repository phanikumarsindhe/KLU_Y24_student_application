# KL University CSIT Student Management

An admin-only Flask application for Y24 Computer Science and Information Technology student records. The portal imports its source data directly from local files; it does not connect to Microsoft Graph or access SharePoint.

## Requirements

- Python 3.10+
- Dependencies in `requirements.txt`
- The source files available on the server under `D:\Y24` (or another configured directory)

## Setup

From this directory, create and activate a virtual environment, then install dependencies:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

The local source directory and filenames are set in the ignored `config.json` file:

```json
{
  "DATA_DIRECTORY": "D:\\Y24",
  "MASTER_WORKBOOK": "Y24 STUDNETS MASTER DATA.xlsx",
  "REGISTERED_COURSES_CSV": "StudentRegisteredCoursesList_1797221862.csv.xlsx",
  "SPECIALIZATIONS_WORKBOOK": "Y24 3-1 Courses Specialization courses.xlsx",
  "THREE_TWO_COURSES_WORKBOOK": "Y24_3_1_Evensem_subjects.xlsx",
  "CLUSTER_DATA_WORKBOOK": "Y24 3-1 Courses Cluster wise Data.xlsx",
  "PHYSICS_COMPLETED_WORKBOOK": "physics_y24_completed.xlsx"
}
```

Change these paths if the files move or their names change. Equivalent environment overrides are `STUDENT_DATA_DIR`, `STUDENT_MASTER_WORKBOOK`, `STUDENT_COURSES_CSV`, `STUDENT_SPECIALIZATIONS_WORKBOOK`, `STUDENT_THREE_TWO_COURSES_WORKBOOK`, `STUDENT_CLUSTER_DATA_WORKBOOK`, and `STUDENT_PHYSICS_COMPLETED_WORKBOOK`.

Create an administrator account. The password is prompted securely and must be at least 12 characters:

```powershell
python app.py create-admin --username admin
```

Set a long random Flask session secret and start the local server:

```powershell
$env:SECRET_KEY = (py -c "import secrets; print(secrets.token_urlsafe(48))")
python app.py run
```

Open <http://localhost:5000>, sign in, and choose **Local data**. **Sync local files** imports the master workbook, registered-courses export (CSV or Excel workbook), specializations workbook, 3-2 course catalog, cluster-wise student workbook, and Physics completion roster from the configured directory. The master workbook's “CRT & NON CRT LIST” sheet supplies CRT classifications; students in the master roster without a CRT entry are classified as Non-CRT. The specialization workbook's first sheet is indexed by registration number; the courses export is indexed by University ID. Source files are read-only and are not modified by the portal.

The database is stored at `instance\students.sqlite3`. A sync refreshes source records while preserving administrator-edited student fields as portal-side overrides. The database and `config.json` are excluded from source control. The server process must have read access to the configured data directory. Student and family contact details are confidential; deploy behind HTTPS and set `COOKIE_SECURE=true` when serving beyond localhost.

## Included views

- Student directory with name/registration-number search and complete profiles
- Left, Expired, and Drop Out students are excluded from roster pages, student profiles, and related counts and reports
- Honors student list and Honors indicator on student profiles
- HTE, HTR and HTI categories
- CRT and Non-CRT student list based on the master workbook's classification sheet and roster, including student cluster
- Backlog and detained-course records
- Counsellors and assigned student rosters
- Registered courses and specialization rows searchable by roll number
- 3-2 registration course lists by student, specialization, or counsellor roster, with a registered/not-registered student directory and status icons based on 2026-2027 Even Sem Year 3 registrations, common C0/C3/C5 courses, specialization-matched C1/C2 courses, HTI HIC courses, Honors courses, and a printable counsellor report
- 3-2 registration analysis for wrong specialization selections, cluster section availability, mismatched L/T/P/S component sections, required courses missing from the registration export, required-versus-registered credits/course hours, and counsellor-wise registered/pending counts; HTE, HTR, and HTI students are excluded
- 3-2 registration deviations report with required/registered CR and CH totals, actionable remarks, and a searchable CSV download
- Cluster-wise student lists searchable by roll number and cluster, with per-student course, component, and section details; a student's PE1 row resolves one cluster, shown on the profile and used to select 3-2 course sections
- Admin-editable student profiles whose overrides persist across local data refreshes
- Profile details with counsellor, placement and pending-list membership, and backlog/detention entries

The existing `import-data <local-workbook>` CLI command remains available for importing a master workbook manually. The local-data page performs the normal refresh from all configured sources, including the Engineering Physics completion roster used by registration analysis.

The master workbook contains 286 complete student records. The placement sheet includes additional students imported as searchable partial profiles; these are not included in the CRT/Non-CRT list, which uses the master roster only.
