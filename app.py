from flask import Flask, request, render_template, send_file
from datetime import datetime
from openpyxl import Workbook
from io import BytesIO
import psycopg2
from psycopg2 import OperationalError
from psycopg2.pool import SimpleConnectionPool
from concurrent.futures import ThreadPoolExecutor
from dotenv import load_dotenv
import os
from dotenv import load_dotenv
load_dotenv()  # loads the .env file

PROJECTS = [
    {
        "name": "MVVNL",
        "project_ids": [19],
        "host": os.getenv("MVVNL_HOST"),
        "db": os.getenv("MVVNL_DB"),
        "user": os.getenv("MVVNL_USER"),
        "password": os.getenv("MVVNL_PASSWORD")
    },
    {
        "name": "MGVCL",
        "project_ids": [9],
        "host": os.getenv("MGVCL_HOST"),
        "db": os.getenv("MGVCL_DB"),
        "user": os.getenv("MGVCL_USER"),
        "password": os.getenv("MGVCL_PASSWORD")
    },
    {
        "name": "DGVCL",
        "project_ids": [13],
        "host": os.getenv("DGVCL_HOST"),
        "db": os.getenv("DGVCL_DB"),
        "user": os.getenv("DGVCL_USER"),
        "password": os.getenv("DGVCL_PASSWORD")
    },
    {
        "name": "APDCL P7",
        "project_ids": [15],
        "host": os.getenv("APDCL_HOST"),
        "db": os.getenv("APDCL_DB"),
        "user": os.getenv("APDCL_USER"),
        "password": os.getenv("APDCL_PASSWORD")
    }
]
app = Flask(__name__)
DB_PORT = 5432
WEB_LIMIT = 5000  # limit rows for web display



# ---------------- SQL QUERIES ----------------
BASE_QUERY = """
WITH base AS (
    SELECT a.projectid, a.responselogid, a.serveyorid, b.description
    FROM tblresponselogs a
    JOIN tblactivitynew b ON a.activityid=b.activityid
    WHERE a.responsestatusid >=0
      AND a.serveyorid IS NOT NULL
      AND to_date(a.surveydate,'DD/MM/YYYY') BETWEEN to_date(%s,'YYYY-MM-DD') AND to_date(%s,'YYYY-MM-DD')
      AND a.projectid = ANY(%s)
),
activity_counts AS (
    SELECT projectid, description AS status, COUNT(*) AS total_count
    FROM base
    WHERE (description <> 'CMI' OR projectid = 8)
    GROUP BY projectid, description
),
manpower AS (
    SELECT projectid, 'Total Manpower' AS status, COUNT(DISTINCT serveyorid) AS total_count
    FROM base
    GROUP BY projectid
),
downloads AS (
    SELECT %s::int AS projectid, 'Download' AS status, SUM(cnt) AS total_count
    FROM (
        SELECT COUNT(DISTINCT REPLACE(userid::text,'-','')::int) AS cnt
        FROM tblpreparedsqllitefiles
        WHERE downloaded = 1 AND downloadedtimestamp::date = CURRENT_DATE
        UNION ALL
        SELECT COUNT(DISTINCT userid) AS cnt
        FROM tblpreparedsqllitefiles
        WHERE unique_id LIKE '%%merged%%' AND userid <>0
    ) t
)
SELECT * FROM activity_counts
UNION ALL
SELECT * FROM manpower
UNION ALL
SELECT * FROM downloads
ORDER BY projectid, status;
"""
PVVNL_QUERY = """
WITH cmi_mi AS (
    SELECT COUNT(*) AS count_val, 'CMI through MI' AS status
    FROM tblresponselogs
    WHERE activityid=72
      AND to_date(surveydate,'DD/MM/YYYY') BETWEEN to_date(%s,'YYYY-MM-DD') AND to_date(%s,'YYYY-MM-DD')
      AND uniqueid ILIKE 'misurvey%%'
      AND responsestatusid >=0
      AND projectid=8
),
cmi_ci AS (
    SELECT COUNT(*) AS count_val, 'CMI through CI' AS status
    FROM tblresponselogs
    WHERE activityid=71
      AND to_date(surveydate,'DD/MM/YYYY') BETWEEN to_date(%s,'YYYY-MM-DD') AND to_date(%s,'YYYY-MM-DD')
      AND uniqueid ILIKE 'cisurvey%%'
      AND responsestatusid >=0
      AND projectid=8
),
only_ci AS (
    SELECT COUNT(*) AS count_val, 'Only CI' AS status
    FROM tblresponselogs
    WHERE activityid=71
      AND to_date(surveydate,'DD/MM/YYYY') BETWEEN to_date(%s,'YYYY-MM-DD') AND to_date(%s,'YYYY-MM-DD')
      AND uniqueid NOT ILIKE 'cisurvey%%'
      AND responsestatusid >=0
      AND projectid=8
)
SELECT * FROM cmi_mi
UNION ALL
SELECT * FROM cmi_ci
UNION ALL
SELECT * FROM only_ci;
"""

# ---------------- CONNECTION POOLS ----------------
POOLS = {}

def get_pool(p):
    key = p["name"]
    if key in POOLS:
        return POOLS[key]
    try:
        POOLS[key] = SimpleConnectionPool(
            1, 3,
            host=p["host"], port=DB_PORT,
            dbname=p["db"], user=p["user"], password=p["password"],
            connect_timeout=3
        )
        return POOLS[key]
    except OperationalError as e:
        print(f"DB Connection Failed for {key}: {e}")
        POOLS[key] = None
        return None

# ---------------- FETCH PROJECT ----------------
def fetch_project(p, from_date, to_date):
    pool = get_pool(p)
    if pool is None:
        return [[p["name"], None, "DB Connection Failed", None]]
    rows = []
    conn = None
    try:
        conn = pool.getconn()
        with conn.cursor() as cur:
            if p["name"] == "PVVNL":
                cur.execute(BASE_QUERY, (from_date, to_date, p["project_ids"], p["project_ids"][0]))
                for r in cur.fetchall():
                    rows.append([p["name"], r[0], r[1], r[2]])
                cur.execute(PVVNL_QUERY, (from_date, to_date, from_date, to_date, from_date, to_date))
                for r in cur.fetchall():
                    rows.append([p["name"], 8, r[1], r[0]])
            else:
                cur.execute(BASE_QUERY, (from_date, to_date, p["project_ids"], p["project_ids"][0]))
                for r in cur.fetchall():
                    rows.append([p["name"], r[0], r[1], r[2]])
    except Exception as e:
        rows.append([p["name"], None, f"Error: {str(e)}", None])
    finally:
        if conn:
            pool.putconn(conn)
    return rows

# ---------------- FETCH DATA ----------------
def fetch_data(from_date, to_date, selected_project="all"):
    data = []

    if selected_project != "all":
        selected_projects = [p for p in PROJECTS if p["name"] == selected_project]
        if not selected_projects:
            # fallback to all projects if selection invalid
            selected_projects = PROJECTS
    else:
        selected_projects = PROJECTS

    if not selected_projects:
        return []  # safety fallback

    with ThreadPoolExecutor(max_workers=len(selected_projects)) as executor:
        futures = [
            executor.submit(fetch_project, p, from_date, to_date)
            for p in selected_projects
        ]
        for f in futures:
            data.extend(f.result())

    return data

# ---------------- HOME ----------------
@app.route("/")
def index():
    now = datetime.now()
    default_from = now.strftime("%Y-%m-%d")
    default_to = now.strftime("%Y-%m-%d")

    from_date = request.args.get("from_date") or default_from
    to_date = request.args.get("to_date") or default_to
    selected_project = request.args.get("project", "all")

    data = fetch_data(from_date, to_date, selected_project)

    results = []
    for p in PROJECTS:
        if selected_project == "all" or selected_project == p["name"]:
            results.append({
                "project": p["name"],
                "rows": [r for r in data if r[0] == p["name"]]
            })

    return render_template(
        "report.html",
        from_date=from_date,
        to_date=to_date,
        selected_project=selected_project,
        projects=[p["name"] for p in PROJECTS],
        results=results,
        current_timestamp=datetime.now().strftime("%d-%m-%Y %H:%M:%S")
    )

# ---------------- EXPORT ----------------
@app.route("/export")
def export_excel():
    now = datetime.now()
    default_from = now.strftime("%Y-%m-%d")
    default_to = now.strftime("%Y-%m-%d")

    from_date = request.args.get("from_date") or default_from
    to_date = request.args.get("to_date") or default_to
    selected_project = request.args.get("project", "all")

    data = fetch_data(from_date, to_date, selected_project)

    wb = Workbook()
    ws = wb.active
    ws.title = "Project Report"
    ws.append(["Project", "Project ID", "Activity", "Total Count"])
    for row in data:
        ws.append(row)

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="project_report.xlsx"
    )

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
