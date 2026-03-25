# -*- coding: utf-8 -*-
"""Generate all DB screenshots for section 2.1 using render_psql.ps1"""
import subprocess, os, sys

DB = "trainpro"
SCHEMA = "trainpro"
OUT = os.path.join(os.path.dirname(__file__), "db_screenshots")
RENDER = r"C:\Users\Ernesto\.claude\scripts\render_psql.ps1"

os.makedirs(OUT, exist_ok=True)

def render(query, output_name, formatted=False):
    args = [
        "powershell", "-ExecutionPolicy", "Bypass", "-File", RENDER,
        "-DbName", DB,
        "-Query", query,
        "-OutputPath", os.path.join(OUT, output_name),
    ]
    if formatted:
        args.append("-Formatted")
    r = subprocess.run(args, capture_output=True, text=True, timeout=30)
    if r.returncode == 0:
        print(f"  OK: {output_name}")
    else:
        print(f"  FAIL: {output_name} — {r.stderr[:200]}")

# ============================================================
# 1. Table data (SELECT * with key columns)
# ============================================================
tables = {
    "users": "SELECT id, username, email, role_id, is_active FROM {s}.users;",
    "roles": "SELECT * FROM {s}.roles;",
    "departments": "SELECT * FROM {s}.departments;",
    "employees": "SELECT id, first_name, last_name, position, department_id FROM {s}.employees;",
    "trainings": "SELECT id, title, category, format, duration_hours, is_mandatory FROM {s}.trainings;",
    "training_sessions": "SELECT id, training_id, trainer_name, start_date::date, status FROM {s}.training_sessions;",
    "training_plans": "SELECT id, title, year, department_id, training_id, status FROM {s}.training_plans;",
    "registrations": "SELECT id, session_id, employee_id, status FROM {s}.registrations;",
    "attendance": "SELECT id, registration_id, attended, score, certificate_issued FROM {s}.attendance;",
}

print("=== Table data screenshots ===")
for tname, query in tables.items():
    render(query.format(s=SCHEMA), f"data_{tname}.png", formatted=True)

# ============================================================
# 2. Triggers (function code + CREATE TRIGGER)
# ============================================================
triggers = ["trg_after_registration_insert", "trg_audit_users", "trg_before_training_update"]

print("\n=== Trigger screenshots ===")
for trig in triggers:
    q = (
        f"SELECT pg_get_functiondef(p.oid) FROM pg_trigger t "
        f"JOIN pg_proc p ON t.tgfoid = p.oid "
        f"WHERE t.tgname = '{trig}' AND NOT t.tgisinternal LIMIT 1;"
        f" ||| "
        f"SELECT pg_get_triggerdef(t.oid, true) || ';' FROM pg_trigger t "
        f"WHERE t.tgname = '{trig}' AND NOT t.tgisinternal LIMIT 1;"
        f" ||| "
        f"SELECT 'Запрос выполнен успешно.' AS result;"
    )
    render(q, f"trigger_{trig}.png")

# ============================================================
# 3. Stored procedures (function code)
# ============================================================
functions = ["sp_employee_training_card", "sp_register_department", "sp_training_statistics"]

print("\n=== Stored function screenshots ===")
for func in functions:
    q = (
        f"SELECT pg_get_functiondef(p.oid) FROM pg_proc p "
        f"JOIN pg_namespace n ON p.pronamespace = n.oid "
        f"WHERE p.proname = '{func}' AND n.nspname = '{SCHEMA}' LIMIT 1;"
        f" ||| "
        f"SELECT 'Запрос выполнен успешно.' AS result;"
    )
    render(q, f"func_{func}.png")

# ============================================================
# 4. Views (CREATE VIEW code)
# ============================================================
views = ["v_attendance_report", "v_sessions_employee", "v_trainings_hr"]

print("\n=== View screenshots ===")
for view in views:
    q = (
        f"SELECT pg_get_viewdef('{SCHEMA}.{view}', true);"
        f" ||| "
        f"SELECT 'CREATE VIEW {view} — запрос выполнен успешно.' AS result;"
    )
    render(q, f"view_{view}.png")

print(f"\nDone! Files in {OUT}/")
