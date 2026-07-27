"""
generate_source_data.py

Generates two simulated source datasets that stand in for:
  1. The internal identity system of record (One Identity Manager / Active
     Directory export) -> data/internal_system_users.csv
  2. The corporate HR database (Workday export)      -> data/hr_database.csv

The two datasets are deliberately seeded with realistic data-quality problems
so the reconciliation workbook has something real to catch:
  - Orphan accounts: still Active/Enabled in the internal system after the
    employee was Terminated in HR (classic offboarding lag / SoD risk).
  - Department drift: employee moved teams in HR but the internal system
    record was never updated (JML "Mover" sync failure).
  - A handful of accounts with no HR match at all (contractor/test accounts).

Run: python generate_source_data.py
"""
import csv
import random
from datetime import date, timedelta

random.seed(42)

DEPARTMENTS = [
    "Finance", "Human Resources", "IT Infrastructure", "Sales",
    "Customer Support", "Legal & Compliance", "Marketing",
    "Engineering", "Procurement", "Risk & Audit",
]

JOB_CODES = {
    "Finance": ["FIN-100", "FIN-200", "FIN-300"],
    "Human Resources": ["HR-100", "HR-200"],
    "IT Infrastructure": ["ITI-100", "ITI-200", "ITI-300"],
    "Sales": ["SLS-100", "SLS-200"],
    "Customer Support": ["CS-100", "CS-200"],
    "Legal & Compliance": ["LEG-100", "LEG-200"],
    "Marketing": ["MKT-100", "MKT-200"],
    "Engineering": ["ENG-100", "ENG-200", "ENG-300"],
    "Procurement": ["PRC-100"],
    "Risk & Audit": ["RSK-100", "RSK-200"],
}

FIRST_NAMES = [
    "Aarav", "Isha", "Kabir", "Meera", "Rohan", "Ananya", "Vivaan", "Diya",
    "Aditya", "Saanvi", "Arjun", "Kiara", "Reyansh", "Myra", "Vihaan", "Anika",
    "Sai", "Riya", "Krishna", "Ira", "Dev", "Navya", "Yash", "Aadhya",
    "Rahul", "Priya", "Nikhil", "Tanya", "Karan", "Shreya",
]
LAST_NAMES = [
    "Sharma", "Verma", "Iyer", "Nair", "Gupta", "Reddy", "Mehta", "Kapoor",
    "Chatterjee", "Bose", "Rao", "Menon", "Pillai", "Joshi", "Desai",
    "Agarwal", "Chowdhury", "Bhatt", "Malhotra", "Krishnan",
]

N_EMPLOYEES = 480          # rows in HR database
ORPHAN_RATE = 0.08         # % of terminated employees whose system account stays enabled
DRIFT_RATE = 0.10          # % of active employees with a stale department in the system
NO_HR_MATCH = 14           # system accounts with no HR record at all (contractors/test/service)

today = date(2026, 7, 27)


def random_name(used):
    while True:
        name = f"{random.choice(FIRST_NAMES)} {random.choice(LAST_NAMES)}"
        if name not in used:
            used.add(name)
            return name


def random_date(start, end):
    delta = (end - start).days
    return start + timedelta(days=random.randint(0, max(delta, 0)))


used_names = set()
hr_rows = []
system_rows = []

for i in range(1, N_EMPLOYEES + 1):
    emp_id = f"EMP{i:05d}"
    name = random_name(used_names)
    dept = random.choice(DEPARTMENTS)
    job_code = random.choice(JOB_CODES[dept])
    hire_date = random_date(date(2018, 1, 1), date(2026, 5, 1))

    # ~12% of the workforce has left the company
    is_terminated = random.random() < 0.12
    if is_terminated:
        term_date = random_date(hire_date + timedelta(days=90), today)
        employment_status = "Terminated"
    else:
        term_date = None
        employment_status = "Active"

    hr_rows.append({
        "EmployeeID": emp_id,
        "Full Name": name,
        "Department": dept,
        "Job Code": job_code,
        "Employment Status": employment_status,
        "Hire Date": hire_date.isoformat(),
        "Termination Date": term_date.isoformat() if term_date else "",
    })

    # --- Build the corresponding (or drifted / orphaned) system account ---
    system_dept = dept
    if employment_status == "Active" and random.random() < DRIFT_RATE:
        # Mover event: HR updated, system record never got the sync
        other_depts = [d for d in DEPARTMENTS if d != dept]
        system_dept = random.choice(other_depts)

    if employment_status == "Terminated":
        if random.random() < ORPHAN_RATE:
            account_status = "Active"          # <-- orphan account risk
            last_login = random_date(term_date, min(term_date + timedelta(days=30), today))
        else:
            account_status = "Disabled"
            last_login = term_date
    else:
        account_status = "Active"
        last_login = random_date(date(2026, 6, 1), today)

    system_rows.append({
        "UserID": emp_id,
        "Full Name": name,
        "Department": system_dept,
        "Job Code": job_code,
        "Account Status": account_status,
        "Source System": random.choice(["One Identity Manager", "Active Directory"]),
        "Last Login Date": last_login.isoformat(),
    })

# --- A few system accounts with no HR record at all ---
for j in range(1, NO_HR_MATCH + 1):
    fake_id = f"SVC{j:04d}"
    name = random_name(used_names)
    dept = random.choice(DEPARTMENTS)
    system_rows.append({
        "UserID": fake_id,
        "Full Name": name,
        "Department": dept,
        "Job Code": random.choice(JOB_CODES[dept]),
        "Account Status": "Active",
        "Source System": random.choice(["One Identity Manager", "Active Directory"]),
        "Last Login Date": random_date(date(2026, 6, 1), today).isoformat(),
    })

random.shuffle(system_rows)

with open("data/hr_database.csv", "w", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=list(hr_rows[0].keys()))
    writer.writeheader()
    writer.writerows(hr_rows)

with open("data/internal_system_users.csv", "w", newline="") as f:
    writer = csv.DictWriter(f, fieldnames=list(system_rows[0].keys()))
    writer.writeheader()
    writer.writerows(system_rows)

print(f"HR database rows:            {len(hr_rows)}")
print(f"Internal system account rows: {len(system_rows)}")
print("Written to data/hr_database.csv and data/internal_system_users.csv")
