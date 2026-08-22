"""
HR / Employee API — Python replacement for Spring Boot hr-api
Port: 8082
Excel: hr_data.xlsx (Employee Data)
Columns: ID, Employee Name, Email, Department, Designation,
         Salary (INR), Leave Balance, Join Date, Manager, Status
"""
import os
import pandas as pd
from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware
from typing import Optional

app = FastAPI(title="HR/Employee API", version="1.0.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"],
                   allow_methods=["*"], allow_headers=["*"])

EXCEL = os.path.join(os.path.dirname(__file__), "hr_data.xlsx")


def load_data():
    df = pd.read_excel(EXCEL, sheet_name="Employee Data", dtype=str)
    df.fillna("", inplace=True)
    return df.to_dict(orient="records")


# ── Health ────────────────────────────────────────────────────────────────
@app.get("/actuator/health")
def health():
    return {"status": "UP"}


# ── Data endpoints ────────────────────────────────────────────────────────
@app.get("/api/employees")
def get_all():
    return load_data()


@app.get("/api/employees/count")
def count():
    return {"count": len(load_data())}


@app.get("/api/employees/search")
def search(q: str = Query(...)):
    q_lower = q.lower()
    return [r for r in load_data()
            if any(q_lower in str(v).lower() for v in r.values())]


@app.get("/api/employees/filter")
def filter_employees(
    department: Optional[str] = Query(None),
    status:     Optional[str] = Query(None),
):
    data = load_data()
    if department:
        data = [r for r in data
                if r.get("Department", "").lower() == department.lower()]
    if status:
        data = [r for r in data
                if r.get("Status", "").lower() == status.lower()]
    return data


@app.get("/api/employees/{employee_id}")
def get_by_id(employee_id: str):
    for r in load_data():
        if r.get("ID", "") == str(employee_id):
            return r
    return {"error": f"Employee ID {employee_id} not found"}
