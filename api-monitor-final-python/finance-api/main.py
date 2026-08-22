"""
Finance API — Python replacement for Spring Boot finance-api
Port: 8083
Excel: finance_data.xlsx (Finance Data)
Columns: ID, Invoice No, Client Name, Amount (INR), Category,
         Department, Due Date, Payment Date, Status, Approved By, Notes
"""
import os
import pandas as pd
from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware
from typing import Optional

app = FastAPI(title="Finance API", version="1.0.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"],
                   allow_methods=["*"], allow_headers=["*"])

EXCEL = os.path.join(os.path.dirname(__file__), "finance_data.xlsx")


def load_data():
    df = pd.read_excel(EXCEL, sheet_name="Finance Data", dtype=str)
    df.fillna("", inplace=True)
    return df.to_dict(orient="records")


# ── Health ────────────────────────────────────────────────────────────────
@app.get("/actuator/health")
def health():
    return {"status": "UP"}


# ── Data endpoints ────────────────────────────────────────────────────────
@app.get("/api/finance")
def get_all():
    return load_data()


@app.get("/api/finance/count")
def count():
    return {"count": len(load_data())}


@app.get("/api/finance/search")
def search(q: str = Query(...)):
    q_lower = q.lower()
    return [r for r in load_data()
            if any(q_lower in str(v).lower() for v in r.values())]


@app.get("/api/finance/filter")
def filter_finance(
    status:     Optional[str] = Query(None),
    category:   Optional[str] = Query(None),
    department: Optional[str] = Query(None),
):
    data = load_data()
    if status:
        data = [r for r in data
                if r.get("Status", "").lower() == status.lower()]
    if category:
        data = [r for r in data
                if r.get("Category", "").lower() == category.lower()]
    if department:
        data = [r for r in data
                if r.get("Department", "").lower() == department.lower()]
    return data


@app.get("/api/finance/{record_id}")
def get_by_id(record_id: str):
    for r in load_data():
        if r.get("ID", "") == str(record_id):
            return r
    return {"error": f"Finance record ID {record_id} not found"}
