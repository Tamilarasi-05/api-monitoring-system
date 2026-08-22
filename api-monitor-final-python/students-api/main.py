"""
Students API — Python replacement for Spring Boot students-api
Port: 8081
Excel: student_data.xlsx (Sheet1)
Columns: College Name, Course, Fees
"""
import os
import pandas as pd
from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware

app = FastAPI(title="Students API", version="1.0.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"],
                   allow_methods=["*"], allow_headers=["*"])

EXCEL = os.path.join(os.path.dirname(__file__), "student_data.xlsx")


def load_data():
    df = pd.read_excel(EXCEL, sheet_name="Sheet1", dtype=str)
    df.fillna("", inplace=True)
    return df.to_dict(orient="records")


# ── Health (matches Spring Boot Actuator) ─────────────────────────────────
@app.get("/actuator/health")
def health():
    return {"status": "UP"}


# ── Data endpoints ────────────────────────────────────────────────────────
@app.get("/api/students")
def get_all():
    return load_data()


@app.get("/api/students/count")
def count():
    return {"count": len(load_data())}


@app.get("/api/students/search")
def search(q: str = Query(...)):
    q_lower = q.lower()
    return [r for r in load_data()
            if any(q_lower in str(v).lower() for v in r.values())]


@app.get("/api/students/{index}")
def get_by_index(index: int):
    data = load_data()
    if index < 0 or index >= len(data):
        return {"error": f"No student at index {index}", "total": len(data)}
    return data[index]
