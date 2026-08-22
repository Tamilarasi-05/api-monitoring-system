# API MONITOR — Full Python Setup (No Java / No Maven)

## Prerequisites
- Python 3.11+  
- pip

---

## STEP 1 — Install packages (run once)

```powershell
pip install --trusted-host pypi.org --trusted-host pypi.python.org --trusted-host files.pythonhosted.org fastapi uvicorn pandas openpyxl httpx python-multipart aiofiles pydantic python-dotenv anthropic openai tiktoken
```

---

## STEP 2 — Add your Claude API key

Open `backend/.env` and set:
```
ANTHROPIC_API_KEY=your_claude_api_key_here
TOKEN_CAP=8000
```

---

## STEP 3 — Open 4 PowerShell terminals and run one command in each

### Terminal 1 — Students API (port 8081)
```powershell
cd students-api
python -m uvicorn main:app --port 8081
```

### Terminal 2 — HR API (port 8082)
```powershell
cd hr-api
python -m uvicorn main:app --port 8082
```

### Terminal 3 — Finance API (port 8083)
```powershell
cd finance-api
python -m uvicorn main:app --port 8083
```

### Terminal 4 — Main backend (port 8000)
```powershell
cd backend
python -m uvicorn main:app --reload --port 8000
```

---

## STEP 4 — Open the frontend

Double-click `frontend/index.html` in browser.

---

## STEP 5 — Upload Excel + Login

Upload from `backend/data/`:
- student_data.xlsx
- hr_data.xlsx  
- finance_data.xlsx

Login: `admin@cognizant.com` / `admin123`

---

## Test it works

Open these in your browser:
```
http://localhost:8081/api/students
http://localhost:8082/api/employees
http://localhost:8083/api/finance
http://localhost:8081/actuator/health
http://localhost:8000/health
```

All should return JSON data.

---

## Test shutdown detection

1. Stop one terminal (Ctrl+C)
2. Click Run Health Check in Dashboard
3. That API shows DOWN in red
