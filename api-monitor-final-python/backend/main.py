from dotenv import load_dotenv
load_dotenv()

"""
API MONITOR — Python FastAPI backend (port 8000).

Calls 3 independent Spring Boot APIs (Students 8081, HR 8082, Finance 8083),
aggregates their health + data, and powers an AI prompt / report interface
with token capping.

AI provider order (per request, falls through on failure / missing key):
    1. OpenAI GPT-4o Mini      (OPENAI_API_KEY)      — when model == gpt-4o-mini
    2. Anthropic Claude Haiku  (ANTHROPIC_API_KEY)   — when model == claude-haiku
    3. Smart local fallback    — answers from the live API data, no key needed

Token capping uses tiktoken for GPT and a chars/4 estimate for Claude.
"""

import os
import time
from datetime import datetime
from typing import Optional

import httpx
import pandas as pd
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

# ── Optional AI SDKs (app still runs if these aren't installed) ──────────────
try:
    from openai import OpenAI
    _OPENAI_SDK = True
except Exception:
    _OPENAI_SDK = False

try:
    import anthropic
    _ANTHROPIC_SDK = True
except Exception:
    _ANTHROPIC_SDK = False

try:
    import tiktoken
    _TIKTOKEN = True
except Exception:
    _TIKTOKEN = False


# ── Config ───────────────────────────────────────────────────────────────────
SPRING_APIS = {
    "students": {"name": "Students API",    "base": "http://localhost:8081", "data": "/api/students",  "health": "/actuator/health"},
    "hr":       {"name": "HR/Employee API", "base": "http://localhost:8082", "data": "/api/employees", "health": "/actuator/health"},
    "finance":  {"name": "Finance API",     "base": "http://localhost:8083", "data": "/api/finance",   "health": "/actuator/health"},
}

TOKEN_CAP        = int(os.getenv("TOKEN_CAP", "8000"))
OPENAI_API_KEY   = os.getenv("OPENAI_API_KEY", "").strip()
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "").strip()
OPENAI_MODEL     = os.getenv("OPENAI_MODEL", "gpt-4o-mini")
ANTHROPIC_MODEL  = os.getenv("ANTHROPIC_MODEL", "claude-haiku-4-5-20251001")

DATA_DIR     = os.path.join(os.path.dirname(__file__), "data")
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
os.makedirs(DATA_DIR, exist_ok=True)

# Python API folders — upload also saves here so the API picks it up immediately
PYTHON_API_DIRS = {
    "students": os.path.join(PROJECT_ROOT, "students-api"),
    "hr":       os.path.join(PROJECT_ROOT, "hr-api"),
    "finance":  os.path.join(PROJECT_ROOT, "finance-api"),
}
# Keep old name as alias so rest of code doesn't break
SPRING_DATA_DIRS = PYTHON_API_DIRS

DOMAIN_FILE = {"students": "student_data.xlsx", "hr": "hr_data.xlsx", "finance": "finance_data.xlsx"}

# In-memory session token counter (single session for the prototype).
SESSION = {"prompt_tokens": 0, "response_tokens": 0, "total": 0}

SYSTEM_PROMPT = (
    "You are API Monitor, an assistant for Cognizant's enterprise API platform. "
    "You are given the LIVE health status and data of 3 Spring Boot APIs "
    "(Students, HR/Employee, Finance). Answer questions about API health and the "
    "underlying data clearly and concisely. If an API is Down, say so and name it. "
    "Use markdown tables when listing records. Base every answer strictly on the "
    "provided context."
)


# ── App ────────────────────────────────────────────────────────────────────
app = FastAPI(title="API Monitor", version="2.0.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class AskRequest(BaseModel):
    question: str
    model: str = "gpt-4o-mini"          # gpt-4o-mini | claude-haiku


class ReportRequest(BaseModel):
    report_type: str = "daily"          # daily | weekly | monthly
    model: str = "gpt-4o-mini"


# ── Token counting ────────────────────────────────────────────────────────
def count_tokens(text: str, model: str) -> int:
    if not text:
        return 0
    if model.startswith("gpt") and _TIKTOKEN:
        try:
            try:
                enc = tiktoken.encoding_for_model("gpt-4o-mini")
            except Exception:
                enc = tiktoken.get_encoding("cl100k_base")
            return len(enc.encode(text))
        except Exception:
            pass
    # Claude (or tiktoken unavailable): ~4 chars per token estimate
    return max(1, len(text) // 4)


# ── Excel reading ─────────────────────────────────────────────────────────────
SHEET_NAMES = {"students": "Sheet1", "hr": "Employee Data", "finance": "Finance Data"}

def _read_excel(domain: str) -> list:
    fname = DOMAIN_FILE[domain]
    path  = os.path.join(DATA_DIR, fname)
    if not os.path.exists(path):
        return []
    try:
        xl    = pd.ExcelFile(path)
        want  = SHEET_NAMES[domain]
        sheet = want if want in xl.sheet_names else xl.sheet_names[0]
        df    = pd.read_excel(path, sheet_name=sheet, dtype=str)
        df.fillna("", inplace=True)
        return df.to_dict(orient="records")
    except Exception as e:
        print(f"[WARN] Could not read {fname}: {e}")
        return []


# ── Spring Boot health calls ───────────────────────────────────────────────────
async def fetch_health(client: httpx.AsyncClient, cfg: dict) -> dict:
    url = cfg["base"] + cfg["health"]
    public_url = cfg["base"].replace("http://", "") + cfg["health"]
    start = time.perf_counter()
    try:
        resp = await client.get(url, timeout=5.0)
        elapsed_ms = int((time.perf_counter() - start) * 1000)
        body = resp.text or ""
        if resp.status_code == 200 and "UP" in body.upper():
            status = "Degraded" if elapsed_ms > 500 else "Healthy"
            return {"status": status, "url": public_url, "response_ms": elapsed_ms, "http_code": 200}
        return {"status": "Down", "url": public_url, "response_ms": 0,
                "http_code": resp.status_code, "error": f"HTTP {resp.status_code}"}
    except (httpx.ConnectError, httpx.ConnectTimeout):
        return {"status": "Down", "url": public_url, "response_ms": 0, "http_code": 0,
                "error": "Connection refused"}
    except httpx.TimeoutException:
        return {"status": "Down", "url": public_url, "response_ms": 0, "http_code": 0,
                "error": "Timeout"}
    except Exception as e:
        return {"status": "Down", "url": public_url, "response_ms": 0, "http_code": 0,
                "error": str(e)}


async def fetch_data(client: httpx.AsyncClient, cfg: dict) -> list:
    url = cfg["base"] + cfg["data"]
    try:
        resp = await client.get(url, timeout=5.0)
        if resp.status_code == 200:
            data = resp.json()
            return data if isinstance(data, list) else []
    except Exception:
        pass
    return []


async def gather_health() -> dict:
    async with httpx.AsyncClient() as client:
        results = {}
        for key, cfg in SPRING_APIS.items():
            results[cfg["name"]] = await fetch_health(client, cfg)

    statuses = [r["status"] for r in results.values()]
    total = len(statuses)
    down = sum(1 for s in statuses if s == "Down")
    up = total - down
    availability = round((up / total) * 100, 1) if total else 0.0

    if down == total:
        overall = "Down"
    elif down > 0 or "Degraded" in statuses:
        overall = "Degraded" if down == 0 else "Down"
    else:
        overall = "Healthy"
    if down == 0 and "Degraded" in statuses:
        overall = "Degraded"

    return {
        "overall": overall,
        "availability_pct": availability,
        "total": total,
        "up": up,
        "down": down,
        "apis": results,
    }


async def gather_data() -> dict:
    """Read data from local Excel files (backend/data/) — single source of truth."""
    return {
        "students": _read_excel("students"),
        "hr":       _read_excel("hr"),
        "finance":  _read_excel("finance"),
    }


# ── Context building ─────────────────────────────────────────────────────────
def build_context(data: dict, health: dict) -> str:
    lines = ["=== LIVE API HEALTH ==="]
    for name, h in health["apis"].items():
        extra = f" ({h['error']})" if h.get("error") else f" ({h['response_ms']}ms)"
        lines.append(f"- {name}: {h['status']}{extra}")
    lines.append(f"System availability: {health['availability_pct']}% "
                 f"({health['up']}/{health['total']} up)")

    domain_titles = {"students": "STUDENTS (colleges)", "hr": "EMPLOYEES", "finance": "FINANCE INVOICES"}
    for key, title in domain_titles.items():
        rows = data.get(key, [])
        lines.append(f"\n=== {title} ({len(rows)} records) ===")
        if not rows:
            lines.append("(no data — API may be Down)")
            continue
        for row in rows:
            lines.append(" | ".join(f"{k}: {v}" for k, v in row.items() if str(v) != ""))
    return "\n".join(lines)


# ── AI providers ─────────────────────────────────────────────────────────────
def call_openai(system: str, user: str, max_tokens: int) -> tuple[str, int]:
    client = OpenAI(api_key=OPENAI_API_KEY, timeout=25.0)
    resp = client.chat.completions.create(
        model=OPENAI_MODEL,
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
        max_tokens=max_tokens,
        temperature=0.3,
    )
    text = resp.choices[0].message.content or ""
    used = resp.usage.completion_tokens if resp.usage else count_tokens(text, "gpt")
    return text, used


def call_anthropic(system: str, user: str, max_tokens: int) -> tuple[str, int]:
    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY, timeout=25.0)
    resp = client.messages.create(
        model=ANTHROPIC_MODEL,
        system=system,
        messages=[{"role": "user", "content": user}],
        max_tokens=max_tokens,
    )
    text = "".join(block.text for block in resp.content if getattr(block, "type", "") == "text")
    used = resp.usage.output_tokens if getattr(resp, "usage", None) else count_tokens(text, "claude")
    return text, used


import asyncio
from concurrent.futures import ThreadPoolExecutor
_executor = ThreadPoolExecutor(max_workers=4)

async def try_remote(model_key: str, system: str, user: str, max_tokens: int) -> Optional[tuple[str, int]]:
    """Run AI call in thread pool with 30s timeout. Returns (text, tokens) or None to fall back."""
    def _call():
        # Re-read globals each call so runtime /config updates are picked up
        key_anthropic = ANTHROPIC_API_KEY
        key_openai = OPENAI_API_KEY
        anthropic_ok = bool(key_anthropic and not key_anthropic.startswith("your_") and _ANTHROPIC_SDK)
        openai_ok = bool(key_openai and not key_openai.startswith("your_") and _OPENAI_SDK)
        # Try the requested provider first, then automatically fall back to
        # whichever provider actually has a usable key — so a request for
        # gpt-4o-mini still gets a real answer from Claude if only the
        # Anthropic key is configured (and vice-versa).
        order = (["claude-haiku", "gpt-4o-mini"] if model_key == "claude-haiku"
                 else ["gpt-4o-mini", "claude-haiku"])
        for provider in order:
            try:
                if provider == "claude-haiku" and anthropic_ok:
                    text, used = call_anthropic(system, user, max_tokens)
                    return text, used, ANTHROPIC_MODEL
                if provider == "gpt-4o-mini" and openai_ok:
                    text, used = call_openai(system, user, max_tokens)
                    return text, used, OPENAI_MODEL
            except Exception as e:
                print(f"[WARNING] {provider} call failed: {e} — trying next provider")
        return None
    try:
        loop = asyncio.get_running_loop()
        result = await asyncio.wait_for(
            loop.run_in_executor(_executor, _call),
            timeout=30.0
        )
        return result
    except asyncio.TimeoutError:
        print(f"[WARNING] Remote AI ({model_key}) timed out after 30s — using local fallback")
    except Exception as e:
        print(f"[WARNING] Remote AI ({model_key}) failed: {e}")
    return None


# ── Smart local fallback ──────────────────────────────────────────────────────
def _md_table(rows: list, cols: list, limit: int = 25) -> str:
    if not rows:
        return "_No matching records._"
    head = "| " + " | ".join(cols) + " |"
    sep = "| " + " | ".join("---" for _ in cols) + " |"
    body = []
    for r in rows[:limit]:
        body.append("| " + " | ".join(str(r.get(c, "")).replace("|", "\\|") or "—" for c in cols) + " |")
    out = "\n".join([head, sep, *body])
    if len(rows) > limit:
        out += f"\n\n_Showing {limit} of {len(rows)} records._"
    return out


def _num(v) -> float:
    try:
        return float(str(v).replace(",", "").replace("₹", "").strip())
    except Exception:
        return 0.0


def local_answer(question: str, data: dict, health: dict) -> str:
    q = (question or "").lower()
    prefix = "🛈 _Answered locally from live API data (no external AI key in use)._\n\n"

    # Health / status questions
    if any(w in q for w in ["health", "healthy", "down", "up ", "status", "available", "availability"]):
        lines = [f"**System availability: {health['availability_pct']}%** "
                 f"({health['up']}/{health['total']} APIs up)\n"]
        rows = [{"API": n, "Status": h["status"],
                 "Response": (f"{h['response_ms']}ms" if h["status"] != "Down" else h.get("error", "Down")),
                 "URL": h["url"]} for n, h in health["apis"].items()]
        lines.append(_md_table(rows, ["API", "Status", "Response", "URL"]))
        down = [n for n, h in health["apis"].items() if h["status"] == "Down"]
        if down:
            lines.append(f"\n⚠ **Down:** {', '.join(down)}. Recommendation: restart the affected service(s).")
        else:
            lines.append("\n✅ All APIs are responding normally.")
        return prefix + "\n".join(lines)

    # Finance by status
    fin = data.get("finance", [])
    for st in ["unpaid", "paid", "pending"]:
        if st in q and fin:
            matched = [r for r in fin if str(r.get("Status", "")).lower() == st]
            total = sum(_num(r.get("Amount (INR)")) for r in matched)
            return (prefix + f"**{len(matched)} {st.title()} invoice(s)** — total ₹{int(total):,}\n\n"
                    + _md_table(matched, ["ID", "Invoice No", "Client Name", "Amount (INR)", "Category", "Status"]))

    # Employees by status
    hr = data.get("hr", [])
    if hr:
        for st in ["on leave", "inactive", "active"]:
            if st in q:
                matched = [r for r in hr if str(r.get("Status", "")).lower() == st]
                return (prefix + f"**{len(matched)} employee(s) — {st.title()}**\n\n"
                        + _md_table(matched, ["ID", "Employee Name", "Department", "Designation", "Salary (INR)", "Status"]))

    # Top fee colleges (students)
    stu = data.get("students", [])
    if stu and ("top" in q or "fee" in q or "college" in q or "fees" in q):
        ranked = sorted(stu, key=lambda r: _num(r.get("Fees")), reverse=True)
        return (prefix + "**Colleges ranked by fees (highest first)**\n\n"
                + _md_table(ranked, ["College Name", "Course", "Fees"]))

    # Keyword search across all data
    tokens = [t for t in q.replace("?", " ").split() if len(t) > 2]
    blocks = []
    domain_cols = {
        "students": ["College Name", "Course", "Fees"],
        "hr": ["ID", "Employee Name", "Department", "Designation", "Status"],
        "finance": ["ID", "Invoice No", "Client Name", "Amount (INR)", "Status"],
    }
    for key, rows in data.items():
        matched = [r for r in rows
                   if any(t in " ".join(str(v).lower() for v in r.values()) for t in tokens)]
        if matched:
            blocks.append(f"### {key.title()} ({len(matched)})\n\n" + _md_table(matched, domain_cols[key]))
    if blocks:
        return prefix + "**Search results**\n\n" + "\n\n".join(blocks)
    return (prefix + "I couldn't match that to the data. Try: _\"which APIs are healthy?\"_, "
            "_\"list unpaid invoices\"_, _\"employees on leave\"_ or _\"top fee colleges\"_.")


def local_report(report_type: str, data: dict, health: dict) -> str:
    now = datetime.now().strftime("%d %B %Y, %H:%M:%S")
    rows = [{"#": i + 1, "API Name": n, "URL": h["url"], "Status": h["status"],
             "Response": (f"{h['response_ms']}ms" if h["status"] != "Down" else "—")}
            for i, (n, h) in enumerate(health["apis"].items())]
    resp_times = [h["response_ms"] for h in health["apis"].values() if h["status"] != "Down"]
    avg_ms = int(sum(resp_times) / len(resp_times)) if resp_times else 0
    down = [n for n, h in health["apis"].items() if h["status"] == "Down"]

    table = "| # | API Name | URL | Status | Response |\n| --- | --- | --- | --- | --- |\n"
    table += "\n".join(f"| {r['#']} | {r['API Name']} | {r['URL']} | {r['Status']} | {r['Response']} |" for r in rows)

    if down:
        analysis = (f"The system is **degraded** — {len(down)} of {health['total']} APIs are Down "
                    f"({', '.join(down)}). The remaining APIs respond within normal thresholds "
                    f"(avg {avg_ms}ms).")
        recs = [f"1. Restart the Down service(s): {', '.join(down)}.",
                "2. Check the Spring Boot logs and port availability (8081–8083).",
                "3. Re-run the health check after restart to confirm recovery."]
    else:
        analysis = (f"The system is **fully operational** — all {health['total']} APIs are responding "
                    f"within normal thresholds (avg {avg_ms}ms).")
        recs = ["1. No action required; continue routine monitoring.",
                "2. Keep response times under the 500ms degraded threshold.",
                "3. Schedule the next automated report for the upcoming cycle."]

    return (
        f"# API STATUS REPORT\n"
        f"Generated: {now}\n\n"
        f"## System Availability: {health['availability_pct']}%\n\n"
        f"**Total APIs:** {health['total']}  |  **UP:** {health['up']}  |  **DOWN:** {health['down']}\n\n"
        f"## Detailed Results\n\n{table}\n\n"
        f"## AI Analysis & Recommendations\n{analysis}\n\n" + "\n".join(recs) + "\n\n"
        f"## Average Response Time\n{avg_ms}ms across responding endpoints.\n"
    )


# ── Routes ─────────────────────────────────────────────────────────────────
@app.get("/")
def root():
    return {"message": "API Monitor running", "apis": len(SPRING_APIS)}


class ConfigRequest(BaseModel):
    anthropic_api_key: Optional[str] = None
    openai_api_key: Optional[str] = None
    token_cap: Optional[int] = None


@app.post("/config")
def set_config(body: ConfigRequest):
    global ANTHROPIC_API_KEY, OPENAI_API_KEY, TOKEN_CAP
    updated = []
    if body.anthropic_api_key is not None:
        ANTHROPIC_API_KEY = body.anthropic_api_key.strip()
        updated.append("anthropic_api_key")
    if body.openai_api_key is not None:
        OPENAI_API_KEY = body.openai_api_key.strip()
        updated.append("openai_api_key")
    if body.token_cap is not None:
        TOKEN_CAP = body.token_cap
        updated.append("token_cap")
    return {
        "updated": updated,
        "anthropic_configured": bool(ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith("your_")),
        "openai_configured": bool(OPENAI_API_KEY and not OPENAI_API_KEY.startswith("your_")),
        "token_cap": TOKEN_CAP,
    }


@app.get("/config")
def get_config():
    return {
        "anthropic_configured": bool(ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith("your_")),
        "openai_configured": bool(OPENAI_API_KEY and not OPENAI_API_KEY.startswith("your_")),
        "token_cap": TOKEN_CAP,
        "anthropic_model": ANTHROPIC_MODEL,
        "openai_model": OPENAI_MODEL,
    }



@app.get("/students")
def get_students():
    rows = _read_excel("students")
    return {"records": rows, "total": len(rows)}


@app.get("/employees")
def get_employees():
    rows = _read_excel("hr")
    return {"records": rows, "total": len(rows)}


@app.get("/finance")
def get_finance():
    rows = _read_excel("finance")
    return {"records": rows, "total": len(rows)}


@app.get("/health")
async def health():
    return await gather_health()


@app.get("/summary")
async def summary():
    health_data = await gather_health()
    data = await gather_data()
    return {
        "health": health_data,
        "counts": {
            "students": len(data.get("students", [])),
            "hr": len(data.get("hr", [])),
            "finance": len(data.get("finance", [])),
        },
    }


@app.get("/uploads/status")
def uploads_status():
    """Report which domain files are already present on disk so the frontend
    gate can reflect reality after a page reload instead of resetting."""
    return {d: os.path.exists(os.path.join(DATA_DIR, fname))
            for d, fname in DOMAIN_FILE.items()}


@app.post("/upload/{domain}")
async def upload(domain: str, file: UploadFile = File(...)):
    if domain not in DOMAIN_FILE:
        raise HTTPException(400, "Domain must be: students, hr, or finance")
    if not file.filename.endswith(".xlsx"):
        raise HTTPException(400, "Only .xlsx files are accepted")

    content = await file.read()
    fname   = DOMAIN_FILE[domain]

    # Save ONLY to backend/data — this is the single source of truth
    dest = os.path.join(DATA_DIR, fname)
    with open(dest, "wb") as f:
        f.write(content)

    # Verify it can be read
    rows = _read_excel(domain)
    return {
        "message":  f"{domain} uploaded successfully — {len(rows)} records loaded.",
        "filename": file.filename,
        "records":  len(rows),
        "domain":   domain,
    }


@app.post("/ask")
async def ask(body: AskRequest):
    question = (body.question or "").strip()
    if not question:
        return {"answer": "⚠ Please enter a question.", "ok": False,
                "model": body.model, "prompt_tokens": 0, "response_tokens": 0,
                "session_tokens": SESSION["total"], "cap": TOKEN_CAP}

    health_data = await gather_health()
    data = await gather_data()
    context = build_context(data, health_data)

    user_msg = f"{context}\n\n--- USER QUESTION ---\n{question}"
    prompt_tokens = count_tokens(SYSTEM_PROMPT + user_msg, body.model)

    print(f"[ASK] model={body.model}, anthropic_key_set={bool(ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith('your_'))}, openai_key_set={bool(OPENAI_API_KEY and not OPENAI_API_KEY.startswith('your_'))}")

    # Token cap check (soft warning only — don't hard-block)
    if SESSION["total"] + prompt_tokens > TOKEN_CAP:
        SESSION["prompt_tokens"] = 0
        SESSION["response_tokens"] = 0
        SESSION["total"] = 0
        print(f"[ASK] Token cap hit — auto-resetting session")

    remote = await try_remote(body.model, SYSTEM_PROMPT, user_msg, max_tokens=800)
    if remote:
        answer, response_tokens, used_model = remote
    else:
        answer = local_answer(question, data, health_data)
        response_tokens = count_tokens(answer, body.model)
        used_model = f"{body.model} (local fallback)"

    SESSION["prompt_tokens"] += prompt_tokens
    SESSION["response_tokens"] += response_tokens
    SESSION["total"] += prompt_tokens + response_tokens

    return {
        "answer": answer,
        "ok": True,
        "model": used_model,
        "prompt_tokens": prompt_tokens,
        "response_tokens": response_tokens,
        "session_tokens": SESSION["total"],
        "cap": TOKEN_CAP,
        "api_health": health_data,
    }


@app.post("/generate-report")
async def generate_report(body: ReportRequest):
    health_data = await gather_health()
    data = await gather_data()
    context = build_context(data, health_data)

    prompt = (
        f"Generate a {body.report_type} API STATUS REPORT from the context below. "
        "Use these markdown sections exactly: '# API STATUS REPORT' with a Generated timestamp, "
        "'## System Availability: X%', a line with Total/UP/DOWN counts, "
        "'## Detailed Results' (a table: # | API Name | URL | Status | Response), "
        "'## AI Analysis & Recommendations' (narrative + numbered recommendations), and "
        "'## Average Response Time'.\n\n" + context
    )
    prompt_tokens = count_tokens(SYSTEM_PROMPT + prompt, body.model)

    # Reports never check token cap — they always generate
    print(f"[REPORT] model={body.model}, key_set={bool(ANTHROPIC_API_KEY and not ANTHROPIC_API_KEY.startswith('your_'))}")
    remote = await try_remote(body.model, SYSTEM_PROMPT, prompt, max_tokens=1200)
    if remote:
        report, response_tokens, used_model = remote
    else:
        report = local_report(body.report_type, data, health_data)
        response_tokens = count_tokens(report, body.model)
        used_model = f"{body.model} (local fallback)"

    SESSION["prompt_tokens"] += prompt_tokens
    SESSION["response_tokens"] += response_tokens
    SESSION["total"] += prompt_tokens + response_tokens

    return {
        "report_type": body.report_type,
        "report": report,
        "ok": True,
        "model": used_model,
        "prompt_tokens": prompt_tokens,
        "response_tokens": response_tokens,
        "session_tokens": SESSION["total"],
        "cap": TOKEN_CAP,
        "availability_pct": health_data["availability_pct"],
        "api_health": health_data,   # include full health so frontend can render the table
    }


@app.get("/session/tokens")
def session_tokens():
    return {
        "prompt_tokens": SESSION["prompt_tokens"],
        "response_tokens": SESSION["response_tokens"],
        "session_tokens": SESSION["total"],
        "cap": TOKEN_CAP,
        "remaining": max(0, TOKEN_CAP - SESSION["total"]),
    }


@app.post("/session/reset")
def session_reset():
    SESSION["prompt_tokens"] = 0
    SESSION["response_tokens"] = 0
    SESSION["total"] = 0
    return {"message": "Session token counter reset", "session_tokens": 0, "cap": TOKEN_CAP}
