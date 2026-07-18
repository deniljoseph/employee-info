import os
import sqlite3
from datetime import datetime
from io import BytesIO

from fastapi import FastAPI, Form, Request
from fastapi.responses import HTMLResponse, StreamingResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from openpyxl import Workbook

DB_PATH = os.environ.get("DB_PATH", "data.db")

app = FastAPI(title="Employee Info Collection Form")
templates = Jinja2Templates(directory="templates")

FIELDS = [
    ("first_name", "First Name"),
    ("last_name", "Last Name"),
    ("dob", "Date of Birth"),
    ("nationality", "Nationality"),
    ("blood_group", "Blood Group"),
    ("marital_status", "Marital Status"),
    ("personal_email", "Personal Email Address"),
    ("mobile_uae", "Mobile Number (UAE)"),
    ("whatsapp_number", "WhatsApp Number"),
    ("mobile_home_country", "Mobile Number (Home Country)"),
    ("home_address", "Home Country Residential Address (with Post code / Zip)"),
    ("emergency_contact_number", "Emergency Contact Number (Family / Relative)"),
    ("emergency_contact_relation", "Emergency Contact Relation"),
]


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db()
    cols = ", ".join(f"{key} TEXT" for key, _ in FIELDS)
    conn.execute(
        f"""
        CREATE TABLE IF NOT EXISTS employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            {cols},
            submitted_at TEXT
        )
        """
    )
    conn.commit()
    conn.close()


init_db()


@app.get("/", response_class=HTMLResponse)
def form_page(request: Request):
    return templates.TemplateResponse(
        "form.html", {"request": request, "fields": FIELDS}
    )


@app.post("/submit")
async def submit_form(request: Request):
    form_data = await request.form()
    values = [form_data.get(key, "") for key, _ in FIELDS]
    conn = get_db()
    placeholders = ", ".join(["?"] * (len(FIELDS) + 1))
    col_names = ", ".join([key for key, _ in FIELDS] + ["submitted_at"])
    conn.execute(
        f"INSERT INTO employees ({col_names}) VALUES ({placeholders})",
        values + [datetime.utcnow().isoformat()],
    )
    conn.commit()
    conn.close()
    return RedirectResponse(url="/success", status_code=303)


@app.get("/success", response_class=HTMLResponse)
def success_page(request: Request):
    return templates.TemplateResponse("success.html", {"request": request})


@app.get("/admin", response_class=HTMLResponse)
def admin_page(request: Request):
    conn = get_db()
    rows = conn.execute("SELECT * FROM employees ORDER BY id DESC").fetchall()
    conn.close()
    return templates.TemplateResponse(
        "admin.html", {"request": request, "rows": rows, "fields": FIELDS}
    )


@app.get("/export")
def export_excel():
    conn = get_db()
    rows = conn.execute("SELECT * FROM employees ORDER BY id ASC").fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Employees"

    headers = [label for _, label in FIELDS] + ["Submitted At"]
    ws.append(headers)

    for row in rows:
        ws.append([row[key] for key, _ in FIELDS] + [row["submitted_at"]])

    for col_cells in ws.columns:
        max_len = max(len(str(c.value)) if c.value else 0 for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 2, 40)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    filename = f"employee_data_{datetime.utcnow().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


if __name__ == "__main__":
    import uvicorn

    port = int(os.environ.get("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)
