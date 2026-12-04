import datetime
import hashlib
import hmac
import io
import os
import re
from typing import List, Optional

import jwt
import psycopg
from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

app = FastAPI(title="LabfolioX API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.exception_handler(Exception)
async def unhandled_exception_handler(request, exc: Exception):
    return JSONResponse(
        status_code=500,
        content={"detail": f"Server error: {type(exc).__name__}: {exc}"},
    )


class AuthRequest(BaseModel):
    prn: str = Field(min_length=2, max_length=64)
    full_name: str = Field(min_length=2, max_length=120)
    pin: str = Field(min_length=4, max_length=32)
    branch: str = ""


class ExperimentContent(BaseModel):
    theory: str = Field(description="Concise academic theory explaining concepts behind the aim (120-200 words).")
    algorithm: List[str] = Field(description="Step-by-step algorithm or experimental procedure.")
    conclusion: str = Field(description="Short 2-3 sentence conclusion summarizing expected learning outcomes.")


SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS students (
    prn VARCHAR(64) PRIMARY KEY,
    full_name VARCHAR(120) NOT NULL,
    pin_hash TEXT NOT NULL,
    branch VARCHAR(100) DEFAULT '',
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS manuals (
    id SERIAL PRIMARY KEY,
    student_prn VARCHAR(64) NOT NULL REFERENCES students(prn) ON DELETE CASCADE,
    subject VARCHAR(200) NOT NULL,
    aims_text TEXT NOT NULL,
    exp_date VARCHAR(40) DEFAULT '',
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);
"""


def get_db_conn():
    db_url = os.environ.get("DATABASE_URL", "").strip()
    if not db_url:
        raise RuntimeError("DATABASE_URL is not set in Vercel Environment Variables.")
    conn = psycopg.connect(db_url, autocommit=True, connect_timeout=10)
    with conn.cursor() as cur:
        cur.execute(SCHEMA_SQL)
    return conn


def get_jwt_secret() -> str:
    return os.environ.get("JWT_SECRET", "labfoliox-dev-secret-change-in-prod")


def hash_pin(pin: str) -> str:
    salt = os.environ.get("PIN_SALT", "labfoliox-pin-salt")
    return hashlib.sha256(f"{salt}:{pin}".encode("utf-8")).hexdigest()


def verify_pin(pin: str, stored_hash: str) -> bool:
    return hmac.compare_digest(hash_pin(pin), stored_hash)


def create_token(prn: str, full_name: str) -> str:
    payload = {
        "prn": prn,
        "full_name": full_name,
        "exp": datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(days=7),
    }
    return jwt.encode(payload, get_jwt_secret(), algorithm="HS256")


def get_current_student(authorization: Optional[str] = Header(default=None)) -> dict:
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="Please log in to LabfolioX with your PRN and Name first.")
    token = authorization.split(" ", 1)[1].strip()
    try:
        payload = jwt.decode(token, get_jwt_secret(), algorithms=["HS256"])
        return {"prn": payload["prn"], "full_name": payload["full_name"]}
    except jwt.PyJWTError as exc:
        raise HTTPException(status_code=401, detail="Invalid or expired LabfolioX session.") from exc


def get_gemini_client() -> genai.Client:
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is not set in Vercel Environment Variables.")
    return genai.Client(api_key=api_key)


def generate_experiment_content(client: genai.Client, subject: str, aim: str, model_name: str = "gemini-2.5-flash") -> ExperimentContent:
    prompt = (
        f"Platform: LabfolioX\n"
        f"Subject: {subject}\n"
        f"Experiment Aim: {aim}\n"
        "Generate clear, well-structured university lab manual content for this experiment. "
        "Do not write full program code inside theory or algorithm; keep steps crisp and actionable."
    )
    response = client.models.generate_content(
        model=model_name,
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=ExperimentContent,
            temperature=0.35,
        ),
    )
    if not response.text:
        raise RuntimeError(f"Empty response from model for aim: {aim}")
    return ExperimentContent.model_validate_json(response.text)


def set_cell_border(cell, color="9CA3AF", sz="8", val="single"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f"<w:tcBorders {nsdecls('w')}>"
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(tcBorders)


def set_row_min_height(row, height_inches: float):
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), "atLeast")
    trHeight.set(qn("w:hRule"), "atLeast")
    trHeight.set(qn("w:w"), str(int(height_inches * 1440)))
    trPr.append(trHeight)


def add_blank_box(doc: Document, title: str, height_inches: float, font_name: str, font_size_pt: float):
    heading_p = doc.add_paragraph()
    heading_p.paragraph_format.space_before = Pt(8)
    heading_p.paragraph_format.space_after = Pt(4)
    run = heading_p.add_run(title)
    run.bold = True
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)

    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    table.columns[0].width = Inches(6.5)
    cell = table.cell(0, 0)
    cell.width = Inches(6.5)
    set_cell_border(cell, color="9CA3AF", sz="8", val="single")
    set_row_min_height(table.rows[0], height_inches)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    hint = p.add_run(" ")
    hint.font.name = font_name
    hint.font.size = Pt(font_size_pt)
    hint.font.color.rgb = RGBColor(140, 140, 140)


def populate_index_table(doc: Document, aims: List[str], exp_date: str):
    target_table = None
    for table in doc.tables:
        header_text = " ".join(cell.text.strip().lower() for row in table.rows[:2] for cell in row.cells)
        if ("aim" in header_text or "title" in header_text or "experiment" in header_text) and (
            "no" in header_text or "sr" in header_text or "date" in header_text
        ):
            target_table = table
            break

    if target_table is None:
        return

    col_count = len(target_table.columns)
    for idx, aim in enumerate(aims, start=1):
        row = target_table.add_row()
        values = [str(idx), aim, exp_date, ""]
        for c_idx in range(col_count):
            row.cells[c_idx].text = values[c_idx] if c_idx < len(values) else ""


def parse_aims(raw_aims: str) -> List[str]:
    lines = [re.sub(r"^\s*(?:ex(?:pt)?\.?\s*\d+[:.)-]?|\d+[.)])\s*", "", line).strip() for line in raw_aims.splitlines()]
    return [line for line in lines if line]


@app.get("/api/health")
def health():
    return {"status": "ok", "app": "LabfolioX"}


@app.post("/api/auth")
def login_or_register(req: AuthRequest):
    clean_prn = req.prn.strip().upper()
    clean_name = req.full_name.strip()
    clean_branch = req.branch.strip()
    pin_hashed = hash_pin(req.pin)

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT prn, full_name, pin_hash, branch FROM students WHERE prn = %s", (clean_prn,))
            existing = cur.fetchone()

            if existing is None:
                cur.execute(
                    "INSERT INTO students (prn, full_name, pin_hash, branch) VALUES (%s, %s, %s, %s)",
                    (clean_prn, clean_name, pin_hashed, clean_branch),
                )
                saved_name, saved_branch = clean_name, clean_branch
            else:
                if not verify_pin(req.pin, existing[2]):
                    raise HTTPException(status_code=401, detail="Incorrect PIN for this PRN.")
                cur.execute(
                    "UPDATE students SET full_name = %s, branch = COALESCE(NULLIF(%s, ''), branch) WHERE prn = %s",
                    (clean_name, clean_branch, clean_prn),
                )
                saved_name = clean_name
                saved_branch = clean_branch or existing[3]

    token = create_token(clean_prn, saved_name)
    return {
        "token": token,
        "student": {"prn": clean_prn, "full_name": saved_name, "branch": saved_branch},
    }


@app.get("/api/manuals")
def list_manuals(student: dict = Depends(get_current_student)):
    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT id, subject, aims_text, exp_date, created_at
                FROM manuals
                WHERE student_prn = %s
                ORDER BY created_at DESC
                LIMIT 20
                """,
                (student["prn"],),
            )
            rows = cur.fetchall()

    return {
        "manuals": [
            {
                "id": r[0],
                "subject": r[1],
                "aims_text": r[2],
                "exp_date": r[3],
                "created_at": r[4].isoformat() if r[4] else "",
            }
            for r in rows
        ]
    }


@app.post("/api/generate")
async def generate_manual(
    template_file: UploadFile = File(...),
    subject: str = Form(...),
    aims_text: str = Form(...),
    exp_date: str = Form(""),
    student: dict = Depends(get_current_student),
):
    if not template_file.filename or not template_file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Please upload a valid .docx template file.")

    aims = parse_aims(aims_text)
    if not aims:
        raise HTTPException(status_code=400, detail="Please enter at least one experiment aim.")

    raw_bytes = await template_file.read()
    if len(raw_bytes) > 4_200_000:
        raise HTTPException(status_code=413, detail="Template exceeds ~4 MB limit. Remove heavy images and retry.")

    try:
        doc = Document(io.BytesIO(raw_bytes))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Unable to read .docx file: {exc}") from exc

    normal_style = doc.styles["Normal"]
    font_name = normal_style.font.name or "Times New Roman"
    font_size_pt = normal_style.font.size.pt if normal_style.font.size else 12.0

    populate_index_table(doc, aims, exp_date)
    client = get_gemini_client()

    for idx, aim in enumerate(aims, start=1):
        content = generate_experiment_content(client, subject=subject, aim=aim)
        doc.add_page_break()

        title_p = doc.add_paragraph()
        title_p.paragraph_format.space_after = Pt(6)
        r_title = title_p.add_run(f"Experiment No. {idx}")
        r_title.bold = True
        r_title.font.name = font_name
        r_title.font.size = Pt(font_size_pt + 2)

        meta_p = doc.add_paragraph()
        meta_p.paragraph_format.space_after = Pt(6)
        r_meta = meta_p.add_run(f"Name: {student['full_name']} | PRN / Roll No: {student['prn']}")
        r_meta.italic = True
        r_meta.font.name = font_name
        r_meta.font.size = Pt(max(font_size_pt - 1, 9.0))

        aim_p = doc.add_paragraph()
        aim_p.paragraph_format.space_after = Pt(6)
        r_aim_lbl = aim_p.add_run("Aim: ")
        r_aim_lbl.bold = True
        r_aim_lbl.font.name = font_name
        r_aim_lbl.font.size = Pt(font_size_pt)
        r_aim_val = aim_p.add_run(aim)
        r_aim_val.font.name = font_name
        r_aim_val.font.size = Pt(font_size_pt)

        theory_lbl = doc.add_paragraph()
        theory_lbl.paragraph_format.space_before = Pt(4)
        theory_lbl.paragraph_format.space_after = Pt(2)
        r_th_lbl = theory_lbl.add_run("Theory:")
        r_th_lbl.bold = True
        r_th_lbl.font.name = font_name
        r_th_lbl.font.size = Pt(font_size_pt)

        theory_p = doc.add_paragraph()
        theory_p.paragraph_format.space_after = Pt(6)
        r_th = theory_p.add_run(content.theory)
        r_th.font.name = font_name
        r_th.font.size = Pt(font_size_pt)

        algo_lbl = doc.add_paragraph()
        algo_lbl.paragraph_format.space_before = Pt(4)
        algo_lbl.paragraph_format.space_after = Pt(2)
        r_al_lbl = algo_lbl.add_run("Algorithm / Procedure:")
        r_al_lbl.bold = True
        r_al_lbl.font.name = font_name
        r_al_lbl.font.size = Pt(font_size_pt)

        for step_num, step in enumerate(content.algorithm, start=1):
            sp = doc.add_paragraph()
            sp.paragraph_format.left_indent = Inches(0.25)
            sp.paragraph_format.space_after = Pt(2)
            rs = sp.add_run(f"{step_num}. {step}")
            rs.font.name = font_name
            rs.font.size = Pt(font_size_pt)

        add_blank_box(doc, "Code (Paste Code Below):", height_inches=3.2, font_name=font_name, font_size_pt=font_size_pt)
        add_blank_box(doc, "Output / Screenshots (Paste Output Below):", height_inches=2.4, font_name=font_name, font_size_pt=font_size_pt)

        conc_lbl = doc.add_paragraph()
        conc_lbl.paragraph_format.space_before = Pt(6)
        conc_lbl.paragraph_format.space_after = Pt(2)
        r_c_lbl = conc_lbl.add_run("Conclusion:")
        r_c_lbl.bold = True
        r_c_lbl.font.name = font_name
        r_c_lbl.font.size = Pt(font_size_pt)

        conc_p = doc.add_paragraph()
        conc_p.paragraph_format.space_after = Pt(4)
        r_c = conc_p.add_run(content.conclusion)
        r_c.font.name = font_name
        r_c.font.size = Pt(font_size_pt)

    with get_db_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(
                "INSERT INTO manuals (student_prn, subject, aims_text, exp_date) VALUES (%s, %s, %s, %s)",
                (student["prn"], subject.strip(), "\n".join(aims), exp_date.strip()),
            )

    output_stream = io.BytesIO()
    doc.save(output_stream)
    output_stream.seek(0)

    safe_subject = re.sub(r"[^A-Za-z0-9_-]+", "_", subject.strip()) or "Lab_Manual"
    filename = f"{student['prn']}_LabfolioX_{safe_subject}_Manual.docx"

    return StreamingResponse(
        output_stream,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
