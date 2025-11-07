
# app.py (Forms Lite Pro v3 - merged title + highlighted sections)
import os, json
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Dict, Any

import openpyxl
from openpyxl.workbook import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

from fastapi import FastAPI, HTTPException, UploadFile, Header, Request, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

APP_DIR = Path(__file__).parent
FORMS_DIR = APP_DIR / "forms"
FORMS_DIR.mkdir(exist_ok=True)

BUILDER_KEY = os.getenv("BUILDER_SECRET", "builder-secret")

app = FastAPI(title="Forms Lite Pro v3")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ---------- Models ----------
class FieldDef(BaseModel):
    key: str
    label: str
    type: str
    required: bool = False
    options: Optional[List[str]] = None

class Section(BaseModel):
    title: str
    fields: List[FieldDef]

class FormSchema(BaseModel):
    slug: str
    title: str
    sections: List[Section]

# ---------- Auth ----------
def require_builder(x_builder_key: Optional[str] = Header(None)):
    if x_builder_key != BUILDER_KEY:
        raise HTTPException(status_code=401, detail="Unauthorized: invalid builder key")
    return True

# ---------- Helpers ----------
def slug_dir(slug: str) -> Path:
    d = FORMS_DIR / slug
    d.mkdir(parents=True, exist_ok=True)
    return d

def schema_path(slug: str) -> Path:
    return slug_dir(slug) / "schema.json"

def load_schema(slug: str) -> FormSchema:
    p = schema_path(slug)
    if not p.exists():
        raise HTTPException(status_code=404, detail="Form not found")
    return FormSchema(**json.loads(p.read_text(encoding="utf-8")))

def todays_excel(slug: str) -> Path:
    return slug_dir(slug) / f"responses_{datetime.now().strftime('%Y%m%d')}.xlsx"

def flatten_headers(schema: FormSchema):
    headers = []
    spans = []
    col = 1
    for sec in schema.sections:
        start = col
        for fld in sec.fields:
            headers.append(fld.key)
            col += 1
        end = col - 1
        if end >= start:
            spans.append((sec.title, start, end))
    return spans, headers

def create_excel(schema: FormSchema):
    xls = todays_excel(schema.slug)
    if xls.exists():
        return xls

    wb = Workbook()
    ws = wb.active
    ws.title = "Responses"

    spans, headers = flatten_headers(schema)
    total_cols = max([s[2] for s in spans], default=len(headers))
    total_cols = max(total_cols, len(headers), 1)

    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    c = ws.cell(row=1, column=1)
    c.value = schema.title
    c.font = Font(size=16, bold=True)
    c.alignment = Alignment(horizontal="center", vertical="center")

    # Section header row (row 2) with light blue highlight
    fill_blue = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    for title, start, end in spans:
        ws.merge_cells(start_row=2, start_column=start, end_row=2, end_column=end)
        cell = ws.cell(row=2, column=start)
        cell.value = title
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(start, end + 1):
            ws.cell(row=2, column=col).fill = fill_blue

    # Field header row (row 3)
    for i, key in enumerate(headers, start=1):
        h = ws.cell(row=3, column=i)
        h.value = key
        h.font = Font(bold=True)
        h.alignment = Alignment(horizontal="center")

    for i in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 18

    wb.save(xls)
    return xls

def append_row(schema: FormSchema, row: Dict[str, Any]):
    xls = create_excel(schema)
    wb = openpyxl.load_workbook(xls)
    ws = wb.active
    headers = [c.value for c in ws[3] if c.value]
    data = [str(row.get(h, "")) for h in headers]
    ws.append(data)
    wb.save(xls)
    return xls

def save_file_local(slug: str, field_key: str, file: UploadFile) -> str:
    folder = slug_dir(slug) / "uploads" / field_key
    folder.mkdir(parents=True, exist_ok=True)
    name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{file.filename}"
    path = folder / name
    with open(path, "wb") as f:
        f.write(file.file.read())
    return str(path.relative_to(APP_DIR))

# ---------- Routes ----------
@app.post("/api/forms", dependencies=[Depends(require_builder)])
def create_form(schema: FormSchema):
    p = schema_path(schema.slug)
    p.write_text(json.dumps(schema.model_dump(), ensure_ascii=False, indent=2), encoding="utf-8")
    create_excel(schema)
    return schema

@app.get("/api/forms/{slug}")
def get_form(slug: str):
    return load_schema(slug)

@app.post("/api/forms/{slug}/submit")
async def submit(slug: str, request: Request):
    schema = load_schema(slug)
    form = await request.form()
    data = {}
    for sec in schema.sections:
        for fld in sec.fields:
            if fld.type == "file":
                up = form.get(fld.key)
                if isinstance(up, UploadFile):
                    data[fld.key] = save_file_local(slug, fld.key, up)
                else:
                    data[fld.key] = ""
            else:
                v = form.get(fld.key)
                data[fld.key] = "" if v is None else str(v)
    append_row(schema, data)
    return {"ok": True}

@app.get("/api/forms/{slug}/download", dependencies=[Depends(require_builder)])
def download(slug: str):
    xls = todays_excel(slug)
    if not xls.exists():
        raise HTTPException(status_code=404, detail="No responses yet.")
    return FileResponse(
        xls,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=xls.name,
    )

app.mount("/static", StaticFiles(directory=str(APP_DIR)), name="static")
