from __future__ import annotations

import base64
import re
import shutil
import subprocess
import tempfile
from datetime import date, datetime
from enum import Enum
from pathlib import Path
from typing import List, Optional

from docxtpl import DocxTemplate
from fastapi import Depends, FastAPI, HTTPException
from fastapi.security import APIKeyHeader
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

# -----------------------------------------------------------------------------
# App config
# -----------------------------------------------------------------------------

API_KEY = "123"
BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / "templates"

app = FastAPI(
    title="Preconstruction Document Generator",
    version="1.0.0",
    description="Generates branded Word, Excel, and PDF reports for construction document review.",
    servers=[
        {"url": "https://empathic-vagabond-try.ngrok-free.dev"}
    ],
)

api_key_header = APIKeyHeader(name="x-api-key", auto_error=False)

# -----------------------------------------------------------------------------
# Enums
# -----------------------------------------------------------------------------

class DeliveryFormat(str, Enum):
    docx = "docx"
    xlsx = "xlsx"
    pdf = "pdf"
    full_package = "full_package"


class Severity(str, Enum):
    critical = "Critical"
    high = "High"
    medium = "Medium"
    low = "Low"


# -----------------------------------------------------------------------------
# Request models
# -----------------------------------------------------------------------------

class RiskItem(BaseModel):
    title: str
    description: str = ""
    impact: str = "Impact to be quantified"
    action: str
    severity: Severity = Severity.high


class VEItem(BaseModel):
    title: str
    description: str = ""
    benefit: str = "Benefit to be quantified"
    considerations: str = ""


class DisciplineFinding(BaseModel):
    discipline: str
    findings: List[str] = Field(default_factory=list)


class IssueItem(BaseModel):
    issue_id: str
    discipline: str
    title: str
    description: str
    reference: str
    severity: Severity
    cost_impact: str = "Impact to be quantified"
    schedule_impact: str = "Impact to be quantified"
    recommended_action: str
    action_type: str
    responsible_party: str = ""
    priority_timing: str = ""


class RFIItem(BaseModel):
    rfi_id: str
    reference: str
    question: str
    reason: str = ""


class ReportRequest(BaseModel):
    project_name: str
    report_title: str = "Preconstruction Document Review"
    report_date: str = Field(default_factory=lambda: date.today().isoformat())
    delivery_format: DeliveryFormat = DeliveryFormat.full_package
    template_name: str = "precon_report_template.docx"
    prepared_for: Optional[str] = None
    prepared_by: str = "Preconstruction GPT"

    executive_summary: List[str] = Field(default_factory=list)
    top_risks: List[RiskItem] = Field(default_factory=list)
    ve_items: List[VEItem] = Field(default_factory=list)
    discipline_findings: List[DisciplineFinding] = Field(default_factory=list)
    issues: List[IssueItem] = Field(default_factory=list)
    rfis: List[RFIItem] = Field(default_factory=list)
    assumptions: List[str] = Field(default_factory=list)
    next_steps: List[str] = Field(default_factory=list)


# -----------------------------------------------------------------------------
# Response models
# -----------------------------------------------------------------------------

class GeneratedFile(BaseModel):
    file_name: str
    mime_type: str
    content_base64: str


class GenerateReportResponse(BaseModel):
    success: bool
    project_name: str
    generated_at: str
    files: List[GeneratedFile]


# -----------------------------------------------------------------------------
# Helpers
# -----------------------------------------------------------------------------

def verify_api_key(api_key: str = Depends(api_key_header)) -> str:
    if not api_key or api_key != API_KEY:
        raise HTTPException(status_code=401, detail="Invalid API key.")
    return api_key


def slugify(value: str) -> str:
    value = value.strip().lower()
    value = re.sub(r"[^a-z0-9]+", "_", value)
    return value.strip("_") or "report"


def encode_file(path: Path, mime_type: str) -> GeneratedFile:
    return GeneratedFile(
        file_name=path.name,
        mime_type=mime_type,
        content_base64=base64.b64encode(path.read_bytes()).decode("utf-8"),
    )


def build_context(payload: ReportRequest) -> dict:
    return {
        "project_name": payload.project_name,
        "report_title": payload.report_title,
        "report_date": payload.report_date,
        "prepared_for": payload.prepared_for or "",
        "prepared_by": payload.prepared_by,
        "executive_summary": payload.executive_summary,
        "top_risks": [r.model_dump() for r in payload.top_risks],
        "ve_items": [v.model_dump() for v in payload.ve_items],
        "discipline_findings": [d.model_dump() for d in payload.discipline_findings],
        "issues": [i.model_dump() for i in payload.issues],
        "rfis": [r.model_dump() for r in payload.rfis],
        "assumptions": payload.assumptions,
        "next_steps": payload.next_steps,
    }


def auto_fit_worksheet(ws) -> None:
    for column_cells in ws.columns:
        max_length = 0
        col_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        ws.column_dimensions[col_letter].width = min(max(max_length + 2, 12), 60)


def style_header_row(ws, row_num: int = 1) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    align = Alignment(vertical="top", wrap_text=True)
    for cell in ws[row_num]:
        cell.fill = fill
        cell.font = font
        cell.alignment = align


def write_table(ws, headers: List[str], rows: List[List[str]]) -> None:
    ws.append(headers)
    style_header_row(ws, 1)
    for row in rows:
        ws.append(row)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    auto_fit_worksheet(ws)


# -----------------------------------------------------------------------------
# Generators
# -----------------------------------------------------------------------------

def generate_docx(payload: ReportRequest, out_dir: Path) -> Path:
    template_path = TEMPLATE_DIR / payload.template_name
    if not template_path.exists():
        raise HTTPException(
            status_code=500,
            detail=f"Template not found: {payload.template_name}"
        )

    output_name = f"{slugify(payload.project_name)}_{payload.report_date}_report.docx"
    output_path = out_dir / output_name

    context = build_context(payload)
    doc = DocxTemplate(str(template_path))
    doc.render(context, autoescape=True)
    doc.save(str(output_path))

    return output_path


def generate_xlsx(payload: ReportRequest, out_dir: Path) -> Path:
    output_name = f"{slugify(payload.project_name)}_{payload.report_date}_report.xlsx"
    output_path = out_dir / output_name

    wb = Workbook()

    # Executive Summary
    ws = wb.active
    ws.title = "Executive Summary"
    ws.append(["Field", "Value"])
    style_header_row(ws, 1)
    summary_rows = [
        ["Project Name", payload.project_name],
        ["Report Title", payload.report_title],
        ["Report Date", payload.report_date],
        ["Prepared For", payload.prepared_for or ""],
        ["Prepared By", payload.prepared_by],
    ]
    for row in summary_rows:
        ws.append(row)

    ws.append([])
    ws.append(["Executive Summary Bullet", ""])
    style_header_row(ws, ws.max_row)
    for bullet in payload.executive_summary:
        ws.append([bullet, ""])

    auto_fit_worksheet(ws)

    # Master Issue Log
    ws = wb.create_sheet("Master Issue Log")
    issue_headers = [
        "Issue ID",
        "Discipline",
        "Title",
        "Description",
        "Reference",
        "Severity",
        "Cost Impact",
        "Schedule Impact",
        "Recommended Action",
        "Action Type",
        "Responsible Party",
        "Priority Timing",
    ]
    issue_rows = [
        [
            i.issue_id,
            i.discipline,
            i.title,
            i.description,
            i.reference,
            i.severity.value,
            i.cost_impact,
            i.schedule_impact,
            i.recommended_action,
            i.action_type,
            i.responsible_party,
            i.priority_timing,
        ]
        for i in payload.issues
    ]
    write_table(ws, issue_headers, issue_rows)

    # Risk Register
    ws = wb.create_sheet("Risk Register")
    risk_headers = ["Title", "Description", "Impact", "Action", "Severity"]
    risk_rows = [
        [r.title, r.description, r.impact, r.action, r.severity.value]
        for r in payload.top_risks
    ]
    write_table(ws, risk_headers, risk_rows)

    # VE Tracker
    ws = wb.create_sheet("VE Tracker")
    ve_headers = ["Title", "Description", "Benefit", "Considerations"]
    ve_rows = [
        [v.title, v.description, v.benefit, v.considerations]
        for v in payload.ve_items
    ]
    write_table(ws, ve_headers, ve_rows)

    # RFI Log
    ws = wb.create_sheet("RFI Log")
    rfi_headers = ["RFI ID", "Reference", "Question", "Reason"]
    rfi_rows = [
        [r.rfi_id, r.reference, r.question, r.reason]
        for r in payload.rfis
    ]
    write_table(ws, rfi_headers, rfi_rows)

    # Assumptions
    ws = wb.create_sheet("Bid Assumptions")
    assumption_headers = ["Assumption"]
    assumption_rows = [[a] for a in payload.assumptions]
    write_table(ws, assumption_headers, assumption_rows)

    # Next Steps
    ws = wb.create_sheet("Next Steps")
    next_headers = ["Next Step"]
    next_rows = [[n] for n in payload.next_steps]
    write_table(ws, next_headers, next_rows)

    wb.save(output_path)
    return output_path


def convert_docx_to_pdf(docx_path: Path, out_dir: Path) -> Path:
    libreoffice_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if not libreoffice_bin:
        raise HTTPException(
            status_code=500,
            detail="PDF conversion requires LibreOffice or soffice installed on the server."
        )

    try:
        subprocess.run(
            [
                libreoffice_bin,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(out_dir),
                str(docx_path),
            ],
            check=True,
            capture_output=True,
            text=True,
            timeout=120,
        )
    except subprocess.CalledProcessError as exc:
        raise HTTPException(
            status_code=500,
            detail=f"PDF conversion failed: {exc.stderr or exc.stdout}"
        ) from exc
    except subprocess.TimeoutExpired as exc:
        raise HTTPException(
            status_code=500,
            detail="PDF conversion timed out."
        ) from exc

    pdf_path = out_dir / f"{docx_path.stem}.pdf"
    if not pdf_path.exists():
        raise HTTPException(status_code=500, detail="PDF file was not created.")
    return pdf_path


# -----------------------------------------------------------------------------
# Routes
# -----------------------------------------------------------------------------

@app.get("/health")
def health_check():
    return {"status": "ok", "timestamp": datetime.utcnow().isoformat() + "Z"}


@app.post("/generate-report", response_model=GenerateReportResponse)
def generate_report(
    payload: ReportRequest,
    api_key: str = Depends(verify_api_key),
):
    generated_files: List[GeneratedFile] = []

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)

        docx_path: Optional[Path] = None
        xlsx_path: Optional[Path] = None
        pdf_path: Optional[Path] = None

        if payload.delivery_format in {DeliveryFormat.docx, DeliveryFormat.pdf, DeliveryFormat.full_package}:
            docx_path = generate_docx(payload, tmp_dir)

        if payload.delivery_format in {DeliveryFormat.xlsx, DeliveryFormat.full_package}:
            xlsx_path = generate_xlsx(payload, tmp_dir)

        if payload.delivery_format in {DeliveryFormat.pdf, DeliveryFormat.full_package}:
            if docx_path is None:
                docx_path = generate_docx(payload, tmp_dir)
            pdf_path = convert_docx_to_pdf(docx_path, tmp_dir)

        if payload.delivery_format == DeliveryFormat.docx and docx_path:
            generated_files.append(
                encode_file(
                    docx_path,
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            )

        elif payload.delivery_format == DeliveryFormat.xlsx and xlsx_path:
            generated_files.append(
                encode_file(
                    xlsx_path,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            )

        elif payload.delivery_format == DeliveryFormat.pdf and pdf_path:
            generated_files.append(
                encode_file(pdf_path, "application/pdf")
            )

        elif payload.delivery_format == DeliveryFormat.full_package:
            if docx_path:
                generated_files.append(
                    encode_file(
                        docx_path,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )
                )
            if xlsx_path:
                generated_files.append(
                    encode_file(
                        xlsx_path,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                )
            if pdf_path:
                generated_files.append(
                    encode_file(pdf_path, "application/pdf")
                )

    return GenerateReportResponse(
        success=True,
        project_name=payload.project_name,
        generated_at=datetime.utcnow().isoformat() + "Z",
        files=generated_files,
    )