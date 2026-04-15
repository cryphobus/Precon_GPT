from __future__ import annotations

import os
import re
from datetime import date, datetime
from enum import Enum
from pathlib import Path
from typing import List, Optional

from docxtpl import DocxTemplate
from fastapi import Depends, FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.security import APIKeyHeader
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field

# -----------------------------------------------------------------------------
# App config
# -----------------------------------------------------------------------------

API_KEY = os.getenv("DOCGEN_API_KEY", "123")
PUBLIC_BASE_URL = os.getenv(
    "PUBLIC_BASE_URL",
    "https://empathic-vagabond-try.ngrok-free.dev",
)
DEFAULT_TEMPLATE_NAME = os.getenv(
    "DEFAULT_TEMPLATE_NAME",
    "precon_report_template.docx",
)

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / "templates"
DOWNLOAD_DIR = BASE_DIR / "generated_files"
DOWNLOAD_DIR.mkdir(exist_ok=True)

app = FastAPI(
    title="Preconstruction Document Generator",
    version="1.2.0",
    description="Generates branded Word and Excel reports for construction document review.",
    servers=[{"url": PUBLIC_BASE_URL}],
)

api_key_header = APIKeyHeader(name="x-api-key", auto_error=False)

# -----------------------------------------------------------------------------
# Enums
# -----------------------------------------------------------------------------

class DeliveryFormat(str, Enum):
    docx = "docx"
    xlsx = "xlsx"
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
    template_name: str = DEFAULT_TEMPLATE_NAME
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
    download_url: str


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


def build_download_file(path: Path) -> GeneratedFile:
    return GeneratedFile(
        file_name=path.name,
        download_url=f"{PUBLIC_BASE_URL}/download/{path.name}",
    )


def clean_list(items: List[str]) -> List[str]:
    return [str(item).strip() for item in items if str(item).strip()]


def normalize_context(payload: ReportRequest) -> dict:
    discipline_findings = []
    for finding in payload.discipline_findings:
        discipline_findings.append(
            {
                "discipline": finding.discipline.strip(),
                "findings": clean_list(finding.findings),
            }
        )

    return {
        "project_name": payload.project_name.strip(),
        "report_title": payload.report_title.strip(),
        "report_date": payload.report_date.strip(),
        "prepared_for": (payload.prepared_for or "").strip(),
        "prepared_by": payload.prepared_by.strip(),
        "executive_summary": clean_list(payload.executive_summary),
        "top_risks": [r.model_dump() for r in payload.top_risks],
        "ve_items": [v.model_dump() for v in payload.ve_items],
        "discipline_findings": discipline_findings,
        "issues": [i.model_dump() for i in payload.issues],
        "rfis": [r.model_dump() for r in payload.rfis],
        "assumptions": clean_list(payload.assumptions),
        "next_steps": clean_list(payload.next_steps),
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


def cleanup_old_generated_files(max_files: int = 50) -> None:
    files = sorted(
        [p for p in DOWNLOAD_DIR.iterdir() if p.is_file()],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for old_file in files[max_files:]:
        try:
            old_file.unlink(missing_ok=True)
        except OSError:
            pass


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

    context = normalize_context(payload)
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

    # Risks
    ws = wb.create_sheet("Top Risks")
    risk_headers = ["Title", "Description", "Impact", "Recommended Action", "Severity"]
    risk_rows = [
        [r.title, r.description, r.impact, r.action, r.severity.value]
        for r in payload.top_risks
    ]
    write_table(ws, risk_headers, risk_rows)

    # VE Items
    ws = wb.create_sheet("VE Items")
    ve_headers = ["Title", "Description", "Benefit", "Considerations"]
    ve_rows = [
        [v.title, v.description, v.benefit, v.considerations]
        for v in payload.ve_items
    ]
    write_table(ws, ve_headers, ve_rows)

    # Discipline Findings
    ws = wb.create_sheet("Discipline Findings")
    df_headers = ["Discipline", "Finding"]
    df_rows = []
    for finding in payload.discipline_findings:
        if finding.findings:
            for item in finding.findings:
                df_rows.append([finding.discipline, item])
        else:
            df_rows.append([finding.discipline, ""])
    write_table(ws, df_headers, df_rows)

    # Issues
    ws = wb.create_sheet("Issues")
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

    # RFIs
    ws = wb.create_sheet("RFIs")
    rfi_headers = ["RFI ID", "Reference", "Question", "Reason"]
    rfi_rows = [[r.rfi_id, r.reference, r.question, r.reason] for r in payload.rfis]
    write_table(ws, rfi_headers, rfi_rows)

    # Assumptions
    ws = wb.create_sheet("Assumptions")
    write_table(ws, ["Assumption"], [[a] for a in payload.assumptions])

    # Next Steps
    ws = wb.create_sheet("Next Steps")
    write_table(ws, ["Next Step"], [[n] for n in payload.next_steps])

    wb.save(output_path)
    return output_path


# -----------------------------------------------------------------------------
# Routes
# -----------------------------------------------------------------------------

@app.get("/health")
def health_check():
    return {"status": "ok", "timestamp": datetime.utcnow().isoformat() + "Z"}


@app.get("/download/{file_name}")
def download_file(file_name: str):
    file_path = DOWNLOAD_DIR / file_name
    if not file_path.exists() or not file_path.is_file():
        raise HTTPException(status_code=404, detail="File not found")

    lower_name = file_name.lower()
    if lower_name.endswith(".docx"):
        media_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    elif lower_name.endswith(".xlsx"):
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        media_type = "application/octet-stream"

    return FileResponse(
        path=file_path,
        filename=file_name,
        media_type=media_type,
    )


@app.post("/generate-report", response_model=GenerateReportResponse)
def generate_report(
    payload: ReportRequest,
    api_key: str = Depends(verify_api_key),
):
    generated_files: List[GeneratedFile] = []

    cleanup_old_generated_files()

    docx_path: Optional[Path] = None
    xlsx_path: Optional[Path] = None

    # Generate DOCX
    if payload.delivery_format in {DeliveryFormat.docx, DeliveryFormat.full_package}:
        docx_path = generate_docx(payload, DOWNLOAD_DIR)

    # Generate XLSX
    if payload.delivery_format in {DeliveryFormat.xlsx, DeliveryFormat.full_package}:
        xlsx_path = generate_xlsx(payload, DOWNLOAD_DIR)

    # Return single formats
    if payload.delivery_format == DeliveryFormat.docx and docx_path:
        generated_files.append(build_download_file(docx_path))

    elif payload.delivery_format == DeliveryFormat.xlsx and xlsx_path:
        generated_files.append(build_download_file(xlsx_path))

    # Return full package (DOCX + XLSX only)
    elif payload.delivery_format == DeliveryFormat.full_package:
        if docx_path:
            generated_files.append(build_download_file(docx_path))
        if xlsx_path:
            generated_files.append(build_download_file(xlsx_path))

    return GenerateReportResponse(
        success=True,
        project_name=payload.project_name,
        generated_at=datetime.utcnow().isoformat() + "Z",
        files=generated_files,
    )