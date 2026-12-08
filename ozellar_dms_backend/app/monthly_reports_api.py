"""REST API for Monthly Reports: recurring per-vessel report tracking.

Mirrors the Certificate Master / Certificate Applicability / Certificate shape: a master list of
report *types* (admin managed), admin-configured *applicability* rules deciding which types apply to
which vessels (all ships / a ship type / one vessel), and *submissions* - uploaded files matched
(automatically or manually) to a (vessel, report type, period).

  GET    /api/monthly-reports/types                  all report types (?include_inactive=true for all)
  POST   /api/monthly-reports/types                  add a type                               (admin)
  PATCH  /api/monthly-reports/types/{id}              rename / activate / edit due_day, keywords (admin)
  GET    /api/monthly-reports/applicability           all applicability rules (+ report type name)
  POST   /api/monthly-reports/mapping                 save applicability rules for one or more types (admin)
  POST   /api/monthly-reports/upload                  upload a batch of files; auto-matches each one
                                                       to a vessel/type/period (app.services.monthly_report_matcher)
  GET    /api/monthly-reports/submissions             list submissions (filter by vessel/type/status/batch)
  PATCH  /api/monthly-reports/submissions/{id}        manually fix vessel/type/period on a low-confidence match
  POST   /api/monthly-reports/submissions/{id}/approve    mark received                            (admin)
  POST   /api/monthly-reports/submissions/{id}/reject     reject with a reason                      (admin)
  GET    /api/monthly-reports/status                  per-vessel x per-applicable-type status matrix + KPIs

Everyone signed in can read and upload; master-data edits and approve/reject are admin only (same
ADMIN_EMAILS allow-list as Ship Register and Certificates).
"""
from __future__ import annotations

import io
import logging
import re
import uuid
from datetime import date, datetime
from typing import Any, Callable

from fastapi import APIRouter, Depends, File, Form, Header, HTTPException, Query, Response, UploadFile
from pydantic import BaseModel
from sqlalchemy import func

from .db import models
from .db.base import SessionLocal
from .ocr.dates import month_label

log = logging.getLogger(__name__)

SCOPES = ("all_ships", "ship_type", "vessel")
DUE_SOON_DAYS = 14


class ReportTypeIn(BaseModel):
    name: str
    description: str | None = None
    due_day: int = 10
    keywords: str | None = None


class ReportTypePatch(BaseModel):
    name: str | None = None
    description: str | None = None
    due_day: int | None = None
    keywords: str | None = None
    is_active: bool | None = None


class MappingRuleIn(BaseModel):
    report_type_id: int
    scope: str  # all_ships / ship_type / vessel
    ship_type: str | None = None
    vessel_id: int | None = None
    is_required: bool = True
    remove: bool = False  # "None selected": delete this rule instead of saving it


class SaveMappingPayload(BaseModel):
    rules: list[MappingRuleIn]


class SubmissionPatch(BaseModel):
    vessel_id: int | None = None
    report_type_id: int | None = None
    period_year: int | None = None
    period_month: int | None = None


class RejectIn(BaseModel):
    reason: str | None = None


def _clean(value: Any) -> str | None:
    text = re.sub(r"\s+", " ", str(value or "")).strip()
    return text or None


def _type_dict(t: models.MonthlyReportType) -> dict[str, Any]:
    return {
        "id": t.id, "name": t.name, "description": t.description, "due_day": t.due_day,
        "keywords": t.keywords, "is_active": t.is_active,
    }


def _rule_dict(r: models.MonthlyReportApplicability, type_names: dict[int, str],
               vessel_names: dict[int, str]) -> dict[str, Any]:
    return {
        "id": r.id, "report_type_id": r.report_type_id, "report_type_name": type_names.get(r.report_type_id),
        "scope": r.scope, "ship_type": r.ship_type, "vessel_id": r.vessel_id,
        "vessel_name": vessel_names.get(r.vessel_id) if r.vessel_id else None,
        "is_required": r.is_required,
    }


def _validate_type(payload: ReportTypeIn | ReportTypePatch) -> list[str]:
    errors: list[str] = []
    due_day = getattr(payload, "due_day", None)
    if due_day is not None and not (1 <= due_day <= 28):
        errors.append("Due day must be between 1 and 28.")
    return errors


def _submission_dict(s: models.MonthlyReportSubmission, type_names: dict[int, str],
                     vessel_names: dict[int, str]) -> dict[str, Any]:
    return {
        "id": s.id,
        "vessel_id": s.vessel_id, "vessel_name": vessel_names.get(s.vessel_id) if s.vessel_id else None,
        "report_type_id": s.report_type_id,
        "report_type_name": type_names.get(s.report_type_id) if s.report_type_id else None,
        "period_year": s.period_year, "period_month": s.period_month,
        "period_label": month_label(s.period_year, s.period_month) if s.period_year and s.period_month else None,
        "filename": s.filename, "sharepoint_item_id": s.sharepoint_item_id,
        "sharepoint_file_url": s.sharepoint_file_url,
        "match_method": s.match_method, "match_confidence": s.match_confidence,
        "approval_status": s.approval_status, "approved_by": s.approved_by,
        "approved_at": s.approved_at.isoformat() if s.approved_at else None,
        "rejection_reason": s.rejection_reason, "upload_batch_id": s.upload_batch_id,
        "uploaded_by": s.uploaded_by, "status": s.status,
        "needs_review": (s.match_confidence != "high" or not s.vessel_id or not s.report_type_id),
        "created_at": s.created_at.isoformat() if s.created_at else None,
    }


def _supersede_existing(db, vessel_id: int | None, report_type_id: int | None, period_year: int,
                        period_month: int, exclude_id: int | None = None) -> None:
    """A re-upload (or a manual fix) for the same vessel/type/period replaces the previous active row."""
    if not vessel_id or not report_type_id:
        return
    q = db.query(models.MonthlyReportSubmission).filter(
        models.MonthlyReportSubmission.vessel_id == vessel_id,
        models.MonthlyReportSubmission.report_type_id == report_type_id,
        models.MonthlyReportSubmission.period_year == period_year,
        models.MonthlyReportSubmission.period_month == period_month,
        models.MonthlyReportSubmission.status == "active",
    )
    if exclude_id:
        q = q.filter(models.MonthlyReportSubmission.id != exclude_id)
    q.update({models.MonthlyReportSubmission.status: "superseded"}, synchronize_session=False)


def _resolve_reports_drive_id() -> str | None:
    """Resolve the SharePoint drive used to store monthly report files."""
    from .config import Settings, settings

    try:
        cfg = Settings.load_site_config("ozellardms")
        return cfg.drive_id or settings.drive_id
    except Exception:
        return settings.drive_id


async def _upload_report_file(vessel_name: str | None, report_type_name: str | None, period_label: str,
                               filename: str, content: bytes, content_type: str | None) -> tuple[str | None, str | None, str | None]:
    """Upload to Ozellar Docs/SHIP/<vessel>/Monthly Report/<type>/<period>/ (see ozellar_layout).

    Unresolved vessel/type fall back to "Unassigned" / "Unclassified" folders so the file is never
    lost while it awaits manual review. Returns (web_url, item_id, error); error is None on success.
    """
    from .certificates_api import _safe_folder_name, _unique_file_name
    from .config import settings
    from .graph import drive as gd
    from . import ozellar_layout

    drive_id = _resolve_reports_drive_id()
    if not (drive_id and settings.graph_configured):
        return None, None, "SharePoint is not configured, so the file was not uploaded."
    try:
        ship_item = await ozellar_layout.ship_folder(
            drive_id, vessel_name or "Unassigned", _safe_folder_name(vessel_name, "Unassigned"))
        folder = await ozellar_layout.monthly_report_folder(
            drive_id, ship_item, _safe_folder_name(report_type_name, "Unclassified"), period_label)
        res = await gd.upload_file(drive_id, folder["id"], _unique_file_name(filename),
                                   content, content_type or "application/octet-stream")
        return res.get("webUrl"), res.get("id"), None
    except Exception as exc:  # noqa: BLE001 - surfaced to the caller as a per-file error, not raised
        log.warning("SharePoint upload failed for monthly report %s: %s", filename, exc)
        return None, None, f"The file could not be uploaded to SharePoint ({str(exc)[:200] or type(exc).__name__})."


async def _download_report_file(item_id: str) -> tuple[bytes, str, str]:
    """Fetch a stored monthly report file from SharePoint by drive item ID."""
    from .config import settings
    from .graph import drive as gd

    drive_id = _resolve_reports_drive_id()
    if not (drive_id and settings.graph_configured):
        raise HTTPException(503, "SharePoint is not configured, so the file cannot be loaded.")
    try:
        return await gd.download_file(drive_id, item_id)
    except Exception as exc:  # noqa: BLE001
        log.warning("SharePoint download failed for monthly report item %s: %s", item_id, exc)
        raise HTTPException(502, f"Could not load report file from SharePoint ({str(exc)[:160] or type(exc).__name__}).")


def _build_submission_preview(content: bytes, filename: str, content_type: str = "") -> dict[str, Any]:
    """Build a lightweight JSON preview payload for PDF, image, Excel (.xlsx), or Word (.docx) files."""
    lower = (filename or "").lower()
    if lower.endswith(".pdf") or content_type == "application/pdf":
        return {"kind": "pdf", "filename": filename}
    if lower.endswith((".png", ".jpg", ".jpeg", ".webp", ".gif")) or content_type.startswith("image/"):
        return {"kind": "image", "filename": filename}

    if lower.endswith(".xlsx"):
        try:
            from openpyxl import load_workbook

            wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
            sheets: list[dict[str, Any]] = []
            for ws in wb.worksheets[:5]:
                rows: list[list[str]] = []
                for row in ws.iter_rows(max_row=120, max_col=20, values_only=True):
                    cells = ["" if c is None else str(c) for c in row]
                    while cells and cells[-1] == "":
                        cells.pop()
                    if any(cells):
                        rows.append(cells)
                sheets.append({"name": ws.title, "rows": rows})
            return {"kind": "sheets", "filename": filename, "sheets": sheets}
        except Exception as exc:  # noqa: BLE001
            log.warning("Excel preview parse failed for %s: %s", filename, exc)

    if lower.endswith(".docx"):
        try:
            from docx import Document
            from docx.table import Table
            from docx.text.paragraph import Paragraph

            doc = Document(io.BytesIO(content))
            blocks: list[dict[str, Any]] = []
            for child in doc.element.body.iterchildren():
                tag = child.tag.rsplit("}", 1)[-1]
                if tag == "p":
                    text = Paragraph(child, doc).text.strip()
                    if text:
                        style_name = (Paragraph(child, doc).style.name or "").lower() if Paragraph(child, doc).style else ""
                        blocks.append({"type": "heading" if "heading" in style_name else "paragraph", "text": text})
                elif tag == "tbl":
                    tbl = Table(child, doc)
                    t_rows = [[c.text.strip() for c in r.cells] for r in tbl.rows]
                    if t_rows:
                        blocks.append({"type": "table", "rows": t_rows[:120]})
            return {"kind": "docx", "filename": filename, "blocks": blocks}
        except Exception as exc:  # noqa: BLE001
            log.warning("Word preview parse failed for %s: %s", filename, exc)

    from .ocr.extract import extract_text

    text = extract_text(content, filename, content_type or "")
    if text and text.strip():
        return {"kind": "text", "filename": filename, "text": text[:15000]}
    return {"kind": "binary", "filename": filename}


def _due_date(period_year: int, period_month: int, due_day: int) -> date:
    """A report for `period_year`-`period_month` is due by `due_day` of the following month."""
    import calendar
    y, m = period_year, period_month + 1
    if m > 12:
        y, m = y + 1, 1
    return date(y, m, min(due_day, calendar.monthrange(y, m)[1]))


def _applicable_report_type_ids(vessel: models.Vessel,
                                rules: list[models.MonthlyReportApplicability]) -> set[int]:
    from .certificates_api import _ship_type_matches

    v_type = (vessel.vessel_type or "").strip().lower()
    return {r.report_type_id for r in rules if r.is_required and (
        r.scope == "all_ships"
        or (r.scope == "ship_type" and _ship_type_matches(r.ship_type, v_type))
        or (r.scope == "vessel" and r.vessel_id == vessel.id))}


def build_monthly_reports_router(require_session: Callable, require_admin: Callable) -> APIRouter:
    router = APIRouter(prefix="/api/monthly-reports", tags=["monthly-reports"])

    # ── Report Types (master data) ──────────────────────────────────────────
    @router.get("/types")
    async def list_types(
        include_inactive: bool = Query(default=False),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            q = db.query(models.MonthlyReportType)
            if not include_inactive:
                q = q.filter(models.MonthlyReportType.is_active.is_(True))
            rows = q.order_by(models.MonthlyReportType.name).all()
            return {"items": [_type_dict(t) for t in rows]}

    @router.post("/types")
    async def add_type(
        payload: ReportTypeIn,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        require_admin(x_user_email)
        name = _clean(payload.name)
        if not name:
            raise HTTPException(400, "Report type name is required.")
        errors = _validate_type(payload)
        if errors:
            raise HTTPException(400, {"message": "Please correct the highlighted fields.", "errors": errors})
        with SessionLocal() as db:
            existing = db.query(models.MonthlyReportType).filter(
                func.lower(models.MonthlyReportType.name) == name.lower()).first()
            if existing:
                if existing.is_active:
                    raise HTTPException(409, f"'{existing.name}' is already in the list.")
                existing.is_active = True
                db.commit()
                return _type_dict(existing)
            row = models.MonthlyReportType(
                name=name, description=_clean(payload.description), due_day=payload.due_day,
                keywords=_clean(payload.keywords), is_active=True,
            )
            db.add(row)
            db.commit()
            return _type_dict(row)

    @router.patch("/types/{type_id}")
    async def update_type(
        type_id: int,
        payload: ReportTypePatch,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        require_admin(x_user_email)
        errors = _validate_type(payload)
        if errors:
            raise HTTPException(400, {"message": "Please correct the highlighted fields.", "errors": errors})
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportType, type_id)
            if not row:
                raise HTTPException(404, "Report type not found.")
            if payload.name is not None:
                name = _clean(payload.name)
                if not name:
                    raise HTTPException(400, "Report type name is required.")
                clash = db.query(models.MonthlyReportType).filter(
                    func.lower(models.MonthlyReportType.name) == name.lower(),
                    models.MonthlyReportType.id != type_id).first()
                if clash:
                    raise HTTPException(409, f"'{clash.name}' is already in the list.")
                row.name = name
            if payload.description is not None:
                row.description = _clean(payload.description)
            if payload.due_day is not None:
                row.due_day = payload.due_day
            if payload.keywords is not None:
                row.keywords = _clean(payload.keywords)
            if payload.is_active is not None:
                row.is_active = payload.is_active
            db.commit()
            return _type_dict(row)

    # ── Applicability (admin mapping) ───────────────────────────────────────
    @router.get("/applicability")
    async def list_applicability(
        report_type_id: int | None = Query(default=None),
        vessel_id: int | None = Query(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            q = db.query(models.MonthlyReportApplicability)
            if report_type_id is not None:
                q = q.filter(models.MonthlyReportApplicability.report_type_id == report_type_id)
            if vessel_id is not None:
                q = q.filter(models.MonthlyReportApplicability.vessel_id == vessel_id)
            rules = q.order_by(models.MonthlyReportApplicability.id).all()
            type_names = {t.id: t.name for t in db.query(models.MonthlyReportType).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            return {"items": [_rule_dict(r, type_names, vessel_names) for r in rules]}

    @router.post("/mapping")
    async def save_mapping(
        payload: SaveMappingPayload,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        admin_email = require_admin(x_user_email)
        for r in payload.rules:
            if r.scope not in SCOPES:
                raise HTTPException(400, f"Unknown scope '{r.scope}'.")
            if r.scope == "ship_type" and not _clean(r.ship_type):
                raise HTTPException(400, "Ship type is required for a ship-type rule.")
            if r.scope == "vessel" and not r.vessel_id:
                raise HTTPException(400, "Vessel is required for a vessel rule.")

        with SessionLocal() as db:
            # Only the rules named in the payload are replaced; rules for other ship types / vessels
            # of the same report type are left alone (same approach as Certificate Applicability).
            for r in payload.rules:
                q = db.query(models.MonthlyReportApplicability).filter(
                    models.MonthlyReportApplicability.report_type_id == r.report_type_id,
                    models.MonthlyReportApplicability.scope == r.scope,
                )
                if r.scope == "ship_type":
                    q = q.filter(func.lower(models.MonthlyReportApplicability.ship_type) == (r.ship_type or "").strip().lower())
                elif r.scope == "vessel":
                    q = q.filter(models.MonthlyReportApplicability.vessel_id == r.vessel_id)
                q.delete(synchronize_session=False)
                if r.remove:
                    continue
                db.add(models.MonthlyReportApplicability(
                    report_type_id=r.report_type_id, scope=r.scope, ship_type=_clean(r.ship_type),
                    vessel_id=r.vessel_id, is_required=r.is_required,
                ))
            db.commit()
            log.info("Monthly Report mapping saved (%s rules) by %s", len(payload.rules), admin_email)
            return {"status": "ok", "saved_rules": len(payload.rules), "updated_by": admin_email}

    # ── Upload + auto-matching ───────────────────────────────────────────────
    @router.post("/upload")
    async def upload_reports(
        files: list[UploadFile] = File(...),
        vessel_id: int | None = Form(default=None),
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        """Upload a set of report files; each is matched independently to a vessel/type/period.

        `vessel_id` is an optional hint (e.g. uploading from inside a vessel's own page) used only
        when the file's own content/filename doesn't resolve a vessel. A low-confidence or missing
        match still creates a submission row - see `needs_review` on each result - rather than
        dropping the file.
        """
        from .services.monthly_report_matcher import match_file

        if not files:
            raise HTTPException(400, "No files were sent.")
        batch_id = str(uuid.uuid4())
        with SessionLocal() as db:
            vessels = db.query(models.Vessel).all()
            types = db.query(models.MonthlyReportType).filter(models.MonthlyReportType.is_active.is_(True)).all()
            type_names = {t.id: t.name for t in types}
            vessel_names = {v.id: v.name for v in vessels}

            results: list[dict[str, Any]] = []
            for f in files:
                content = await f.read()
                m = match_file(content, f.filename or "", f.content_type or "", vessels, types,
                               vessel_id_hint=vessel_id)
                vessel = m["vessel"]
                report_type = m["report_type"]

                web_url = item_id = upload_error = None
                if content:
                    web_url, item_id, upload_error = await _upload_report_file(
                        vessel.name if vessel else None, report_type.name if report_type else None,
                        m["period_label"], f.filename or "upload", content, f.content_type)

                _supersede_existing(db, vessel.id if vessel else None, report_type.id if report_type else None,
                                    m["period_year"], m["period_month"])
                row = models.MonthlyReportSubmission(
                    vessel_id=vessel.id if vessel else None,
                    report_type_id=report_type.id if report_type else None,
                    period_year=m["period_year"], period_month=m["period_month"],
                    sharepoint_item_id=item_id, sharepoint_file_url=web_url, filename=f.filename,
                    match_method=m["match_method"], match_confidence=m["match_confidence"],
                    upload_batch_id=batch_id, uploaded_by=x_user_email, status="active",
                )
                db.add(row)
                db.flush()
                result = _submission_dict(row, type_names, vessel_names)
                result["upload_error"] = upload_error
                results.append(result)
            db.commit()
            log.info("Monthly Report upload batch %s: %s file(s) by %s", batch_id, len(results), x_user_email)
            return {"upload_batch_id": batch_id, "items": results}

    # ── Submissions ───────────────────────────────────────────────────────────
    @router.get("/submissions")
    async def list_submissions(
        vessel_id: int | None = Query(default=None),
        report_type_id: int | None = Query(default=None),
        upload_batch_id: str | None = Query(default=None),
        needs_review: bool = Query(default=False),
        period_year: int | None = Query(default=None),
        period_month: int | None = Query(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            q = db.query(models.MonthlyReportSubmission).filter(models.MonthlyReportSubmission.status == "active")
            if vessel_id is not None:
                q = q.filter(models.MonthlyReportSubmission.vessel_id == vessel_id)
            if report_type_id is not None:
                q = q.filter(models.MonthlyReportSubmission.report_type_id == report_type_id)
            if upload_batch_id is not None:
                q = q.filter(models.MonthlyReportSubmission.upload_batch_id == upload_batch_id)
            if period_year is not None:
                q = q.filter(models.MonthlyReportSubmission.period_year == period_year)
            if period_month is not None:
                q = q.filter(models.MonthlyReportSubmission.period_month == period_month)
            rows = q.order_by(models.MonthlyReportSubmission.created_at.desc()).all()
            type_names = {t.id: t.name for t in db.query(models.MonthlyReportType).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            items = [_submission_dict(s, type_names, vessel_names) for s in rows]
            if needs_review:
                items = [i for i in items if i["needs_review"]]
            return {"items": items, "total": len(items)}

    @router.get("/submissions/{submission_id}")
    async def get_submission(
        submission_id: int,
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportSubmission, submission_id)
            if not row:
                raise HTTPException(404, "Submission not found.")
            type_names = {t.id: t.name for t in db.query(models.MonthlyReportType).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            return _submission_dict(row, type_names, vessel_names)

    @router.get("/submissions/{submission_id}/file")
    async def get_submission_file(
        submission_id: int,
        _session: object = Depends(require_session),
    ) -> Response:
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportSubmission, submission_id)
            if not row:
                raise HTTPException(404, "Submission not found.")
            if not row.sharepoint_item_id:
                raise HTTPException(404, "Uploaded file is not available in SharePoint.")
            item_id = row.sharepoint_item_id
            stored_name = row.filename
        content, content_type, sp_name = await _download_report_file(item_id)
        dl_name = (stored_name or sp_name or "report").replace('"', "'")
        return Response(
            content=content,
            media_type=content_type or "application/octet-stream",
            headers={"Content-Disposition": f'inline; filename="{dl_name}"'},
        )

    @router.get("/submissions/{submission_id}/preview")
    async def get_submission_preview(
        submission_id: int,
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportSubmission, submission_id)
            if not row:
                raise HTTPException(404, "Submission not found.")
            if not row.sharepoint_item_id:
                raise HTTPException(404, "Uploaded file is not available in SharePoint.")
            item_id = row.sharepoint_item_id
            filename = row.filename or "report"
        content, content_type, sp_name = await _download_report_file(item_id)
        return _build_submission_preview(content, filename or sp_name, content_type)

    @router.patch("/submissions/{submission_id}")
    async def resolve_submission(
        submission_id: int,
        payload: SubmissionPatch,
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        """Fill in / correct the vessel, report type or period a low-confidence upload was matched to."""
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportSubmission, submission_id)
            if not row:
                raise HTTPException(404, "Submission not found.")
            if payload.vessel_id is not None:
                if not db.get(models.Vessel, payload.vessel_id):
                    raise HTTPException(404, "Vessel not found.")
                row.vessel_id = payload.vessel_id
            if payload.report_type_id is not None:
                if not db.get(models.MonthlyReportType, payload.report_type_id):
                    raise HTTPException(404, "Report type not found.")
                row.report_type_id = payload.report_type_id
            if payload.period_year is not None:
                row.period_year = payload.period_year
            if payload.period_month is not None:
                if not (1 <= payload.period_month <= 12):
                    raise HTTPException(400, "Period month must be between 1 and 12.")
                row.period_month = payload.period_month
            row.match_method = "manual"
            row.match_confidence = "manual" if not (row.vessel_id and row.report_type_id) else "high"
            _supersede_existing(db, row.vessel_id, row.report_type_id, row.period_year, row.period_month,
                               exclude_id=row.id)
            db.commit()
            type_names = {t.id: t.name for t in db.query(models.MonthlyReportType).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            return _submission_dict(row, type_names, vessel_names)

    @router.post("/submissions/{submission_id}/approve")
    async def approve_submission(
        submission_id: int,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        admin_email = require_admin(x_user_email)
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportSubmission, submission_id)
            if not row:
                raise HTTPException(404, "Submission not found.")
            if not (row.vessel_id and row.report_type_id):
                raise HTTPException(400, "Resolve the vessel and report type before approving this submission.")
            row.approval_status = "approved"
            row.approved_by = admin_email
            row.approved_at = datetime.utcnow()
            row.rejection_reason = None
            db.commit()
            type_names = {t.id: t.name for t in db.query(models.MonthlyReportType).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            return _submission_dict(row, type_names, vessel_names)

    @router.post("/submissions/{submission_id}/reject")
    async def reject_submission(
        submission_id: int,
        payload: RejectIn,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        admin_email = require_admin(x_user_email)
        with SessionLocal() as db:
            row = db.get(models.MonthlyReportSubmission, submission_id)
            if not row:
                raise HTTPException(404, "Submission not found.")
            row.approval_status = "rejected"
            row.approved_by = admin_email
            row.approved_at = datetime.utcnow()
            row.rejection_reason = _clean(payload.reason)
            db.commit()
            type_names = {t.id: t.name for t in db.query(models.MonthlyReportType).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            return _submission_dict(row, type_names, vessel_names)

    # ── Status dashboard (per-vessel x per-applicable-type matrix) ─────────────
    @router.get("/status")
    async def status_matrix(
        period: str | None = Query(default=None, description="YYYY-MM; defaults to the current month"),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        today = date.today()
        if period:
            try:
                p_year, p_month = (int(x) for x in period.split("-", 1))
            except ValueError:
                raise HTTPException(400, "period must be in YYYY-MM form.")
        else:
            p_year, p_month = today.year, today.month
        if not (1 <= p_month <= 12):
            raise HTTPException(400, "period must be in YYYY-MM form.")

        with SessionLocal() as db:
            particulars_vessel_ids = [r[0] for r in db.query(models.ShipParticulars.vessel_id).all()]
            vessels = (db.query(models.Vessel).filter(models.Vessel.id.in_(particulars_vessel_ids or [0]))
                      .order_by(func.lower(models.Vessel.name)).all())
            types = db.query(models.MonthlyReportType).filter(models.MonthlyReportType.is_active.is_(True)).all()
            type_by_id = {t.id: t for t in types}
            rules = db.query(models.MonthlyReportApplicability).all()
            submissions = (db.query(models.MonthlyReportSubmission)
                          .filter(models.MonthlyReportSubmission.status == "active",
                                  models.MonthlyReportSubmission.period_year == p_year,
                                  models.MonthlyReportSubmission.period_month == p_month).all())
            by_key: dict[tuple[int, int], models.MonthlyReportSubmission] = {
                (s.vessel_id, s.report_type_id): s for s in submissions if s.vessel_id and s.report_type_id
            }

            rows: list[dict[str, Any]] = []
            received = missing = pending_review = due_soon = not_yet_due = 0
            for v in vessels:
                required_ids = _applicable_report_type_ids(v, rules) & set(type_by_id)
                cells = []
                for type_id in sorted(required_ids, key=lambda tid: type_by_id[tid].name.lower()):
                    rt = type_by_id[type_id]
                    sub = by_key.get((v.id, type_id))
                    if sub and sub.approval_status == "approved":
                        status = "received"
                        received += 1
                    elif sub:
                        status = "pending_review"
                        pending_review += 1
                    else:
                        days_left = (_due_date(p_year, p_month, rt.due_day) - today).days
                        if days_left < 0:
                            status = "missing"
                            missing += 1
                        elif days_left <= DUE_SOON_DAYS:
                            status = "due_soon"
                            due_soon += 1
                        else:
                            status = "not_yet_due"
                            not_yet_due += 1
                    cells.append({
                        "report_type_id": type_id, "report_type_name": rt.name, "status": status,
                        "submission_id": sub.id if sub else None,
                    })
                rows.append({
                    "vessel_id": v.id, "name": v.name, "vessel_type": v.vessel_type,
                    "required": len(required_ids), "cells": cells,
                    "missing": sum(1 for c in cells if c["status"] == "missing"),
                })

            gaps = sorted((r for r in rows if r["missing"]), key=lambda r: (-r["missing"], r["name"]))

        return {
            "period": f"{p_year:04d}-{p_month:02d}", "period_label": month_label(p_year, p_month),
            "kpis": {
                "vessels": len(vessels), "received": received, "pending_review": pending_review,
                "missing": missing, "due_soon": due_soon, "not_yet_due": not_yet_due,
            },
            "by_vessel": rows, "gaps": gaps[:10],
        }

    return router
