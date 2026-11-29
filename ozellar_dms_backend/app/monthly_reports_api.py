"""REST API for Monthly Reports: recurring per-vessel report tracking.

Mirrors the Certificate Master / Certificate Applicability shape: a master list of report *types*
(admin managed), and admin-configured *applicability* rules deciding which types apply to which
vessels (all ships / a ship type / one vessel). A future `monthly_report_submission` row records an
actual uploaded file matched to a (vessel, report type, period) - the upload + auto-matching pipeline
and the status/dashboard view are not part of this first cut; this module only covers configuration:

  GET    /api/monthly-reports/types                 all report types (?include_inactive=true for all)
  POST   /api/monthly-reports/types                 add a type                              (admin)
  PATCH  /api/monthly-reports/types/{id}             rename / activate / edit due_day, keywords (admin)
  GET    /api/monthly-reports/applicability          all applicability rules (+ report type name)
  POST   /api/monthly-reports/mapping                save applicability rules for one or more types (admin)

Everyone signed in can read; writes are admin only (same ADMIN_EMAILS allow-list as Ship Register
and Certificates).
"""
from __future__ import annotations

import logging
import re
from typing import Any, Callable

from fastapi import APIRouter, Depends, Header, HTTPException, Query
from pydantic import BaseModel
from sqlalchemy import func

from .db import models
from .db.base import SessionLocal

log = logging.getLogger(__name__)

SCOPES = ("all_ships", "ship_type", "vessel")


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

    return router
