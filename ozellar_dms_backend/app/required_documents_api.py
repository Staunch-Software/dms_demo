"""REST API for the mandatory-documents-per-vessel checklist.

Mirrors the Certificate Master / Certificate Applicability shape: a master list of required
document *names* (admin managed, each with a Tag Configuration category and optional filename
keyword aliases), and admin-configured *applicability* rules deciding which documents are
required for which vessels (all ships / a ship type / one vessel).

There is deliberately no upload/submission endpoint here: uploads already go straight to
SharePoint via Graph (see frontend CLAUDE.md), so "held" is computed live by matching a
vessel's current filenames against the master list - see app/services/required_documents.py,
which ship_register_api.py and main.py's dashboard vessel-summary both call directly for their
own "N of M" figures.

  GET    /api/required-documents/types            all required documents (?include_inactive=true)
  POST   /api/required-documents/types             add one                               (admin)
  PATCH  /api/required-documents/types/{id}        rename / edit category/keywords / activate (admin)
  GET    /api/required-documents/applicability     applicability rules (+ document name)
  POST   /api/required-documents/mapping           save applicability rules for one or more documents (admin)

Everyone signed in can read; master-data edits are admin only (same ADMIN_EMAILS allow-list as
Ship Register, Certificates and Monthly Reports).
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


class RequiredDocumentIn(BaseModel):
    name: str
    category: str | None = None
    keywords: str | None = None


class RequiredDocumentPatch(BaseModel):
    name: str | None = None
    category: str | None = None
    keywords: str | None = None
    is_active: bool | None = None


class MappingRuleIn(BaseModel):
    required_document_master_id: int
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


def _doc_dict(m: models.RequiredDocumentMaster) -> dict[str, Any]:
    return {
        "id": m.id, "name": m.name, "category": m.category, "keywords": m.keywords,
        "is_active": m.is_active, "sort_order": m.sort_order,
    }


def _rule_dict(r: models.RequiredDocumentApplicability, doc_names: dict[int, str],
               vessel_names: dict[int, str]) -> dict[str, Any]:
    return {
        "id": r.id, "required_document_master_id": r.required_document_master_id,
        "document_name": doc_names.get(r.required_document_master_id),
        "scope": r.scope, "ship_type": r.ship_type, "vessel_id": r.vessel_id,
        "vessel_name": vessel_names.get(r.vessel_id) if r.vessel_id else None,
        "is_required": r.is_required,
    }


def build_required_documents_router(require_session: Callable, require_admin: Callable) -> APIRouter:
    router = APIRouter(prefix="/api/required-documents", tags=["required-documents"])

    # ── Required Documents (master data) ────────────────────────────────────
    @router.get("/types")
    async def list_types(
        include_inactive: bool = Query(default=False),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            q = db.query(models.RequiredDocumentMaster)
            if not include_inactive:
                q = q.filter(models.RequiredDocumentMaster.is_active.is_(True))
            rows = q.order_by(models.RequiredDocumentMaster.sort_order, func.lower(models.RequiredDocumentMaster.name)).all()
            return {"items": [_doc_dict(m) for m in rows]}

    @router.post("/types")
    async def add_type(
        payload: RequiredDocumentIn,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        require_admin(x_user_email)
        name = _clean(payload.name)
        if not name:
            raise HTTPException(400, "Document name is required.")
        with SessionLocal() as db:
            existing = db.query(models.RequiredDocumentMaster).filter(
                func.lower(models.RequiredDocumentMaster.name) == name.lower()).first()
            if existing:
                if existing.is_active:
                    raise HTTPException(409, f"'{existing.name}' is already in the list.")
                existing.is_active = True
                existing.category = _clean(payload.category) or existing.category
                existing.keywords = _clean(payload.keywords) or existing.keywords
                db.commit()
                return _doc_dict(existing)
            row = models.RequiredDocumentMaster(
                name=name, category=_clean(payload.category), keywords=_clean(payload.keywords), is_active=True,
            )
            db.add(row)
            db.commit()
            return _doc_dict(row)

    @router.patch("/types/{doc_id}")
    async def update_type(
        doc_id: int,
        payload: RequiredDocumentPatch,
        x_user_email: str | None = Header(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        require_admin(x_user_email)
        with SessionLocal() as db:
            row = db.get(models.RequiredDocumentMaster, doc_id)
            if not row:
                raise HTTPException(404, "Required document not found.")
            if payload.name is not None:
                name = _clean(payload.name)
                if not name:
                    raise HTTPException(400, "Document name is required.")
                clash = db.query(models.RequiredDocumentMaster).filter(
                    func.lower(models.RequiredDocumentMaster.name) == name.lower(),
                    models.RequiredDocumentMaster.id != doc_id).first()
                if clash:
                    raise HTTPException(409, f"'{clash.name}' is already in the list.")
                row.name = name
            if payload.category is not None:
                row.category = _clean(payload.category)
            if payload.keywords is not None:
                row.keywords = _clean(payload.keywords)
            if payload.is_active is not None:
                row.is_active = payload.is_active
            db.commit()
            return _doc_dict(row)

    # ── Applicability (admin mapping) ───────────────────────────────────────
    @router.get("/applicability")
    async def list_applicability(
        required_document_master_id: int | None = Query(default=None),
        vessel_id: int | None = Query(default=None),
        _session: object = Depends(require_session),
    ) -> dict[str, Any]:
        with SessionLocal() as db:
            q = db.query(models.RequiredDocumentApplicability)
            if required_document_master_id is not None:
                q = q.filter(models.RequiredDocumentApplicability.required_document_master_id == required_document_master_id)
            if vessel_id is not None:
                q = q.filter(models.RequiredDocumentApplicability.vessel_id == vessel_id)
            rules = q.order_by(models.RequiredDocumentApplicability.id).all()
            doc_names = {m.id: m.name for m in db.query(models.RequiredDocumentMaster).all()}
            vessel_names = {v.id: v.name for v in db.query(models.Vessel).all()}
            return {"items": [_rule_dict(r, doc_names, vessel_names) for r in rules]}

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
            # Only the rules named in the payload are replaced; rules for other ship types /
            # vessels of the same document are left alone (same approach as Certificate Applicability).
            for r in payload.rules:
                q = db.query(models.RequiredDocumentApplicability).filter(
                    models.RequiredDocumentApplicability.required_document_master_id == r.required_document_master_id,
                    models.RequiredDocumentApplicability.scope == r.scope,
                )
                if r.scope == "ship_type":
                    q = q.filter(func.lower(models.RequiredDocumentApplicability.ship_type) == (r.ship_type or "").strip().lower())
                elif r.scope == "vessel":
                    q = q.filter(models.RequiredDocumentApplicability.vessel_id == r.vessel_id)
                q.delete(synchronize_session=False)
                if r.remove:
                    continue
                db.add(models.RequiredDocumentApplicability(
                    required_document_master_id=r.required_document_master_id, scope=r.scope,
                    ship_type=_clean(r.ship_type), vessel_id=r.vessel_id, is_required=r.is_required,
                ))
            db.commit()
            log.info("Required Document mapping saved (%s rules) by %s", len(payload.rules), admin_email)
            return {"status": "ok", "saved_rules": len(payload.rules), "updated_by": admin_email}

    return router
