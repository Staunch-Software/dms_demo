"""Mandatory documents per vessel: which document names/categories are required, and
whether each one has actually been uploaded.

Mirrors the Certificate Master / Certificate Applicability shape (3-way scope: all_ships /
ship_type / vessel) but with no submission table - a required document is "held" purely by
matching a vessel's current SharePoint filenames against the master's name or one of its
comma-separated keyword aliases (same rule app/services/monthly_report_matcher.py uses for
Monthly Reports). That keeps re-uploads and duplicate matches a non-issue: they just both
count as the requirement being satisfied.
"""
from __future__ import annotations

from ..db import models


def _ship_type_matches(rule_type: str | None, vessel_type: str | None) -> bool:
    """Exact (case-insensitive) match. A ship with no type never matches."""
    a = (rule_type or "").strip().lower()
    b = (vessel_type or "").strip().lower()
    return bool(a) and a == b


def _aliases(master: models.RequiredDocumentMaster) -> list[str]:
    names = [master.name.strip().lower()]
    names += [k.strip().lower() for k in (master.keywords or "").split(",") if k.strip()]
    return [n for n in names if len(n) >= 3]


def file_matches(filename: str, master: models.RequiredDocumentMaster) -> bool:
    f = (filename or "").lower()
    return any(alias in f for alias in _aliases(master))


def required_document_counts(
    vessels: list[models.Vessel],
    masters: list[models.RequiredDocumentMaster],
    rules: list[models.RequiredDocumentApplicability],
    filenames_by_vessel_id: dict[int, list[str]],
) -> dict[int, dict[str, int]]:
    """Per vessel: required documents uploaded / required ("14 of 15").

    Required = RequiredDocumentMaster entries with a required rule that applies to the ship
    (all ships, its ship type, or the vessel itself) - same rule as Certificate Applicability.
    Held = at least one of the vessel's current filenames matches that master's name/keywords.
    """
    active_masters = [m for m in masters if m.is_active]
    out: dict[int, dict[str, int]] = {}
    for v in vessels:
        v_type = (v.vessel_type or "").strip().lower()
        files = filenames_by_vessel_id.get(v.id, [])
        total = held = 0
        for m in active_masters:
            applying = [r for r in rules if r.required_document_master_id == m.id and (
                r.scope == "all_ships"
                or (r.scope == "ship_type" and _ship_type_matches(r.ship_type, v_type))
                or (r.scope == "vessel" and r.vessel_id == v.id))]
            if not any(r.is_required for r in applying):
                continue
            total += 1
            if any(file_matches(fn, m) for fn in files):
                held += 1
        out[v.id] = {"required_docs_held": held, "required_docs_total": total}
    return out
