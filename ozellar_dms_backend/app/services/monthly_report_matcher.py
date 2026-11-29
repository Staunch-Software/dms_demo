"""Matches an uploaded file to a vessel, a monthly report type, and a reporting period.

Reuses existing pieces rather than reimplementing them: `extract_text` (app.ocr.extract, handles
PDF/OCR/docx/xlsx/plain text - monthly reports are commonly Excel/Word, not just PDFs) and
`match_vessel` (app.services.certificate_extractor, filename/IMO/text matching against the Vessel
list already used for certificates). Report-type matching and period detection are new, small, and
mirror the same filename-first-then-content approach.
"""
from __future__ import annotations

import re
from datetime import date
from typing import Any

from ..db import models
from ..ocr.dates import month_label, parse_month
from ..ocr.extract import extract_text
from .certificate_extractor import match_vessel

# "2026-03", "2026_03", "2026 03", "03-2026" etc. in a filename.
_PERIOD_YM = re.compile(r"(20\d{2})[\-_\. ]?(0[1-9]|1[0-2])\b")
_PERIOD_MY = re.compile(r"\b(0[1-9]|1[0-2])[\-_\. ](20\d{2})\b")


def _period_from_filename(filename: str) -> tuple[int, int] | None:
    name = filename or ""
    m = _PERIOD_YM.search(name)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = _PERIOD_MY.search(name)
    if m:
        return int(m.group(2)), int(m.group(1))
    return None


def detect_period(filename: str, text: str) -> tuple[tuple[int, int] | None, bool]:
    """Return ((year, month) or None, found_in_filename)."""
    found = _period_from_filename(filename)
    if found:
        return found, True
    return parse_month(text or ""), False


def match_report_type(text: str, filename: str,
                      types: list[models.MonthlyReportType]) -> tuple[models.MonthlyReportType | None, float]:
    """Match extracted text/filename against active MonthlyReportType names + keyword aliases."""
    if not types:
        return None, 0.0
    f_lower = (filename or "").lower()
    header = f"{filename}\n{(text or '')[:1500]}".lower()
    body = (text or "")[:4000].lower()

    best: models.MonthlyReportType | None = None
    best_score = 0.0
    for t in types:
        aliases = [t.name.strip().lower()] + [
            k.strip().lower() for k in (t.keywords or "").split(",") if k.strip()
        ]
        score = 0.0
        for alias in aliases:
            if not alias or len(alias) < 3:
                continue
            if alias in f_lower:
                score = max(score, 0.95)
            elif alias in header:
                score = max(score, 0.85)
            elif alias in body:
                score = max(score, 0.65)
        if score > best_score:
            best_score, best = score, t
    if best_score < 0.6:
        return None, best_score
    return best, best_score


def match_file(file_bytes: bytes, filename: str, content_type: str, vessels: list[models.Vessel],
              types: list[models.MonthlyReportType], vessel_id_hint: int | None = None) -> dict[str, Any]:
    """Match one uploaded file to a vessel, report type and reporting period.

    Returns a plain dict (not an ORM row) so the caller decides what to persist. `vessel` /
    `report_type` are the matched ORM rows (or None - the caller surfaces that for manual review).
    """
    try:
        text = extract_text(file_bytes, filename, content_type or "")
    except Exception:
        text = ""
    text_empty = not (text and text.strip())

    vessel, vessel_conf, _detected_name = match_vessel(text, vessels, filename)
    if not vessel and vessel_id_hint:
        vessel = next((v for v in vessels if v.id == vessel_id_hint), None)
        vessel_conf = 0.5 if vessel else 0.0

    report_type, type_conf = match_report_type(text, filename, types)

    period, period_from_filename = detect_period(filename, text)
    period_confident = period is not None
    if period is None:
        today = date.today()
        period = (today.year, today.month)

    if not text_empty:
        match_method = "content"
    elif period_from_filename or (vessel is not None and vessel_conf >= 0.8) or (report_type is not None and type_conf >= 0.8):
        match_method = "filename"
    else:
        match_method = "manual"

    if vessel is not None and vessel_conf >= 0.8 and report_type is not None and type_conf >= 0.75 and period_confident:
        confidence = "high"
    elif vessel is not None or report_type is not None:
        confidence = "low"
    else:
        confidence = "manual"

    return {
        "vessel": vessel, "vessel_confidence": vessel_conf,
        "report_type": report_type, "report_type_confidence": type_conf,
        "period_year": period[0], "period_month": period[1], "period_confident": period_confident,
        "period_label": month_label(period[0], period[1]),
        "match_method": match_method, "match_confidence": confidence, "text_empty": text_empty,
    }
