#!/usr/bin/env python3
"""Seed Certificate Master and Monthly Report Master with the real fleet-wide
master data (pulled from the local dev database on 2026-12-02) -- no vessels,
no SharePoint folders, just the two master-data catalogs.

Each entry is matched by name and left alone (not duplicated or overwritten)
if one with that name already exists, so this script is safe to re-run.

Run this on the same machine/venv as the app (direct DB access, no HTTP/auth
needed) -- same way inject_fleet_master_data.py / remove_fleet_master_data.py
were run.

Usage (from the backend folder, with the venv active):
    python scripts/inject_master_data.py            # dry run
    python scripts/inject_master_data.py --apply
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

backend_dir = Path(__file__).resolve().parent.parent
if str(backend_dir) not in sys.path:
    sys.path.insert(0, str(backend_dir))

from app.db import models  # noqa: E402
from app.db.base import SessionLocal  # noqa: E402

# ---------------------------------------------------------------------------
# Certificate Master -- all scope="all_ships" (applies fleet-wide).
# ---------------------------------------------------------------------------
CERTIFICATE_MASTER = [
    {"name": "SAFETY MANAGEMENT CERTIFICATE (SMC)", "category": "Safety",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "INTERNATIONAL SHIP SECURITY CERTIFICATE (ISSC)", "category": "Security",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "CARGO SHIP SAFETY EQUIPMENT CERTIFICATE", "category": "Safety",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "INTERNATIONAL TONNAGE CERTIFICATE (1969)", "category": "Statutory",
     "is_mandatory": True, "default_validity_years": None, "no_expiry": True},
    {"name": "INTERNATIONAL OIL POLLUTION PREVENTION CERTIFICATE (IOPP)", "category": "Environment",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "MARITIME LABOUR CERTIFICATE (MLC)", "category": "Crew/Labour",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "CERTIFICATE OF CLASS (HULL & MACHINERY)", "category": "Class",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "INTERNATIONAL LOAD LINE CERTIFICATE", "category": "Statutory",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "CERTIFICATE OF REGISTRY", "category": "Statutory",
     "is_mandatory": True, "default_validity_years": None, "no_expiry": True},
    {"name": "INTERNATIONAL AIR POLLUTION PREVENTION CERTIFICATE (IAPP)", "category": "Environment",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "INTERNATIONAL BALLAST WATER MANAGEMENT CERTIFICATE (BWMC)", "category": "Environment",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "MINIMUM SAFE MANNING DOCUMENT (MSMD)", "category": "Crew/Manning",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
    {"name": "STATEMENT OF FACT", "category": "Other",
     "is_mandatory": True, "default_validity_years": None, "no_expiry": True},
    {"name": "CARGO SHIP SAFETY RADIO CERTIFICATE", "category": "Safety",
     "is_mandatory": True, "default_validity_years": 5, "no_expiry": False},
]

# ---------------------------------------------------------------------------
# Monthly Report Master -- all scope="all_ships" (applies fleet-wide).
# ---------------------------------------------------------------------------
MONTHLY_REPORT_TYPES = [
    {"name": "Fuel Consumption Report", "due_day": 10, "keywords": "fuel,consumption,bunker,foc"},
    {"name": "Crew List Report", "due_day": 5, "keywords": "crew,list,manning"},
    {"name": "Noon / Position Report Summary", "due_day": 5, "keywords": "noon,position,voyage summary"},
    {"name": "Planned Maintenance Report", "due_day": 10, "keywords": "pms,maintenance,planned maintenance"},
    {"name": "Provisions & Stores Report", "due_day": 10, "keywords": "provisions,stores,victualling"},
    {"name": "Oil Record Book Summary", "due_day": 10, "keywords": "orb,oil record,oil record book"},
    {"name": "Garbage Record Summary", "due_day": 10, "keywords": "garbage,grb,garbage record"},
    {"name": "Safety Drill Report", "due_day": 10, "keywords": "drill,fire drill,boat drill,abandon ship"},
    {"name": "Overtime / Payroll Report", "due_day": 7, "keywords": "overtime,payroll,wages"},
    {"name": "Bunker Survey Report", "due_day": 10, "keywords": "bunker survey,rob,remaining on board"},
]


def seed_certificate_master(db, apply: bool) -> None:
    print("== Certificate Master")
    existing = {m.name.lower() for m in db.query(models.CertificateMaster).all()}
    for row in CERTIFICATE_MASTER:
        if row["name"].lower() in existing:
            print(f"  KEEP  {row['name']} (already exists)")
            continue
        print(f"  {'NEW' if apply else 'WOULD ADD'}  {row['name']}")
        if not apply:
            continue
        m = models.CertificateMaster(
            name=row["name"], category=row["category"], is_mandatory=row["is_mandatory"],
            default_validity_years=row["default_validity_years"], default_validity_months=None,
            no_expiry=row["no_expiry"], enable_email_automation=False,
        )
        db.add(m)
        db.flush()
        db.add(models.CertificateApplicability(
            certificate_master_id=m.id, scope="all_ships", is_required=row["is_mandatory"],
        ))


def seed_monthly_report_types(db, apply: bool) -> None:
    print("== Monthly Report Master")
    existing = {t.name.lower() for t in db.query(models.MonthlyReportType).all()}
    for row in MONTHLY_REPORT_TYPES:
        if row["name"].lower() in existing:
            print(f"  KEEP  {row['name']} (already exists)")
            continue
        print(f"  {'NEW' if apply else 'WOULD ADD'}  {row['name']}")
        if not apply:
            continue
        t = models.MonthlyReportType(
            name=row["name"], due_day=row["due_day"], keywords=row["keywords"], is_active=True,
        )
        db.add(t)
        db.flush()
        db.add(models.MonthlyReportApplicability(report_type_id=t.id, scope="all_ships"))


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--apply", action="store_true", help="save (default is a dry run)")
    args = ap.parse_args()

    with SessionLocal() as db:
        seed_certificate_master(db, args.apply)
        print()
        seed_monthly_report_types(db, args.apply)
        if args.apply:
            db.commit()
        else:
            db.rollback()

    print()
    print("Saved." if args.apply else "DRY RUN - nothing was saved. Add --apply to save.")


if __name__ == "__main__":
    main()
