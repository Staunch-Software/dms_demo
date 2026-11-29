#!/usr/bin/env python3
"""Seed a fresh deployment with baseline master data: Certificate Master,
Monthly Report Master, and the Ship Register (vessels).

Run this once against a freshly deployed backend (same machine/venv as the
app, not over HTTP) to populate the three modules so the app isn't empty on
first use. It does NOT upload any certificate, service agreement, or monthly
report files — those are uploaded by hand afterwards through the app itself.

Edit the lists below before running:
  - VESSEL_NAMES: the ships to register (just names; everything else in the
    Ship Register can be filled in later from the app).
  - SITE_KEY: the SharePoint site key new vessel folders are created under
    (must match a site already configured in this deployment's .env /
    Site Management — check `GET /api/documents/sites` if unsure).
  - CERTIFICATE_MASTER / MONTHLY_REPORT_TYPES: the master lists to seed.
    Each is matched by name and left alone (not duplicated or overwritten)
    if a type with that name already exists, so this script is safe to
    re-run after adding more vessels later.

Usage (from the backend folder, with the venv active):
    python scripts/inject_fleet_master_data.py            # dry run
    python scripts/inject_fleet_master_data.py --apply
"""
from __future__ import annotations

import argparse
import asyncio
import sys
from pathlib import Path

backend_dir = Path(__file__).resolve().parent.parent
if str(backend_dir) not in sys.path:
    sys.path.insert(0, str(backend_dir))

from sqlalchemy import func  # noqa: E402

from app import ship_register_api as sr  # noqa: E402
from app.db import models  # noqa: E402
from app.db.base import SessionLocal  # noqa: E402

SEED_BY = "demo-seed@ozellar.local"

# ---------------------------------------------------------------------------
# Edit these before running.
# ---------------------------------------------------------------------------

# Vessels to register. Replace with the real fleet names for this deployment.
VESSEL_NAMES = ["Vessel 1", "Vessel 2", "Vessel 3", "Vessel 4"]

# The SharePoint site key new vessel folders are created under. Must already
# be configured (an .env site block, or a site registered in Site
# Management) — this script does not create sites.
SITE_KEY = "demodms"

# Certificate Master types to ensure exist. "ship_types": [] means the rule
# applies to all ships; give specific ship type names (e.g. ["Oil Tanker"])
# to scope it instead.
CERTIFICATE_MASTER = [
    {
        "name": "Demo Class Certificate",
        "category": "Class",
        "is_mandatory": True,
        "default_validity_years": 5,
        "default_validity_months": None,
        "no_expiry": False,
        "ship_types": [],
    },
]

# Monthly Report Master types to ensure exist. "due_day" is the day of the
# FOLLOWING month a report is considered due by. "keywords" are comma
# separated aliases used to auto-match an uploaded file's report type.
MONTHLY_REPORT_TYPES = [
    {
        "name": "Fuel Consumption Report",
        "due_day": 10,
        "keywords": "fuel,consumption,bunker,foc",
        "ship_types": [],
    },
    {
        "name": "Crew List Report",
        "due_day": 5,
        "keywords": "crew,list,manning",
        "ship_types": [],
    },
]

# ---------------------------------------------------------------------------


def seed_certificate_master(db) -> None:
    print("== Certificate Master")
    existing = {m.name.lower() for m in db.query(models.CertificateMaster).all()}
    for row in CERTIFICATE_MASTER:
        if row["name"].lower() in existing:
            print(f"  KEEP  {row['name']} (already exists)")
            continue
        m = models.CertificateMaster(
            name=row["name"], category=row["category"], is_mandatory=row["is_mandatory"],
            default_validity_years=row["default_validity_years"],
            default_validity_months=row["default_validity_months"],
            no_expiry=row["no_expiry"], enable_email_automation=False,
        )
        db.add(m)
        db.flush()
        if row["ship_types"]:
            for st in row["ship_types"]:
                db.add(models.CertificateApplicability(
                    certificate_master_id=m.id, scope="ship_type", ship_type=st,
                    is_required=row["is_mandatory"],
                ))
        else:
            db.add(models.CertificateApplicability(
                certificate_master_id=m.id, scope="all_ships", is_required=row["is_mandatory"],
            ))
        print(f"  NEW   {row['name']}")


def seed_monthly_report_types(db) -> None:
    print("== Monthly Report Master")
    existing = {t.name.lower() for t in db.query(models.MonthlyReportType).all()}
    for row in MONTHLY_REPORT_TYPES:
        if row["name"].lower() in existing:
            print(f"  KEEP  {row['name']} (already exists)")
            continue
        t = models.MonthlyReportType(
            name=row["name"], due_day=row["due_day"], keywords=row["keywords"], is_active=True,
        )
        db.add(t)
        db.flush()
        if row["ship_types"]:
            for st in row["ship_types"]:
                db.add(models.MonthlyReportApplicability(report_type_id=t.id, scope="ship_type", ship_type=st))
        else:
            db.add(models.MonthlyReportApplicability(report_type_id=t.id, scope="all_ships"))
        print(f"  NEW   {row['name']}")


async def seed_vessels(apply: bool) -> None:
    print("== Ship Register")
    for name in VESSEL_NAMES:
        with SessionLocal() as db:
            vessel = db.query(models.Vessel).filter(func.lower(models.Vessel.name) == name.lower()).first()
        if vessel:
            print(f"  KEEP  {name} (already registered, id={vessel.id})")
            continue
        print(f"  {'CREATE' if apply else 'WOULD CREATE'}  {name}")
        if not apply:
            continue
        payload = sr.RegisterCreateIn(name=name, site_key=SITE_KEY)
        vessel_id = await sr._create_vessel(name, None, payload, SEED_BY)  # noqa: SLF001
        sr._save_register(vessel_id, payload, SEED_BY)  # noqa: SLF001
        print(f"        -> created id={vessel_id}, folder provisioned under '{SITE_KEY}'")


async def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--apply", action="store_true", help="save (default is a dry run)")
    args = ap.parse_args()

    with SessionLocal() as db:
        seed_certificate_master(db)
        seed_monthly_report_types(db)
        if args.apply:
            db.commit()
        else:
            db.rollback()

    print()
    await seed_vessels(args.apply)

    print()
    print("Saved." if args.apply else "DRY RUN - nothing was saved. Add --apply to save.")


if __name__ == "__main__":
    asyncio.run(main())
