#!/usr/bin/env python3
"""Undo scripts/inject_fleet_master_data.py: remove the demo vessels it created,
and the Certificate Master / Monthly Report Master entries it created -- but
only the master-type entries, and only if nothing else in the fleet still uses
them (those types apply to *all* ships, not just the demo ones, so another
vessel may have since created a real certificate/report submission against
one).

Run this on the same machine/venv as the app (direct DB + Graph access, no
HTTP/auth needed) -- same way inject_fleet_master_data.py was run. Deleting a
vessel also deletes its SharePoint ship folder (moved to the SharePoint
Recycle Bin, same as the app's own "Delete Vessel" action) and, via DB
cascade, its certificates, monthly report submissions, and folder rows.

Edit VESSEL_NAMES / CERTIFICATE_MASTER_NAMES / MONTHLY_REPORT_TYPE_NAMES below
if they were changed from inject_fleet_master_data.py's defaults before it was
run.

Usage (from the backend folder, with the venv active):
    python scripts/remove_fleet_master_data.py            # dry run
    python scripts/remove_fleet_master_data.py --apply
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

from app.db import models  # noqa: E402
from app.db.base import SessionLocal  # noqa: E402
from app.services import get_backend  # noqa: E402

REQUESTED_BY = "demo-seed-cleanup@ozellar.local"

# Must match scripts/inject_fleet_master_data.py's values (edit if that script
# was run with different names).
VESSEL_NAMES = ["Vessel 1", "Vessel 2", "Vessel 3"]
CERTIFICATE_MASTER_NAMES = ["Demo Class Certificate"]
MONTHLY_REPORT_TYPE_NAMES = ["Fuel Consumption Report", "Crew List Report"]


async def remove_vessels(apply: bool) -> None:
    print("== Ship Register")
    backend = get_backend()
    for name in VESSEL_NAMES:
        with SessionLocal() as db:
            vessel = db.query(models.Vessel).filter(func.lower(models.Vessel.name) == name.lower()).first()
        if not vessel:
            print(f"  SKIP  {name} (not found)")
            continue
        print(f"  {'DELETE' if apply else 'WOULD DELETE'}  {name}  (id={vessel.id})")
        if not apply:
            continue
        result = await backend.delete_vessel(
            str(vessel.id), requesting_email=REQUESTED_BY,
            requesting_name="demo-seed cleanup", reason="Removing seeded demo data",
        )
        status = "OK" if result.get("deleted") else "FAILED"
        print(f"        -> {status}: {result.get('message')}")


def remove_certificate_master(db, apply: bool) -> None:
    print("== Certificate Master")
    for name in CERTIFICATE_MASTER_NAMES:
        m = db.query(models.CertificateMaster).filter(func.lower(models.CertificateMaster.name) == name.lower()).first()
        if not m:
            print(f"  SKIP  {name} (not found)")
            continue
        in_use = db.query(models.Certificate).filter_by(certificate_master_id=m.id).count()
        if in_use:
            print(f"  KEEP  {name}: still used by {in_use} certificate(s) elsewhere in the fleet -- not deleting")
            continue
        print(f"  {'DELETE' if apply else 'WOULD DELETE'}  {name}  (id={m.id})")
        if apply:
            db.delete(m)  # CertificateApplicability rows cascade automatically


def remove_monthly_report_types(db, apply: bool) -> None:
    print("== Monthly Report Master")
    for name in MONTHLY_REPORT_TYPE_NAMES:
        t = db.query(models.MonthlyReportType).filter(func.lower(models.MonthlyReportType.name) == name.lower()).first()
        if not t:
            print(f"  SKIP  {name} (not found)")
            continue
        in_use = db.query(models.MonthlyReportSubmission).filter_by(report_type_id=t.id).count()
        if in_use:
            print(f"  KEEP  {name}: still used by {in_use} submission(s) elsewhere in the fleet -- not deleting")
            continue
        print(f"  {'DELETE' if apply else 'WOULD DELETE'}  {name}  (id={t.id})")
        if apply:
            db.delete(t)  # MonthlyReportApplicability rows cascade automatically


async def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--apply", action="store_true", help="delete (default is a dry run)")
    args = ap.parse_args()

    # Vessels first: deleting them cascades away any Certificate /
    # MonthlyReportSubmission rows tied to them, so the in-use checks below
    # see an accurate count of what (if anything) else still depends on the
    # master-type rows before deciding whether to remove those too.
    await remove_vessels(args.apply)

    print()
    with SessionLocal() as db:
        remove_certificate_master(db, args.apply)
        remove_monthly_report_types(db, args.apply)
        if args.apply:
            db.commit()
        else:
            db.rollback()

    print()
    print("Deleted." if args.apply else "DRY RUN - nothing was deleted. Add --apply to delete.")


if __name__ == "__main__":
    asyncio.run(main())
