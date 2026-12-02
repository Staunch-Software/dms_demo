#!/usr/bin/env python3
"""Register the real 7-ship demo fleet (pulled from the local dev database on
2026-12-02) via the normal Ship Register creation path -- same as "Add Ship"
in the app, which also creates each ship's real SharePoint folder under
Ozellar Docs/SHIP/<ship>.

A ship that already exists (matched by name) is left alone -- never
duplicated or overwritten -- so this script is safe to re-run.

Run this on the same machine/venv as the app (direct DB + Graph access, no
HTTP/auth needed) -- same way the other inject_*/remove_*.py scripts here
were run.

Usage (from the backend folder, with the venv active):
    python scripts/inject_fleet_vessels.py            # dry run
    python scripts/inject_fleet_vessels.py --apply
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
from app.services import get_backend  # noqa: E402

SEED_BY = "demo-seed@ozellar.local"

# The SharePoint site key new vessel folders are created under -- must be a
# site Settings.load_site_config() can actually resolve: either a dedicated
# <KEY>_* env block, or a row in the site_configurations DB table. Neither
# exists for arbitrary names like "demodms" on a fresh deployment -- "local"
# (settings.active_site) is the one guaranteed to work, since it's exactly
# this deployment's own LOCAL_* .env block. Check `settings.active_site` if
# this deployment uses something else.
SITE_KEY = "local"

# name, IMO, vessel type
SHIPS = [
    ("Opal Pioneer", "9482134", "Bulk Carrier"),
    ("Black Fulmar", "9371543", "Chemical Tanker"),
    ("Bright Haven", "9371660", "Chemical Tanker"),
    ("Cedar Bluff", "9523108", "Reefer Carrier"),
    ("Pearl Bridge", "9440277", "Reefer Carrier"),
    ("Aegean Sprite", "9615389", "Container Ship"),
    ("Pelican Harbour", "9615406", "Container Ship"),
]


async def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--apply", action="store_true", help="save (default is a dry run)")
    args = ap.parse_args()

    backend = get_backend()
    print("== Ship Register")
    for name, imo, vtype in SHIPS:
        with SessionLocal() as db:
            vessel = db.query(models.Vessel).filter(func.lower(models.Vessel.name) == name.lower()).first()

        if vessel and vessel.is_provisioned:
            print(f"  KEEP  {name} (already registered + provisioned, id={vessel.id})")
            continue

        if vessel and not vessel.is_provisioned:
            # Leftover from a run where folder creation silently failed (e.g.
            # an unresolvable site_key) -- the DB row exists but there's no
            # real SharePoint folder behind it. Remove it so we can create it
            # properly instead of leaving a half-created vessel around.
            print(f"  {'REMOVE' if args.apply else 'WOULD REMOVE'}  {name} (id={vessel.id}, never got a real folder)")
            if args.apply:
                await backend.delete_vessel(str(vessel.id), requesting_email=SEED_BY, requesting_name="demo-seed cleanup")

        if not args.apply:
            print(f"  WOULD CREATE  {name}  IMO {imo}  ({vtype})")
            continue

        print(f"  CREATE  {name}  IMO {imo}  ({vtype})")
        payload = sr.RegisterCreateIn(name=name, imo=imo, vessel_type=vtype, site_key=SITE_KEY)
        vessel_id = await sr._create_vessel(name, imo, payload, SEED_BY)  # noqa: SLF001
        sr._save_register(vessel_id, payload, SEED_BY)  # noqa: SLF001

        # Verify what actually happened instead of assuming success.
        with SessionLocal() as db:
            created = db.query(models.Vessel).filter_by(id=vessel_id).one()
            if created.is_provisioned and created.vessel_folder_path:
                print(f"        -> OK: id={vessel_id}, folder='{created.vessel_folder_path}'")
            else:
                print(f"        -> WARNING: id={vessel_id} created but NOT provisioned "
                      f"(is_provisioned={created.is_provisioned}, folder_path={created.vessel_folder_path!r})")

    print()
    print("Saved." if args.apply else "DRY RUN - nothing was saved. Add --apply to save.")


if __name__ == "__main__":
    asyncio.run(main())
