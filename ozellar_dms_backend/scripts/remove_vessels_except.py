#!/usr/bin/env python3
"""Delete every vessel EXCEPT the ones named in KEEP_NAMES, via the normal
delete-vessel path (same as the app's own "Delete Vessel" action): moves
each vessel's SharePoint ship folder to the Recycle Bin (if one still
exists) and removes the Vessel row + its cascaded Certificate/Monthly
Report Submission/Folder rows from Postgres.

Run this on the same machine/venv as the app (direct DB + Graph access, no
HTTP/auth needed) -- same way the other scripts in this folder were run.

Usage (from the backend folder, with the venv active):
    python scripts/remove_vessels_except.py            # dry run
    python scripts/remove_vessels_except.py --apply
"""
from __future__ import annotations

import argparse
import asyncio
import sys
from pathlib import Path

backend_dir = Path(__file__).resolve().parent.parent
if str(backend_dir) not in sys.path:
    sys.path.insert(0, str(backend_dir))

from app.db import models  # noqa: E402
from app.db.base import SessionLocal  # noqa: E402
from app.services import get_backend  # noqa: E402

REQUESTED_BY = "demo-seed-cleanup@ozellar.local"

# The 7-ship demo fleet (see inject_fleet_vessels.py) -- everything else
# currently in the Vessel table gets removed.
KEEP_NAMES = {
    "opal pioneer", "black fulmar", "bright haven", "cedar bluff",
    "pearl bridge", "aegean sprite", "pelican harbour",
}


async def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--apply", action="store_true", help="delete (default is a dry run)")
    args = ap.parse_args()

    backend = get_backend()

    with SessionLocal() as db:
        all_vessels = db.query(models.Vessel).order_by(models.Vessel.id).all()
        to_delete = [v for v in all_vessels if v.name.strip().lower() not in KEEP_NAMES]
        kept = [v for v in all_vessels if v.name.strip().lower() in KEEP_NAMES]

    print(f"== Keeping {len(kept)} vessel(s)")
    for v in kept:
        print(f"  KEEP  {v.name}  (id={v.id})")

    print(f"\n== {'Deleting' if args.apply else 'Would delete'} {len(to_delete)} vessel(s)")
    for v in to_delete:
        print(f"  {'DELETE' if args.apply else 'WOULD DELETE'}  {v.name}  (id={v.id})")
        if not args.apply:
            continue
        result = await backend.delete_vessel(str(v.id), requesting_email=REQUESTED_BY, requesting_name="demo-seed cleanup")
        inner = result.get("result") or {}
        status = "OK" if inner.get("deleted") else "FAILED"
        print(f"        -> {status}: {inner.get('message')}")

    print()
    print("Deleted." if args.apply else "DRY RUN - nothing was deleted. Add --apply to delete.")


if __name__ == "__main__":
    asyncio.run(main())
