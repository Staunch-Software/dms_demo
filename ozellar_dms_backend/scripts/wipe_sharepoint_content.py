#!/usr/bin/env python3
"""Delete every child item under the "Ozellar Docs" root folder in SharePoint
(the SHIP folder -- every vessel folder and its certificates -- and the
Service Agreement folder), leaving the empty root folder itself in place.

This ONLY touches SharePoint via Graph (each delete moves the item to that
site's SharePoint Recycle Bin, same as every other delete in this app -- not
a permanent delete, and recoverable from the Recycle Bin for the usual
retention window). It does NOT touch the Postgres database: Vessel,
Certificate, ServiceAgreement, Folder, etc. rows are left exactly as they
are, so the app will reference files that no longer exist until that's
cleaned up separately.

Run this on the same machine/venv as the app (direct Graph access via the
app's own credentials, no HTTP/admin session needed).

Usage (from the backend folder, with the venv active):
    python scripts/wipe_sharepoint_content.py            # dry run
    python scripts/wipe_sharepoint_content.py --apply
"""
from __future__ import annotations

import argparse
import asyncio
import sys
from pathlib import Path

backend_dir = Path(__file__).resolve().parent.parent
if str(backend_dir) not in sys.path:
    sys.path.insert(0, str(backend_dir))

from app import ozellar_layout  # noqa: E402
from app.config import Settings, settings  # noqa: E402
from app.graph import drive as gd  # noqa: E402


def _resolve_drive_id() -> str | None:
    try:
        cfg = Settings.load_site_config(ozellar_layout.SITE_KEY)
        return cfg.drive_id or settings.drive_id
    except Exception:
        return settings.drive_id


async def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--apply", action="store_true", help="delete (default is a dry run)")
    args = ap.parse_args()

    if not settings.graph_configured:
        print("Graph is not configured on this deployment -- nothing to do.")
        return

    drive_id = _resolve_drive_id()
    if not drive_id:
        print("Could not resolve a SharePoint drive id -- check Site Management / .env.")
        return

    main_item = await ozellar_layout.main_folder(drive_id, create=False)
    if not main_item:
        print(f'"{ozellar_layout.MAIN_FOLDER}" folder not found at the drive root -- nothing to do.')
        return

    children = await gd.list_children(drive_id, main_item["id"])
    if not children:
        print(f'"{main_item["name"]}" is already empty.')
        return

    print(f'== Contents of "{main_item["name"]}" ({len(children)} item(s))')
    for item in children:
        kind = "folder" if "folder" in item else "file"
        print(f"  {'DELETE' if args.apply else 'WOULD DELETE'}  [{kind}]  {item['name']}")
        if args.apply:
            await gd.delete_item(drive_id, item["id"])

    print()
    print("Deleted." if args.apply else "DRY RUN - nothing was deleted. Add --apply to delete.")


if __name__ == "__main__":
    asyncio.run(main())
