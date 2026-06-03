"""
Export Outlook GAL to CSV by reading the locally cached OAB (Offline Address Book).
Reads the binary udetails.oab file directly — no Outlook COM automation, no network calls.

Requirements: python -m pip install oab
Usage:        python export_gal.py
              python export_gal.py --dry-run          (count only, no file written)
              python export_gal.py --sample 20        (first 20 entries -> GAL_Sample.csv)
              python export_gal.py --output out.csv   (custom output path)
"""

import sys
import csv
import os
import glob
import argparse
from collections import Counter

try:
    import oab as oablib
except ImportError:
    print("ERROR: oab package not installed. Run: python -m pip install oab")
    sys.exit(1)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_PATH = os.path.join(SCRIPT_DIR, "GAL_Export.csv")
SAMPLE_PATH = os.path.join(SCRIPT_DIR, "GAL_Sample.csv")

_LOCAL_APP_DATA = os.environ.get("LOCALAPPDATA", "")
OAB_GLOB = (
    os.path.join(
        _LOCAL_APP_DATA,
        "Microsoft",
        "Outlook",
        "Offline Address Books",
        "*",
        "udetails.oab",
    )
    if _LOCAL_APP_DATA
    else ""
)

# Exact column headers Outlook uses in its Import/Export CSV wizard.
# Keeping all standard headers (even empty) ensures the import wizard
# auto-maps everything with zero manual field matching.
# "Type" at the end is a reference column added by this script — Outlook
# will show it as unmapped on import and ignore it.
OUTLOOK_HEADERS = [
    "Title",
    "First Name",
    "Middle Name",
    "Last Name",
    "Suffix",
    "Company",
    "Department",
    "Job Title",
    "Business Street",
    "Business City",
    "Business State",
    "Business Postal Code",
    "Business Country/Region",
    "Home Street",
    "Home City",
    "Home State",
    "Home Postal Code",
    "Home Country/Region",
    "Business Phone",
    "Business Phone 2",
    "Business Fax",
    "Mobile Phone",
    "Home Phone",
    "Home Fax",
    "Pager",
    "Assistant's Phone",
    "E-mail Address",
    "E-mail Display Name",
    "E-mail 2 Address",
    "E-mail 2 Display Name",
    "E-mail 3 Address",
    "E-mail 3 Display Name",
    "Assistant's Name",
    "Manager's Name",
    "Office Location",
    "Web Page",
    "Notes",
    "Type",
]

# OAB PidTag field -> Outlook CSV column
OAB_TO_OUTLOOK = {
    "PidTagGivenName": "First Name",
    "PidTagSurname": "Last Name",
    "PidTagCompanyName": "Company",
    "PidTagDepartmentName": "Department",
    "PidTagTitle": "Job Title",
    "PidTagOfficeLocation": "Office Location",
    "PidTagBusinessTelephoneNumber": "Business Phone",
    "PidTagBusiness2TelephoneNumber": "Business Phone 2",
    "PidTagMobileTelephoneNumber": "Mobile Phone",
    "PidTagHomeTelephoneNumber": "Home Phone",
    "PidTagPagerTelephoneNumber": "Pager",
    "PidTagAssistantTelephoneNumber": "Assistant's Phone",
    "PidTagBusinessFaxNumber": "Business Fax",
    "PidTagStreetAddress": "Business Street",
    "PidTagLocality": "Business City",
    "PidTagStateOrProvince": "Business State",
    "PidTagPostalCode": "Business Postal Code",
    "PidTagCountry": "Business Country/Region",
    "PidTagAssistant": "Assistant's Name",
    "PidTagManagerName": "Manager's Name",
}

# PidTagDisplayType values found in Exchange/O365 OABs:
#   0 = internal mailbox user
#   1 = distribution list
#   3 = agent/system account
#   6 = remote/external mail user (real people, federated or external domain)
DT_LABELS = {0: "Mailbox User", 1: "Distribution List", 3: "Agent", 6: "Remote User"}


def find_oab_file():
    matches = glob.glob(OAB_GLOB)
    if not matches:
        return None
    return max(matches, key=os.path.getsize)


def record_to_row(rec):
    row = {}
    for oab_field, outlook_col in OAB_TO_OUTLOOK.items():
        val = rec.get(oab_field)
        if val:
            row[outlook_col] = str(val).strip()

    # Email: prefer PidTagSmtpAddress; fall back to PidTagAddressBookTargetAddress
    # (remote users store it as "SMTP:user@domain" — strip the prefix)
    smtp = rec.get("PidTagSmtpAddress", "")
    if smtp and not smtp.startswith("/o="):
        row["E-mail Address"] = smtp.strip()
    else:
        target = rec.get("PidTagAddressBookTargetAddress", "")
        if target:
            # Strip protocol prefix e.g. "SMTP:", "smtp:"
            row["E-mail Address"] = target.split(":", 1)[-1].strip()

    row["E-mail Display Name"] = str(rec.get("PidTagDisplayName", "")).strip()

    # Aliases: extract smtp: proxy addresses, strip onmicrosoft.com routing noise,
    # keep only real addresses (old names, renamed accounts, etc.)
    proxies = rec.get("PidTagAddressBookProxyAddresses", [])
    primary = row.get("E-mail Address", "").lower()
    aliases = []
    for p in proxies:
        # Only lowercase smtp: entries are non-primary SMTP aliases
        if not p.startswith("smtp:"):
            continue
        addr = p[5:].strip()  # strip "smtp:" prefix
        # Skip onmicrosoft.com routing addresses — internal O365 noise
        addr_lower = addr.lower()
        if "onmicrosoft.com" in addr_lower:
            continue
        # Skip if it's the same as the primary (case-insensitive)
        if addr_lower == primary:
            continue
        aliases.append(addr)

    if aliases:
        row["E-mail 2 Address"] = aliases[0]
    if len(aliases) > 1:
        row["E-mail 3 Address"] = aliases[1]

    # Type label for reference
    dt = rec.get("PidTagDisplayType", -1)
    row["Type"] = DT_LABELS.get(dt, f"Unknown({dt})")

    return row


def write_csv(address_book, path, limit=None):
    written = 0
    skipped = 0
    total = min(limit, len(address_book)) if limit else len(address_book)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=OUTLOOK_HEADERS, restval="")
        writer.writeheader()
        for entry in address_book:
            rec = entry.get("record")
            if not rec:
                skipped += 1
                continue
            writer.writerow(record_to_row(rec))
            written += 1
            if written % 5000 == 0:
                print(f"  {written:,} / {total:,} written...", flush=True)
            if limit and written >= limit:
                break
    return written, skipped


def main():
    parser = argparse.ArgumentParser(
        description="Export Outlook GAL to CSV via local OAB file (fast, no COM)"
    )
    parser.add_argument(
        "--dry-run", action="store_true", help="Count entries only, no file written"
    )
    parser.add_argument(
        "--sample",
        type=int,
        metavar="N",
        help="Write first N entries to GAL_Sample.csv for inspection",
    )
    parser.add_argument(
        "--output",
        "-o",
        metavar="PATH",
        help=f"Output CSV path (default: {OUTPUT_PATH})",
    )
    args = parser.parse_args()

    if not _LOCAL_APP_DATA:
        print(
            "ERROR: LOCALAPPDATA environment variable not set. This tool requires Windows with Outlook installed."
        )
        sys.exit(1)

    output_path = os.path.abspath(args.output) if args.output else OUTPUT_PATH

    oab_path = find_oab_file()
    if not oab_path:
        print("ERROR: udetails.oab not found.")
        print(f"  Searched: {OAB_GLOB}")
        print(
            "  Ensure Outlook has downloaded the OAB: Send/Receive -> Download Address Book"
        )
        sys.exit(1)

    size_mb = os.path.getsize(oab_path) / 1024 / 1024
    print(f"OAB file : {oab_path}")
    print(f"Size     : {size_mb:.1f} MB")
    print("Loading OAB...")

    data = oablib.load_oab_file(oab_path)
    address_book = data.get("address_book")
    if address_book is None:
        print("ERROR: Could not parse address book from OAB file.")
        print("  Only version 4 full-details OAB files are supported (udetails.oab).")
        sys.exit(1)
    total = len(address_book)
    print(f"Total entries (users + DLs + groups): {total}")

    if args.dry_run:
        types = Counter()
        for e in address_book:
            rec = e.get("record")
            if rec:
                dt = rec.get("PidTagDisplayType", -1)
                types[DT_LABELS.get(dt, f"Unknown({dt})")] += 1
            else:
                types["No record"] += 1
        for label, count in sorted(types.items(), key=lambda x: -x[1]):
            print(f"  {label}: {count}")
        print(f"  TOTAL: {total}")
        print("[DRY RUN] Done. Re-run without --dry-run to export.")
        return

    if args.sample:
        print(f"[SAMPLE] Writing first {args.sample} entries -> {SAMPLE_PATH}")
        written, skipped = write_csv(address_book, SAMPLE_PATH, limit=args.sample)
        print(f"[SAMPLE] Written: {written} | Skipped: {skipped}")
        print(f"Output -> {SAMPLE_PATH}")
        return

    print(f"Writing -> {output_path}")
    written, skipped = write_csv(address_book, output_path)
    print(f"Done. Written: {written} | Entries with no record: {skipped}")
    if written == 0:
        print(
            "ERROR: No user records written. Check that udetails.oab is fully downloaded."
        )
        sys.exit(1)
    print(f"Output -> {output_path}")
    print()
    print("To import into your PST Contacts folder:")
    print("  File -> Open & Export -> Import/Export")
    print("  -> Import from another program or file -> Comma Separated Values")
    print("  -> Select this CSV -> choose your PST Contacts folder as destination")
    print("  -> All fields auto-map (no manual matching needed)")


if __name__ == "__main__":
    main()
