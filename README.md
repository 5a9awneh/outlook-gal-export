# outlook-gal-export

Export the Outlook/Exchange Global Address List to a contacts CSV using the locally cached Offline Address Book — no admin rights, no network calls, no COM automation.

<!-- BADGES:START -->
[![Python](https://img.shields.io/badge/python-3.10%2B-blue?logo=python&logoColor=white)](https://www.python.org/) [![Platform](https://img.shields.io/badge/platform-Windows-lightgrey?logo=windows)](https://www.microsoft.com/windows) [![License](https://img.shields.io/badge/license-MIT-green)](LICENSE) [![Output](https://img.shields.io/badge/output-CSV-blue)](https://github.com/5a9awneh/outlook-gal-export) [![Runs Locally](https://img.shields.io/badge/runs_locally-privacy--first-green)](https://github.com/5a9awneh/outlook-gal-export) [![Human in the Loop](https://img.shields.io/badge/human--in--the--loop-%E2%9C%93-brightgreen)](https://github.com/5a9awneh/outlook-gal-export)
<!-- BADGES:END -->

---

**`--dry-run` on a live OAB — counts entries by type, no file written:**

```
OAB file : C:\Users\[USERNAME]\AppData\Local\Microsoft\Outlook\Offline Address Books\[GUID]\udetails.oab
Size     : 19.4 MB
Loading OAB...
Total entries (users + DLs + groups): 31456
  Remote User: 9847
  Mailbox User: 18234
  Distribution List: 3251
  Agent: 124
  TOTAL: 31456
[DRY RUN] Done. Re-run without --dry-run to export.
```

*(representative)*

---

## 📋 What It Does

The Exchange/O365 Global Address List (GAL) is a server-side directory — it cannot be exported through a normal Outlook PST backup. This tool reads the binary Offline Address Book (OAB) file that Outlook caches locally and converts it directly to a CSV ready for import into any Outlook Contacts folder.

- Exports all entry types: internal mailbox users, remote/external users, distribution lists, and agents
- Produces a CSV with all 37 Outlook-native column headers — fields auto-map on import with zero manual matching
- Captures primary email addresses and real SMTP aliases (e.g. pre-rename addresses from renamed accounts)
- Requires no Exchange admin rights, no PowerShell remoting, no open Outlook instance, no network connection

---

## 🔧 Requirements

- Windows with Outlook Classic installed and configured
- OAB must be downloaded locally: **Send/Receive → Send/Receive Groups → Download Address Book**
- Python 3.10 or later
- [`oab`](https://github.com/HubTou/oab) library:

```
python -m pip install oab
```

---

## 🚀 Usage

```
# Full export — writes GAL_Export.csv next to the script
python export_gal.py

# Count entries by type only, no file written
python export_gal.py --dry-run

# Write first N entries to GAL_Sample.csv for inspection
python export_gal.py --sample 20

# Custom output path
python export_gal.py --output C:\path\to\contacts.csv
python export_gal.py -o C:\path\to\contacts.csv
```

---

## ⚙️ How It Works

1. Locates `udetails.oab` under `%LOCALAPPDATA%\Microsoft\Outlook\Offline Address Books\` — picks the largest file if multiple OAB profiles exist
2. Parses the binary OAB v4 format using the [`oab`](https://github.com/HubTou/oab) library — no network required
3. Maps PidTag fields (e.g. `PidTagSmtpAddress`, `PidTagBusinessTelephoneNumber`) to the exact column names Outlook's Import/Export wizard expects
4. Extracts lowercase `smtp:` proxy addresses as email aliases (`E-mail 2 Address`, `E-mail 3 Address`), filtering out `onmicrosoft.com` internal routing addresses — keeping only real domain aliases such as pre-rename addresses

```mermaid
flowchart LR
    A[(udetails.oab\nbinary)] -->|oab library| B[address_book list]
    B --> D

    subgraph transform["Per-record transform"]
        direction TB
        D[Map PidTags\n→ 37 Outlook columns]
        E[Resolve primary email\nSmtpAddress / TargetAddress]
        F[Extract SMTP aliases\ndrop onmicrosoft.com\nslot E-mail 2 / 3]
        G[Classify DisplayType\n→ type label]
        D --> E --> F --> G
    end

    G --> H[(GAL_Export.csv\nUTF-8 BOM)]

    classDef success fill:#2d6a2d,color:#fff,stroke:#1a3d1a
    class H success
```

---

## 📁 Output & Import

The output is a UTF-8 BOM encoded CSV with 37 standard Outlook columns plus a `Type` reference column:

| Type value | Meaning |
|---|---|
| Mailbox User | Internal Exchange mailbox |
| Remote User | External/federated mail user |
| Distribution List | Mail-enabled group or DL |
| Agent | System or service account |

**To import into an Outlook Contacts folder:**

1. File → Open & Export → Import/Export
2. Import from another program or file → Comma Separated Values
3. Select the CSV file → choose your target Contacts folder
4. All fields auto-map — no manual matching needed

---

## ⚠️ Limitations & Notes

> ⚠️ Windows-only. Requires Outlook Classic with a fully downloaded OAB — the tool reads a local cache file and makes no network calls.

- The `Type` column is for reference only; Outlook ignores it on import
- Phone numbers are stored as plain strings in the CSV. Do not open the file by double-clicking in Excel — use **Data → Get Data → From Text/CSV** and set phone number columns to Text type to prevent leading zeros from being dropped
- Only version 4 full-details OAB files (`udetails.oab`) are supported
- The OAB reflects the state at the last server sync. Renamed accounts may show the old name as the primary address with the new name appearing as an alias in `E-mail 2 Address` or `E-mail 3 Address`

---

## 📄 License

MIT — see [LICENSE](LICENSE)
