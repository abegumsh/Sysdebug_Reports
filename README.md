# SIV-Owned Sightings Mail Generator

Automates weekly NVL-Hx SIV-owned sighting status reporting by downloading live data from HSDES, building a stacked-bar chart, and generating a ready-to-send Outlook mail draft (`.msg`) plus an HTML preview.

> **Platform:** Windows only (requires Microsoft Outlook and Intel Kerberos authentication)

---

## Folder Structure

```
SIV-Owned-Sightings-Mail-Generator/
├── SIV_Owned_Sightings_Mail_generator.py   # Main script
├── requirements.txt                         # Python dependencies
├── .gitignore
├── README.md
└── HSD Download/                            # Working directory (auto-created)
    ├── Domains.csv                          # Domain → display name mapping
    ├── IP_Mapping.xlsx                      # Component → IP group mapping
    ├── QRC.xlsx                             # QRC vector → label mapping
    └── (outputs written here by the script)
```

---

## Prerequisites

| Requirement | Details |
|---|---|
| **OS** | Windows (win32com / Outlook dependency) |
| **Python** | 3.10+ |
| **Microsoft Outlook** | Must be installed and configured |
| **Intel network / VPN** | Required for HSDES API (Kerberos auth) |

---

## Installation

```bash
# 1. Clone the repo
git clone <repo-url>
cd SIV-Owned-Sightings-Mail-Generator

# 2. (Optional) create a virtual environment
python -m venv .venv
.venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt
```

> **Note (Intel corporate network):** If `pip` cannot reach pypi.org, install packages using your system Python (`C:\Python310\python.exe`) which may already have them, or configure pip to use the corporate proxy/mirror.

---

## Input Mapping Files

Place the following files in the `HSD Download/` folder before running:

| File | Columns | Purpose |
|---|---|---|
| `Domains.csv` | `id, domain, Mapping` | Maps raw HSDES domain values to display names |
| `IP_Mapping.xlsx` | `Component, Mapping` | Maps component names to IP groups |
| `QRC.xlsx` | `QRC, Mapping` | Maps QRC vector values to labels |

---

## Usage

```bash
python SIV_Owned_Sightings_Mail_generator.py
```

When prompted, enter the HSDES Query ID (e.g. `16029568957`).

The script will:
1. Download records from the HSDES API using Kerberos SSO
2. Apply domain, component, and QRC mappings
3. Compute the current Intel work-week tag (e.g. `WW21_5'2026`)
4. Generate a stacked-bar chart (Outlook-safe HTML table rendering)
5. Save outputs to `HSD Download/`:

| Output | Description |
|---|---|
| `hsdes_response_<id>_<date>.xlsx` | Raw downloaded data with mappings applied |
| `NVL_Hx_Unique_SIV_owned_sighting_status_mail_draft_<WW>.html` | HTML email preview |
| `NVL_Hx_Unique_SIV_owned_sighting_status_<WW>_DRAFT.msg` | Outlook mail draft (ready to review & send) |
| `NVL_Hx_Unique_SIV_owned_sightings_details_<WW>.csv` | Full issue list export |

---

## Domain Renames Applied

| Raw HSDES value | Display name |
|---|---|
| `Security/Manageability` | `Security` |
| `Thermal_Management` | `Thermal` |

---

## Author

Asiya Begum — NVL-Hx SIV Team
