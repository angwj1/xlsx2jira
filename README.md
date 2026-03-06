# Excel → JIRA Epic Migration

Migrate AI project ideas from `AI_Ideas_Dashboard_and_Resourcing.xlsx` into JIRA as Epics. The script is resumable (safe to re-run) and supports a dry-run mode.

---

## Files

```
├── migrate.py          # Main runner
├── config.py           # Field mapping and settings (edit this)
├── requirements.txt    # Python dependencies
├── .env.example        # Credential template
├── .env                # Your credentials (create from .env.example, never commit)
├── migration_progress.csv  # Auto-generated resume log
└── migration.log           # Auto-generated run log
```

---

## Setup

**1. Install dependencies**
```bash
uv venv .venv
uv pip install -r requirements.txt
```

**2. Configure credentials**
```bash
cp .env.example .env
```

Edit `.env`:
```
JIRA_URL=https://ltads.atlassian.net
JIRA_PROJECT=AM
JIRA_EMAIL=you@example.com
JIRA_API_TOKEN=your_api_token_here
```

Get your API token at: https://id.atlassian.com/manage-profile/security/api-tokens

**3. Discover custom field IDs**
```bash
uv run python -c "
import os, requests
from dotenv import load_dotenv
load_dotenv()
resp = requests.get(
    os.getenv('JIRA_URL') + '/rest/api/3/field',
    auth=(os.getenv('JIRA_EMAIL'), os.getenv('JIRA_API_TOKEN'))
)
resp.raise_for_status()
for f in sorted(resp.json(), key=lambda x: x['id']):
    print(f\"{f['id']:45} {f['name']}\")
"
```

**4. Edit `config.py`**

Update `FIELD_MAP` with the real field IDs from step 3:
```python
FIELD_MAP = {
    "Project Title":  "summary",          # required — do not remove
    "Department":     "customfield_10100", # example custom field
    "Labels":         "labels",            # maps to JIRA labels
    "JIRA Key":       None,               # always skip
}
```

Update `DESCRIPTION_SECTIONS` if your column names differ from the defaults.

---

## Usage

```bash
# Preview first 3 rows without touching JIRA
uv run migrate.py --dry-run --limit 3

# Smoke test — creates 3 real Epics
uv run migrate.py --limit 3

# Full run (already-created rows are skipped automatically)
uv run migrate.py
```

### Flags

| Flag | Description |
|---|---|
| `--dry-run` | Print payloads without calling JIRA |
| `--limit N` | Stop after processing N eligible rows |

---

## Skip Logic

A row is skipped if **either** condition is true:

1. **Column A (`JIRA Key`) is non-empty** — row was already migrated outside this script
2. **Row index is in `migration_progress.csv` with `status=created`** — row was created by a previous run of this script

This makes the script safe to re-run after interruptions.

---

## Output Files

**`migration_progress.csv`** — one row per attempted issue:

| Column | Description |
|---|---|
| `row_index` | Excel row number (1-based) |
| `jira_key` | Created JIRA key, e.g. `PROJ-42` |
| `status` | `created` or `failed` |
| `timestamp` | UTC timestamp |
| `title` | Epic summary |

**`migration.log`** — timestamped log of every run, also printed to stdout.

---

## Description Format

Each Epic's description is assembled from these Excel columns (configurable in `config.py`):

- **Problem Statement**
- **Proposed Solution** (from "Proposed Solution & Low-Fidelity Prototype")
- **Impact**
- **Technical Solution** (from "Tech Solution")
- **Remarks** (from "Remarks (combined)")

Sections with no content are omitted. The description uses JIRA's Atlassian Document Format (ADF), which is required by JIRA Cloud REST API v3.

---

## Troubleshooting

**`400 Bad Request` from JIRA**
- Check that `customfield_10011` (Epic Name) exists in your JIRA instance — it is mandatory for Epic creation in most JIRA Cloud configurations.
- Verify field IDs in `FIELD_MAP` match your instance's actual IDs.

**`401 Unauthorized`**
- Confirm `JIRA_EMAIL` and `JIRA_API_TOKEN` in `.env` are correct.
- API tokens (not passwords) are required for JIRA Cloud.

**`403 Forbidden`**
- Your account may lack permission to create issues in the target project.

**Sheet not found**
- Confirm `SHEET_NAME` in `config.py` exactly matches the tab name in the Excel file (case-sensitive).
