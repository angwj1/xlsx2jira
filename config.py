# ---------------------------------------------------------------------------
# config.py — User-editable configuration for Excel → JIRA Epic migration
# ---------------------------------------------------------------------------

# --- Excel source -----------------------------------------------------------
EXCEL_FILE = "AI_Ideas_Dashboard_and_Resourcing.xlsx"
SHEET_NAME = "AI Ideas"
HEADER_ROW = 1       # 1-based row number containing column headers
DATA_START_ROW = 2   # 1-based row number where data begins

# Column whose non-empty value means "already in JIRA — skip this row"
JIRA_KEY_COLUMN = "A"

# Skip rows where this column equals SHORTLIST_SKIP_VALUE
SHORTLIST_COLUMN     = "Shortlist"   # col AC
SHORTLIST_SKIP_VALUE = "Remove"


def map_shortlist_value(raw: str) -> str:
    """Normalise raw Shortlist cell value to a Jira-safe label."""
    if raw.startswith("Y"):
        return "CAT-B-C"
    return "CAT-A"


CLUSTER_VALUE_MAP = {
    "CORP&D": "CORP",
}


def map_cluster_value(raw: str) -> str:
    """Normalise raw Cluster cell value to a Jira-safe label."""
    return CLUSTER_VALUE_MAP.get(raw.strip(), raw.strip())

# Epic title built as:  SUMMARY_COLUMNS[0] + " - " + SUMMARY_COLUMNS[1]
SUMMARY_COLUMNS = ("Group(updated)", "Project Title")

# --- Resume / logging -------------------------------------------------------
PROGRESS_LOG = "migration_progress.csv"

# --- Rate limiting ----------------------------------------------------------
SECONDS_BETWEEN_CALLS = 0.5

# --- JIRA issue type --------------------------------------------------------
ISSUE_TYPE = "Epic"

# ---------------------------------------------------------------------------
# FIELD_MAP
# Maps Excel column header (exact string) → JIRA field ID.
#
# Special values:
#   "summary"              — Epic title (required; truncated to 255 chars)
#   "labels"               — JIRA labels list (cell split on comma/semicolon)
#   "customfield_XXXXX"    — any custom field ID (use the /rest/api/3/field
#                            endpoint to discover real IDs for your instance)
#   None                   — skip this column entirely
#
# Run the following to discover your field IDs:
#   curl -u "$JIRA_EMAIL:$JIRA_API_TOKEN" \
#        "$JIRA_URL/rest/api/3/field" | python3 -m json.tool
# ---------------------------------------------------------------------------
FIELD_MAP = {
    # --- Custom label fields -----------------------------------------------------
    "Cluster":                                  "customfield_10405",   # Cluster
    "Broader Areas AI-dea is Trying to Tackle": "customfield_10819",   # Broader Areas AI-dea is Trying to Tackle
    "Broad Areas AI-dea is Trying to Tackle":   "customfield_10820",   # Broad Areas AI-dea is Trying to Tackle
    "Sub-Categories":                           "customfield_10281",   # Subcategories
    "Tech Solution":                            "customfield_10821",   # Tech Solution
    "Shortlist":                                "customfield_10822",   # Shortlist
    "Project Status":                           "customfield_10823",   # Project Status

    # --- Columns to skip --------------------------------------------------------
    "JIRA Key":                                 None,   # already-migrated marker column — always skip
}

# Field IDs that accept an array of label strings (split on comma/semicolon).
# Include both the built-in "labels" field and any Labels-type custom fields.
LABEL_FIELD_IDS = {
    "labels",
    "customfield_10819",   # Broader Areas AI-dea is Trying to Tackle
    "customfield_10820",   # Broad Areas AI-dea is Trying to Tackle
    "customfield_10281",   # Subcategories
    "customfield_10821",   # Tech Solution
    "customfield_10822",   # Shortlist
    "customfield_10823",   # Project Status
}

SELECT_FIELD_IDS = {
    "customfield_10405",   # Cluster (single-select)
}

# ---------------------------------------------------------------------------
# DESCRIPTION_SECTIONS
# Ordered list of (excel_column_header, display_label) tuples.
# Each entry becomes a bold heading + body paragraph in the JIRA description
# (ADF format required by JIRA Cloud REST API v3).
# ---------------------------------------------------------------------------
DESCRIPTION_SECTIONS = [
    ("Problem Statement",                           "Problem Statement"),
    ("Proposed Solution & Low-Fidelity Prototype",  "Proposed Solution"),
    ("Impact",                                      "Impact"),
    ("Remarks (combined)",                          "Remarks"),
    ("POCs",                                        "POCs"),
]
