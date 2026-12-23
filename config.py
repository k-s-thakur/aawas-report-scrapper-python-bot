"""Configuration constants, Excel headers, and field-matching rules."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

LOGIN_URL = "https://pmayg.dord.gov.in/netiay/loginmaster.aspx"
SANCTION_URL = (
    "https://pmayg.dord.gov.in/netiay/AwaasPlus2024Sanction/awaasplus-sanction.aspx"
)

DEFAULT_DATA_DIR = Path("data")
DEFAULT_CHECKPOINT_FILE = DEFAULT_DATA_DIR / "progress.jsonl"
DEFAULT_COMPLETED_GP_FILE = DEFAULT_DATA_DIR / "completed_slices.jsonl"
DEFAULT_OUTPUT_XLSX = Path("output/Awaas_2.0_Sanction_Report.xlsx")
DEFAULT_DEBUG_DIR = Path("debug")

# Report title shown at the top of each beneficiary sheet (row 2).
REPORT_TITLE = "आवास २.० स्वीकृति संबंधित जानकारी जनपद दंतेवाड़ा"

# Exact column headers matching the reference Google Sheet (A4:O4).
EXCEL_HEADERS: list[str] = [
    "Sr. NO.",
    "BLOCK NAME",
    "Gram Panchayat",
    "Reg ID",
    "Beneficiary Name",
    "Father's Name",
    "Category",
    "Geo Tagged(YES/NO)",
    (
        "Job Card No. Mapped & Verified (YES/NO/ Aadhaar not matched with "
        "VBGRAM-G/ नया जॉब कार्ड बनाने में आ रहे समस्या )"
    ),
    "Aadhaar Seeding(YES/NO)",
    "Aadhaar Matched With VBGRAMG(YES/NO)",
    "Aadhaar Not Duplicate With PMAYG(YES/NO)",
    "Aadhaar Not Duplicate With PMAY-U(YES/NO)",
    "e-KYC Done(YES/NO)",
    "AI Validation(YES/NO)",
]

# Internal keys mapped positionally to EXCEL_HEADERS columns H..O (indices 7..14).
STATUS_FIELD_KEYS: list[str] = [
    "geo_tagged",
    "job_card_verified",
    "aadhaar_seeding",
    "aadhaar_matched_vbgramg",
    "aadhaar_not_dup_pmayg",
    "aadhaar_not_dup_pmayu",
    "ekyc_done",
    "ai_validation",
]

# Keyword patterns used to extract each status field from the "View Details"
# modal/popup text or key-value tables. Ordered from most specific to broader.
STATUS_FIELD_PATTERNS: dict[str, list[str]] = {
    "geo_tagged": [
        r"geo\s*[- ]?\s*tag(?:ged|ging)?",
        r"geotag(?:ged)?",
    ],
    "job_card_verified": [
        r"job\s*card\s*(?:no\.?|number)?\s*(?:mapped|verified|status)?",
        r"mgnrega\s*job\s*card",
        r"vbgram\s*[- ]?\s*g.*job\s*card",
        r"जॉब\s*कार्ड",
    ],
    "aadhaar_seeding": [
        r"aadha?ar\s*seed(?:ing|ed)?",
        r"npci\s*(?:seeding|mapped)?",
        r"aadha?ar.*bank",
    ],
    "aadhaar_matched_vbgramg": [
        r"aadha?ar\s*matched\s*with\s*vb\s*[- ]?\s*gram\s*[- ]?\s*g",
        r"vb\s*[- ]?\s*gram\s*[- ]?\s*g.*aadha?ar",
        r"aadha?ar\s*match(?:ed)?\s*with\s*nrega",
    ],
    "aadhaar_not_dup_pmayg": [
        r"aadha?ar\s*not\s*duplicate\s*with\s*pmay\s*[- ]?\s*g",
        r"duplicate\s*with\s*pmay\s*[- ]?\s*g",
        r"pmay\s*[- ]?\s*g\s*duplicate",
    ],
    "aadhaar_not_dup_pmayu": [
        r"aadha?ar\s*not\s*duplicate\s*with\s*pmay\s*[- ]?\s*u",
        r"duplicate\s*with\s*pmay\s*[- ]?\s*u",
        r"pmay\s*[- ]?\s*u\s*duplicate",
    ],
    "ekyc_done": [
        r"e\s*[- ]?\s*kyc\s*(?:done|status|completed)?",
        r"ekyc",
    ],
    "ai_validation": [
        r"ai\s*validat(?:ion|ed)",
        r"ai\s*verification",
    ],
}

# Known block order & sheet naming.
# Note: Excel (.xlsx) enforces a strict 31-character limit on worksheet tab names.
# Google Sheets allows longer names like "Dantewada_Beneficiaries Wise Details".
KNOWN_BLOCKS: list[str] = ["Dantewada", "Geedam", "Katekalyan", "Kuwakonda"]


def block_to_sheet_name(block_name: str) -> str:
    """Return a valid Excel worksheet name (<=31 chars) for a block."""
    clean = " ".join(block_name.strip().split()).title()
    # Keep Excel's 31-character sheet name limit safe.
    safe = "".join(ch for ch in clean if ch not in r"[]:*?/\\")
    suffix = "_Beneficiaries"
    max_prefix = 31 - len(suffix)
    return f"{safe[:max_prefix]}{suffix}"


def normalize_block_name(raw: str) -> str:
    """Normalize dropdown block text (e.g. 'GEEDAM') to Title Case ('Geedam')."""
    return " ".join(raw.strip().split()).title()


@dataclass
class BotConfig:
    """Runtime configuration for the PMAY-G report bot."""

    user_id: str = ""
    password: str = ""
    financial_year: str = "2026-27"
    blocks: list[str] = field(default_factory=list)  # empty => ALL
    gram_panchayats: list[str] = field(default_factory=list)  # empty => ALL
    schemes: list[str] = field(default_factory=list)  # empty => ALL
    categories: list[str] = field(default_factory=lambda: ["SC/ST"])
    output_xlsx: Path = DEFAULT_OUTPUT_XLSX
    checkpoint_file: Path = DEFAULT_CHECKPOINT_FILE
    completed_slices_file: Path = DEFAULT_COMPLETED_GP_FILE
    debug_dir: Path = DEFAULT_DEBUG_DIR
    action_delay_sec: float = 0.8
    timeout_ms: int = 30_000
    login_timeout_sec: int = 600
    export_by_block: bool = True
    export_by_gp: bool = False
    force_rescrape: bool = False
    inspect_only: bool = False
    minimize_after_login: bool = False
    max_retries: int = 3
