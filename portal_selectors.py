"""Centralized Playwright selector heuristics for the PMAY-G portal.

Because the authenticated AwaasPlus 2024 Sanction pages sit behind a CAPTCHA login,
these selectors use resilient label/text/structure fallbacks. If the live portal
changes an element ID or layout, run `python main.py --inspect` to dump the current
DOM snapshot into `debug/` and update only this file.
"""

from __future__ import annotations

# Login Portal ("MIS DATA ENTRY" card on loginmaster.aspx)
MIS_DATA_ENTRY_TEXT = "MIS DATA ENTRY"

# Login page hints (used ONLY to optionally pre-fill username/password;
# CAPTCHA must ALWAYS be completed manually by the user in the browser).
LOGIN_USER_SELECTORS: list[str] = [
    "input[id*='User' i]",
    "input[name*='User' i]",
    "input[placeholder*='User' i]",
    "input[type='text']",
]

LOGIN_PASSWORD_SELECTORS: list[str] = [
    "input[type='password']",
    "input[id*='Pass' i]",
    "input[name*='Pass' i]",
]

LOGIN_FY_SELECTORS: list[str] = [
    "select[id*='Fin' i]",
    "select[name*='Fin' i]",
    "select[id*='Year' i]",
    "select[name*='Year' i]",
    "select[id*='FY' i]",
    "select[name*='FY' i]",
]

# Post-login navigation: AwaasPlus 2024 -> "Sanction" (NEW)
SANCTION_LINK_PATTERNS: list[str] = [
    r"^\s*Sanction\s*(?:NEW)?\s*$",
    r"Sanction\s*NEW",
    r"\bSanction\b",
]

# Exact IDs observed on AwaasPlus 2024 House Sanction page (awaasplus-sanction.aspx)
PREF_DROPDOWN_IDS: dict[str, str] = {
    "block": "#blockSelect",
    "gram_panchayat": "#gpSelect",
    "scheme": "#schemeSelect",
    "category": "#categorySelect",
}
PREF_PROCEED_BUTTON_ID = "#btnProceedPref"
OPEN_FILTERS_BUTTON_ID = "#addFiltersBtn"
DETAIL_STAGES_TABLE_SELECTOR = ".detail-stages-table"

# "Add Preferences" modal & dropdown label keywords
PREFERENCES_MODAL_TEXT = "Add Preferences"
OPEN_PREFERENCES_BUTTON_PATTERNS: list[str] = [
    r"Add\s+Filters",
    r"Add\s+Preferences",
    r"Change\s+Preferences",
    r"Select\s+Preferences",
    r"Filter",
    r"Preferences",
]

DROPDOWN_LABELS: dict[str, list[str]] = {
    "block": ["Block", "Select Block", "ddlBlock"],
    "gram_panchayat": [
        "Gram Panchayat",
        "Panchayat",
        "Select Gram Panchayat",
        "Select GP",
        "ddlPanchayat",
        "ddlGP",
    ],
    "scheme": ["Scheme", "Select Scheme", "ddlScheme"],
    "category": [
        "Social Category",
        "Category",
        "Select Social Category",
        "ddlCategory",
        "ddlSocialCategory",
    ],
}

PROCEED_BUTTON_PATTERNS: list[str] = [
    r"^\s*Proceed\s*$",
    r"^\s*Submit\s*$",
    r"^\s*Show\s*$",
    r"^\s*Search\s*$",
    r"^\s*Get\s+Report\s*$",
]

# Table header keyword matching for the beneficiary list table
TABLE_COLUMN_PATTERNS: dict[str, list[str]] = {
    "priority": [r"priority", r"sr\.?\s*no", r"s\.?\s*no"],
    "reg_id": [r"reg(?:istration)?\s*(?:id|no\.?|number)?", r"pmayg\s*id"],
    "beneficiary_name": [r"beneficiar(?:y|ies)\s*name", r"\bname\b"],
    "father_name": [r"father'?s?\s*name", r"husband", r"parent"],
    "category": [r"social\s*category", r"category"],
    "reason": [r"reason\s*for.*sanction", r"eligibility", r"status", r"action"],
}

# "View Details" button/link inside each beneficiary row
VIEW_DETAILS_PATTERNS: list[str] = [
    r"View\s+Details?",
    r"View\s+Status",
    r"View",
    r"Details",
]

# Close button inside the "View Details" modal/dialog
CLOSE_MODAL_SELECTORS: list[str] = [
    "button[aria-label='Close' i]",
    "button.btn-close",
    "button:has-text('Close')",
    "button:has-text('×')",
    "[role='dialog'] button:has-text('OK')",
    ".modal.show button.close",
    ".modal.show button:has-text('Close')",
]

# Pagination "Next" button selectors/patterns
NEXT_PAGE_SELECTORS: list[str] = [
    "a.paginate_button.next:not(.disabled)",
    "li.paginate_button.next:not(.disabled) a",
    "button[aria-label*='next' i]:not([disabled])",
    "a[rel='next']:not(.disabled)",
    "button:has-text('Next'):not([disabled])",
    "a:has-text('Next'):not(.disabled)",
]

# Placeholder option strings to skip when enumerating <select> options
PLACEHOLDER_OPTION_PATTERNS: list[str] = [
    r"^\s*$",
    r"^\s*--",
    r"^\s*select\b",
    r"^\s*choose\b",
    r"^\s*please\s+select\b",
    r"^\s*all\s*$",
]

# Modal container selectors (in order of specificity)
MODAL_CONTAINER_SELECTORS: list[str] = [
    "[role='dialog']:visible",
    ".modal.show:visible",
    ".modal.in:visible",
    ".swal2-popup:visible",
    "div.fixed:visible:has-text('Reason')",
    "div.fixed:visible:has-text('Geo')",
    "div[class*='modal' i]:visible",
    "div[class*='dialog' i]:visible",
    "div[class*='popup' i]:visible",
    ".detail-stages-table:visible",
]
