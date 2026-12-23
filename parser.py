"""Pure parsing helpers for beneficiary details and Yes/No status fields."""

from __future__ import annotations

import re

from config import STATUS_FIELD_KEYS, STATUS_FIELD_PATTERNS

_YES_TOKENS = {
    "yes",
    "y",
    "true",
    "done",
    "verified",
    "completed",
    "matched",
    "mapped",
    "seeded",
    "eligible",
    "valid",
    "validated",
    "pass",
    "passed",
    "ok",
    "available",
    "हां",
    "हाँ",
}

_NO_TOKENS = {
    "no",
    "n",
    "false",
    "not done",
    "not verified",
    "unverified",
    "pending",
    "not matched",
    "mismatch",
    "mismatched",
    "not mapped",
    "unmapped",
    "not seeded",
    "unseeded",
    "ineligible",
    "invalid",
    "rejected",
    "fail",
    "failed",
    "not available",
    "na",
    "n/a",
    "नहीं",
}


def normalize_yes_no(raw_value: str, preserve_remark: bool = False) -> str:
    """Normalize a portal status cell value to 'Yes', 'No', or remark text."""
    cleaned = " ".join(str(raw_value or "").replace("\xa0", " ").split()).strip()
    if not cleaned:
        return ""

    # Check pure checkmark/cross glyphs before stripping leading symbols.
    if cleaned in {"✓", "✔", "✅"}:
        return "Yes"
    if cleaned in {"✗", "✘", "❌"}:
        return "No"

    # Remove common surrounding punctuation/symbols like ✓, ✗, trailing colon.
    stripped = re.sub(r"^[✓✔✗✘•\-:\s]+|[.,;:\s]+$", "", cleaned).strip()
    low = stripped.lower()

    if low in _YES_TOKENS:
        return "Yes"
    if low in _NO_TOKENS:
        return "No"

    # Common phrase checks
    if re.search(r"\bnot\s+(?:done|verified|matched|mapped|seeded|completed|valid)\b", low):
        if preserve_remark and ("vbgram" in low or "aadhaar" in low or "aadhar" in low):
            return stripped
        return "No"
    if re.search(r"\b(?:yes)\b", low) and not re.search(r"\bno\b", low):
        return "Yes"
    if re.search(r"\b(?:no|pending|rejected|failed|not\s+found)\b", low) and not preserve_remark:
        return "No"
    if re.search(r"\b(?:verified|completed|done|matched|mapped|seeded|passed)\b", low):
        return "Yes"
    if preserve_remark:
        return stripped
    return stripped


def invert_yes_no(value: str) -> str:
    if value == "Yes":
        return "No"
    if value == "No":
        return "Yes"
    return value


def extract_status_fields(
    kv_pairs: list[tuple[str, str]],
    raw_text: str = "",
) -> dict[str, str]:
    """Extract all 8 Excel status columns from modal key-value pairs and text.

    Handles both positive labels ("Aadhaar Not Duplicate With PMAYG: Yes")
    and inverted labels ("Duplicate With PMAYG: No" -> "Yes").
    """
    extracted: dict[str, str] = {key: "" for key in STATUS_FIELD_KEYS}

    # Combine structured KV pairs first, then fallback to line-by-line parsing.
    candidates: list[tuple[str, str]] = []
    for k, v in kv_pairs:
        ck = " ".join(str(k or "").split()).strip(" :-")
        cv = " ".join(str(v or "").split()).strip()
        if ck and cv:
            candidates.append((ck, cv))

    if raw_text:
        for line in raw_text.splitlines():
            line = " ".join(line.split()).strip()
            if not line:
                continue
            for sep in (":", " - ", "\t", "|"):
                if sep in line:
                    left, right = line.split(sep, 1)
                    left = left.strip(" :-")
                    right = right.strip()
                    if left and right and len(left) <= 120:
                        candidates.append((left, right))
                        break

    for field_key in STATUS_FIELD_KEYS:
        patterns = STATUS_FIELD_PATTERNS[field_key]
        preserve_remark = field_key == "job_card_verified"
        for label, value in candidates:
            if any(re.search(pat, label, flags=re.IGNORECASE) for pat in patterns):
                norm = normalize_yes_no(value, preserve_remark=preserve_remark)
                # Handle inverted "Duplicate with PMAYG" phrasing safely.
                if field_key in ("aadhaar_not_dup_pmayg", "aadhaar_not_dup_pmayu"):
                    has_not = bool(re.search(r"\bnot\b|\bno\b", label, flags=re.IGNORECASE))
                    if not has_not and re.search(r"duplicate", label, flags=re.IGNORECASE):
                        norm = invert_yes_no(norm)
                if norm:
                    extracted[field_key] = norm
                    break

    return extracted


def extract_detail_metadata(kv_pairs: list[tuple[str, str]]) -> dict[str, str]:
    """Extract optional identity fields (village, father name, reg id, reason)."""
    result: dict[str, str] = {}
    patterns = {
        "reg_id": [r"reg(?:istration)?\s*(?:id|no\.?|number)"],
        "beneficiary_name": [r"beneficiar(?:y|ies)\s*name"],
        "father_name": [r"father'?s?\s*name", r"husband'?s?\s*name"],
        "village": [r"\bvillage\b"],
        "gram_panchayat": [r"gram\s*panchayat", r"\bpanchayat\b"],
        "category": [r"social\s*category", r"\bcategory\b"],
        "reason_summary": [r"reason\s*for.*change", r"reason\s*for.*sanction"],
    }
    for key, pats in patterns.items():
        for label, value in kv_pairs:
            clabel = " ".join(str(label or "").split()).strip(" :-")
            cval = " ".join(str(value or "").split()).strip()
            if cval and any(re.search(p, clabel, flags=re.IGNORECASE) for p in pats):
                result[key] = cval
                break
    return result
