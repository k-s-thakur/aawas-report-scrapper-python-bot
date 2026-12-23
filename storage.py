"""Resumable JSONL checkpoint storage for scraped beneficiary records."""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from config import STATUS_FIELD_KEYS, normalize_block_name


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


@dataclass
class BeneficiaryRecord:
    """One row of the Awaas 2.0 sanction eligibility report."""

    block_name: str
    gram_panchayat: str
    reg_id: str
    beneficiary_name: str
    father_name: str
    category: str
    scheme: str = ""
    priority: str = ""
    village: str = ""
    reason_summary: str = ""
    # Status flags (columns H..O in Excel)
    geo_tagged: str = ""
    job_card_verified: str = ""
    aadhaar_seeding: str = ""
    aadhaar_matched_vbgramg: str = ""
    aadhaar_not_dup_pmayg: str = ""
    aadhaar_not_dup_pmayu: str = ""
    ekyc_done: str = ""
    ai_validation: str = ""
    # Metadata
    raw_details: dict[str, str] = field(default_factory=dict)
    fetched_at: str = field(default_factory=_utc_now_iso)

    def normalized_key(self) -> tuple[str, str, str]:
        """Deduplication key: (Block, Gram Panchayat, Reg ID)."""
        return (
            normalize_block_name(self.block_name).lower(),
            self.gram_panchayat.strip().lower(),
            self.reg_id.strip().upper(),
        )

    def is_ready_except_aadhaar_seeding(self) -> bool:
        """True when every check except Aadhaar Seeding is 'Yes' (red Reg ID)."""
        seeding = self.aadhaar_seeding.strip().lower()
        if seeding != "no":
            return False
        other_keys = [k for k in STATUS_FIELD_KEYS if k != "aadhaar_seeding"]
        return all(str(getattr(self, k, "")).strip().lower() == "yes" for k in other_keys)


class CheckpointStore:
    """Append-only JSONL checkpoint store with in-memory deduplication."""

    def __init__(self, records_path: Path, completed_slices_path: Path) -> None:
        self.records_path = records_path
        self.completed_slices_path = completed_slices_path
        self.records_path.parent.mkdir(parents=True, exist_ok=True)
        self.completed_slices_path.parent.mkdir(parents=True, exist_ok=True)
        self._records: dict[tuple[str, str, str], BeneficiaryRecord] = {}
        self._completed_slices: set[tuple[str, str, str, str]] = set()
        self.load()

    def load(self) -> None:
        """Load existing records and completed slice markers from disk."""
        self._records.clear()
        self._completed_slices.clear()

        if self.records_path.exists():
            with self.records_path.open("r", encoding="utf-8") as fh:
                for line in fh:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        payload = json.loads(line)
                        record = BeneficiaryRecord(**payload)
                        record.block_name = normalize_block_name(record.block_name)
                        self._records[record.normalized_key()] = record
                    except (json.JSONDecodeError, TypeError):
                        # Ignore truncated trailing lines from an abrupt shutdown.
                        continue

        if self.completed_slices_path.exists():
            with self.completed_slices_path.open("r", encoding="utf-8") as fh:
                for line in fh:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        payload = json.loads(line)
                        slice_key = (
                            normalize_block_name(payload["block"]).lower(),
                            payload["gram_panchayat"].strip().lower(),
                            payload["scheme"].strip().lower(),
                            payload["category"].strip().lower(),
                        )
                        self._completed_slices.add(slice_key)
                    except (json.JSONDecodeError, KeyError, TypeError):
                        continue

    def has_record(self, block: str, gram_panchayat: str, reg_id: str) -> bool:
        key = (
            normalize_block_name(block).lower(),
            gram_panchayat.strip().lower(),
            reg_id.strip().upper(),
        )
        return key in self._records

    def save_record(self, record: BeneficiaryRecord) -> None:
        record.block_name = normalize_block_name(record.block_name)
        self._records[record.normalized_key()] = record
        with self.records_path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(asdict(record), ensure_ascii=False) + "\n")

    def is_slice_completed(
        self, block: str, gram_panchayat: str, scheme: str, category: str
    ) -> bool:
        slice_key = (
            normalize_block_name(block).lower(),
            gram_panchayat.strip().lower(),
            scheme.strip().lower(),
            category.strip().lower(),
        )
        return slice_key in self._completed_slices

    def mark_slice_completed(
        self, block: str, gram_panchayat: str, scheme: str, category: str, count: int
    ) -> None:
        slice_key = (
            normalize_block_name(block).lower(),
            gram_panchayat.strip().lower(),
            scheme.strip().lower(),
            category.strip().lower(),
        )
        self._completed_slices.add(slice_key)
        payload = {
            "block": normalize_block_name(block),
            "gram_panchayat": gram_panchayat.strip(),
            "scheme": scheme.strip(),
            "category": category.strip(),
            "count": count,
            "completed_at": _utc_now_iso(),
        }
        with self.completed_slices_path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(payload, ensure_ascii=False) + "\n")

    def all_records(self) -> list[BeneficiaryRecord]:
        return list(self._records.values())

    def records_by_block(self) -> dict[str, list[BeneficiaryRecord]]:
        grouped: dict[str, list[BeneficiaryRecord]] = {}
        for rec in self._records.values():
            block = normalize_block_name(rec.block_name)
            grouped.setdefault(block, []).append(rec)
        # Keep rows sorted by Gram Panchayat, then Reg ID for clean output.
        for block in grouped:
            grouped[block].sort(
                key=lambda r: (r.gram_panchayat.lower(), r.reg_id.upper())
            )
        return grouped
