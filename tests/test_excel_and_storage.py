"""Offline unit tests for parser, checkpoint store, and Excel report export."""

from pathlib import Path

from openpyxl import load_workbook

from config import EXCEL_HEADERS, REPORT_TITLE, block_to_sheet_name
from excel_exporter import (
    export_master_workbook,
    export_per_block_workbooks,
    export_per_gp_workbooks,
)
from parser import extract_detail_metadata, extract_status_fields, normalize_yes_no
from storage import BeneficiaryRecord, CheckpointStore


def _sample_records() -> list[BeneficiaryRecord]:
    return [
        BeneficiaryRecord(
            block_name="DANTEWADA",
            gram_panchayat="Badebacheli",
            reg_id="CH200693361",
            beneficiary_name="lachee dodee",
            father_name="kumma dodee",
            category="ST",
            geo_tagged="Yes",
            job_card_verified="No",
            aadhaar_seeding="No",
            aadhaar_matched_vbgramg="No",
            aadhaar_not_dup_pmayg="No",
            aadhaar_not_dup_pmayu="No",
            ekyc_done="No",
            ai_validation="Yes",
        ),
        # Mirrors red-highlighted row (all Yes except Aadhaar Seeding = No)
        BeneficiaryRecord(
            block_name="Dantewada",
            gram_panchayat="Badebacheli",
            reg_id="CH199568511",
            beneficiary_name="mehatreen",
            father_name="kamlu",
            category="SC",
            geo_tagged="Yes",
            job_card_verified="Yes",
            aadhaar_seeding="No",
            aadhaar_matched_vbgramg="Yes",
            aadhaar_not_dup_pmayg="Yes",
            aadhaar_not_dup_pmayu="Yes",
            ekyc_done="Yes",
            ai_validation="Yes",
        ),
        # Should NOT be red-highlighted (Job Card is No even though Aadhaar Seeding is Yes)
        BeneficiaryRecord(
            block_name="Geedam",
            gram_panchayat="Gidam",
            reg_id="CH199297415",
            beneficiary_name="payke",
            father_name="pandu",
            category="ST",
            geo_tagged="Yes",
            job_card_verified="Aadhaar not matched with VBGRAM-G",
            aadhaar_seeding="Yes",
            aadhaar_matched_vbgramg="No",
            aadhaar_not_dup_pmayg="No",
            aadhaar_not_dup_pmayu="No",
            ekyc_done="No",
            ai_validation="Yes",
        ),
    ]


def test_normalize_yes_no() -> None:
    assert normalize_yes_no("YES") == "Yes"
    assert normalize_yes_no("  ✓  ") == "Yes"
    assert normalize_yes_no("Verified") == "Yes"
    assert normalize_yes_no("no") == "No"
    assert normalize_yes_no("Not Done") == "No"
    assert normalize_yes_no("Pending") == "No"
    assert normalize_yes_no("✗") == "No"
    assert (
        normalize_yes_no("Aadhaar not matched with VBGRAM-G", preserve_remark=True)
        == "Aadhaar not matched with VBGRAM-G"
    )


def test_extract_status_fields_and_inversion() -> None:
    kv = [
        ("Geo Tagged", "Yes"),
        ("Job Card No. Mapped & Verified", "No"),
        ("Aadhaar Seeding", "NO"),
        ("Aadhaar Matched With VBGRAMG", "Matched"),
        # Inverted label without 'not': 'No' duplicate -> 'Yes' not duplicate
        ("Duplicate with PMAYG", "No"),
        ("Aadhaar Not Duplicate With PMAY-U", "Yes"),
        ("e-KYC Done", "Pending"),
        ("AI Validation", "Verified"),
        ("Village", "Badebacheli"),
    ]
    parsed = extract_status_fields(kv)
    assert parsed == {
        "geo_tagged": "Yes",
        "job_card_verified": "No",
        "aadhaar_seeding": "No",
        "aadhaar_matched_vbgramg": "Yes",
        "aadhaar_not_dup_pmayg": "Yes",
        "aadhaar_not_dup_pmayu": "Yes",
        "ekyc_done": "No",
        "ai_validation": "Yes",
    }
    meta = extract_detail_metadata(kv)
    assert meta["village"] == "Badebacheli"


def test_extract_status_fields_from_raw_text() -> None:
    text = """
    Reason for change in sanction eligibility
    Geo Tagged: Yes
    Job Card Verified: No
    Aadhaar Seeding: No
    Aadhaar Matched With VBGRAMG: Yes
    Aadhaar Not Duplicate With PMAYG: Yes
    Aadhaar Not Duplicate With PMAY-U: Yes
    e-KYC Done: Yes
    AI Validation: Yes
    """
    parsed = extract_status_fields([], text)
    assert parsed["geo_tagged"] == "Yes"
    assert parsed["job_card_verified"] == "No"
    assert parsed["aadhaar_seeding"] == "No"
    assert parsed["ekyc_done"] == "Yes"


def test_checkpoint_store_dedupe_and_reload(tmp_path: Path) -> None:
    records_path = tmp_path / "progress.jsonl"
    slices_path = tmp_path / "slices.jsonl"
    store = CheckpointStore(records_path, slices_path)

    for rec in _sample_records():
        store.save_record(rec)
    store.mark_slice_completed("GEEDAM", "Gidam", "PMAYG", "ST", 1)

    reloaded = CheckpointStore(records_path, slices_path)
    assert reloaded.has_record("Dantewada", "Badebacheli", "CH200693361")
    assert reloaded.is_slice_completed("Geedam", "Gidam", "PMAYG", "ST")
    assert not reloaded.is_slice_completed("Geedam", "Gidam", "PMAYG", "SC")
    assert len(reloaded.all_records()) == 3


def test_excel_export_matches_reference_format(tmp_path: Path) -> None:
    records_path = tmp_path / "progress.jsonl"
    slices_path = tmp_path / "slices.jsonl"
    store = CheckpointStore(records_path, slices_path)
    for rec in _sample_records():
        store.save_record(rec)

    grouped = store.records_by_block()
    master_path = export_master_workbook(grouped, tmp_path / "master.xlsx")
    wb = load_workbook(master_path)

    # Excel worksheet names must be <= 31 characters.
    assert wb.sheetnames[0] == "Summary Report"
    for name in wb.sheetnames:
        assert len(name) <= 31

    dnt_sheet = wb[block_to_sheet_name("Dantewada")]
    assert dnt_sheet["A2"].value == REPORT_TITLE

    headers = [dnt_sheet.cell(row=4, column=c).value for c in range(1, len(EXCEL_HEADERS) + 1)]
    assert headers == EXCEL_HEADERS

    # Rows sorted by GP then Reg ID: CH199568511 (red highlight) before CH200693361 (plain)
    assert dnt_sheet["D5"].value == "CH199568511"
    assert dnt_sheet["D5"].fill.fgColor.rgb.endswith("EA1D24")
    assert dnt_sheet["H5"].value == "Yes"
    assert dnt_sheet["H5"].font.color.rgb.endswith("137333")
    assert dnt_sheet["J5"].value == "No"
    assert dnt_sheet["J5"].font.color.rgb.endswith("C5221F")

    assert dnt_sheet["D6"].value == "CH200693361"
    assert dnt_sheet["D6"].fill.fill_type is None

    # Summary sheet formulas
    summary = wb["Summary Report"]
    assert "COUNTA(" in str(summary["C4"].value)
    assert "COUNTIFS(" in str(summary["O4"].value)
    assert "SUM(" in str(summary["C8"].value)

    # Per-block and per-GP exports
    block_files = export_per_block_workbooks(grouped, tmp_path / "by_block")
    assert len(block_files) == 2
    gp_files = export_per_gp_workbooks(grouped, tmp_path / "by_gp")
    assert len(gp_files) == 2
