"""Zoho requirement analyzer and partner-level manual cost builders.

Classifies Zoho carriers into:
1. Automated AWB courier uploaders (Ashrey, Blue Dart, DTDC, Delhivery B2C, Porter, Shadowfax, Shiprocket, Sub Solutions)
2. Zero-cost channels (always 0 cost — no input requested)
3. Manual / lump-sum partners (Local_HD_*, Intercity_FTL/PTL_*, Local_Others, etc.)
"""

from __future__ import annotations

import pathlib
from collections import Counter, defaultdict
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from courier_parsers import (
    _ci_row,
    _display_name,
    _get_ci,
    _make_record,
    clean_str,
    norm_header,
    read_csv_dicts,
    to_float,
)

ZERO_COST_PARTNERS = {
    "local_self pickup",
    "retailer to retailer",
    "amazon fba",
    "dropship_supertails",
    "dropship_amazon",
    "dropship_flipkart",
    "dropship_taily affairs",
}

AUTOMATED_COURIER_SPECS: list[tuple[str, str, list[str], tuple[str, ...]]] = [
    ("ashrey", "Ashrey Logistics", ["xlsx", "xlsm", "xls"], ("ashrey",)),
    ("bluedart", "Blue Dart", ["xlsb", "xlsx", "xls", "csv"], ("bluedart", "blue dart")),
    ("dtdc", "Courier DTDC", ["xlsx", "xlsm", "csv"], ("dtdc",)),
    ("delhivery", "Delhivery B2C", ["xlsx", "csv"], ("delhivery",)),
    ("porter", "Porter", ["csv", "xlsx"], ("porter",)),
    ("shadowfax", "Shadowfax", ["xlsx", "csv"], ("shadowfax",)),
    ("shiprocket", "Shiprocket", ["csv", "xlsx"], ("shiprocket",)),
    ("sub_solutions", "Sub Solutions Pvt Ltd", ["xlsx", "csv"], ("sub solution", "subsolution")),
]

AUTOMATED_AWB_KEYWORDS = (
    "ashrey",
    "bluedart",
    "blue dart",
    "delhivery",
    "dtdc",
    "porter",
    "shadowfax",
    "shiprocket",
    "sub solution",
    "subsolution",
)

DEFAULT_PARTNER_LIST = [
    "Local_HD_C Naresh",
    "Local_HD_C Divakar",
    "Local_HD_C Praveen",
    "Local_HD_M VATempo",
    "Local_HD_N Crown Royal Tempo",
    "Local_Others",
    "Intercity_FTL_ShreeMahadevi Roadlines",
    "Intercity_FTL_Others",
    "Intercity_PTL_Kumar Brothers",
    "Intercity_PTL_Bus Transport",
    "Intercity_PTL_Others",
]


def _match_automated_key(partner_name: str, courier_name: str = "") -> str | None:
    """Return the automated uploader key for a Zoho row, if any."""
    p_low = partner_name.lower().replace("_", " ")
    c_low = courier_name.lower().replace("_", " ")
    combined = f"{c_low} {p_low}"
    # Check Ashrey / Sub Solutions prefixes first so Courier_Ashrey_DTDC / Courier_Sub Solutions_Bluedart map to Ashrey / Sub Solutions
    for key in ("ashrey", "sub_solutions"):
        for spec_key, _, _, kws in AUTOMATED_COURIER_SPECS:
            if spec_key == key and any(kw in combined for kw in kws):
                return key
    for spec_key, _, _, kws in AUTOMATED_COURIER_SPECS:
        if any(kw in combined for kw in kws):
            return spec_key
    return None


def _is_automated_awb_partner(partner_name: str) -> bool:
    """Return True for couriers reconciled AWB-wise via their own billing sheets."""
    return _match_automated_key(partner_name) is not None


def _is_zero_cost_partner(partner_name: str) -> bool:
    """Return True for dropship / Amazon FBA / self-pickup / retailer channels always having 0 cost."""
    pl = clean_str(partner_name).lower()
    return pl in ZERO_COST_PARTNERS or pl.startswith("dropship_")


def analyze_zoho_requirements(zoho_rows: list[dict[str, Any]]) -> dict[str, Any]:
    """Inspect uploaded Zoho rows and return required bill uploaders, manual partners, and zero-cost summary."""
    uploader_counts: Counter[str] = Counter()
    uploader_partners: dict[str, set[str]] = defaultdict(set)
    manual_counts: Counter[str] = Counter()
    manual_inv_vals: Counter[str] = Counter()
    zero_counts: Counter[str] = Counter()

    for z in zoho_rows:
        partner = clean_str(z.get("Logistics Partner Name") or z.get("Courier Name"))
        courier = clean_str(z.get("Courier Name"))
        if not partner:
            continue
        auto_key = _match_automated_key(partner, courier)
        if auto_key:
            uploader_counts[auto_key] += 1
            uploader_partners[auto_key].add(partner)
        elif _is_zero_cost_partner(partner):
            zero_counts[partner] += 1
        else:
            manual_counts[partner] += 1
            manual_inv_vals[partner] += float(z.get("Invoice Value") or 0.0)

    required_uploaders = [
        {
            "key": key,
            "label": label,
            "exts": exts,
            "zoho_rows": uploader_counts[key],
            "sub_partners": sorted(uploader_partners[key]),
        }
        for key, label, exts, _ in AUTOMATED_COURIER_SPECS
        if uploader_counts[key] > 0
    ]

    manual_partners = [
        {
            "partner": partner,
            "zoho_rows": manual_counts[partner],
            "invoice_value": round(manual_inv_vals[partner], 2),
        }
        for partner in sorted(manual_counts)
    ]

    zero_cost_partners = [
        {"partner": partner, "zoho_rows": zero_counts[partner]}
        for partner in sorted(zero_counts)
    ]

    return {
        "required_uploaders": required_uploaders,
        "manual_partners": manual_partners,
        "zero_cost_partners": zero_cost_partners,
    }


def build_partner_records_from_amounts(
    partner_amounts: dict[str, float],
    audit_log: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Convert UI-entered total costs per manual partner into normalized lump-sum bill records."""
    records: list[dict[str, Any]] = []
    entered = 0
    grand_total = 0.0
    for partner, amt in sorted(partner_amounts.items()):
        total = round(float(amt or 0.0), 2)
        if total <= 0.0:
            continue
        entered += 1
        grand_total += total
        taxable = round(total / 1.18, 2)
        gst = round(total - taxable, 2)
        rec = _make_record(
            courier_group=partner,
            courier_tab="Manual & Local Carriers",
            source_file="UI Manual Entry",
            courier_invoice_no="",
            awb="",
            raw_status="Manual Partner Lump-Sum",
            taxable_amount=taxable,
            gst_amount=gst,
            total_amount=total,
            forward_cost=total,
            reverse_cost=0.0,
        )
        rec["_partner_lumpsum"] = partner
        records.append(rec)

    if entered:
        audit_log.append(
            {
                "file": "UI Manual Entry",
                "courier": "Manual Partner Costs",
                "rows_kept": entered,
                "rows_skipped": len(partner_amounts) - entered,
                "total_amount": round(grand_total, 2),
                "note": f"Entered total cost for {entered} partner(s).",
            }
        )
    return records


def build_manual_cost_template(
    zoho_rows: list[dict[str, Any]],
    output_path: pathlib.Path,
) -> int:
    """Create a 2-column Excel template (`Courier Partner Name`, `Total Cost`) for non-AWB manual partners."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Manual Partner Costs"

    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    edit_hdr_fill = PatternFill("solid", fgColor="806000")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10)
    edit_fill = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["Courier Partner Name", "Total Cost"]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(1, c_idx, h)
        cell.fill = edit_hdr_fill if h == "Total Cost" else hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    partners: list[str] = list(DEFAULT_PARTNER_LIST)
    seen = {p.lower() for p in partners}
    for z in zoho_rows:
        p = clean_str(z.get("Logistics Partner Name") or z.get("Courier Name"))
        if p and not _is_automated_awb_partner(p) and not _is_zero_cost_partner(p) and p.lower() not in seen:
            seen.add(p.lower())
            partners.append(p)

    for r_idx, partner in enumerate(partners, start=2):
        c1 = ws.cell(r_idx, 1, partner)
        c1.font = body_font
        c1.border = border
        c1.alignment = Alignment(vertical="center")

        c2 = ws.cell(r_idx, 2, None)
        c2.font = body_font
        c2.fill = edit_fill
        c2.border = border
        c2.number_format = "#,##0.00"
        c2.alignment = Alignment(horizontal="right", vertical="center")

    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 18
    wb.save(output_path)
    return len(partners)


def _read_partner_rows_xlsx(path: pathlib.Path) -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        row_iter = ws.iter_rows(values_only=True)
        first = next(row_iter, None)
        if not first:
            return []
        headers = [norm_header(h) for h in first]
        rows: list[dict[str, Any]] = []
        for raw in row_iter:
            if raw and any(x is not None and str(x).strip() != "" for x in raw):
                rows.append({headers[i]: raw[i] for i in range(min(len(headers), len(raw))) if headers[i]})
        return rows
    finally:
        wb.close()


def parse_manual_carrier_files(
    paths: list[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse partner-level lump-sum cost sheets (`Courier Partner Name`, `Total Cost`)."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        ext = path.suffix.lower()
        if ext in {".xlsx", ".xlsm"}:
            raw_rows = _read_partner_rows_xlsx(path)
        elif ext == ".csv":
            raw_rows = [{norm_header(k): v for k, v in r.items()} for r in read_csv_dicts(path)]
        else:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Manual Partner Costs",
                    "rows_kept": 0,
                    "rows_skipped": 0,
                    "total_amount": 0.0,
                    "note": f"Unsupported file format: {ext}",
                }
            )
            continue

        kept = 0
        skipped = 0
        file_total = 0.0
        for raw in raw_rows:
            ci = _ci_row(raw)
            partner = clean_str(
                _get_ci(ci, "Courier Partner Name", "Carrier Name", "Logistics Partner Name", "Courier Name")
            )
            total = to_float(_get_ci(ci, "Total Cost", "Cost", "Forward Cost", "Amount", "Total"))
            if not partner or total == 0.0:
                skipped += 1
                continue
            kept += 1
            file_total += total
            taxable = round(total / 1.18, 2)
            gst = round(total - taxable, 2)
            rec = _make_record(
                courier_group=partner,
                courier_tab="Manual & Local Carriers",
                source_file=src,
                courier_invoice_no="",
                awb="",
                raw_status="Manual Partner Lump-Sum",
                taxable_amount=taxable,
                gst_amount=gst,
                total_amount=total,
                forward_cost=total,
                reverse_cost=0.0,
            )
            rec["_partner_lumpsum"] = partner
            records.append(rec)

        audit_log.append(
            {
                "file": src,
                "courier": "Manual Partner Costs",
                "rows_kept": kept,
                "rows_skipped": skipped,
                "total_amount": round(file_total, 2),
                "note": "Partner lump-sum costs imported." if kept else "No non-zero partner costs filled.",
            }
        )
    return records
