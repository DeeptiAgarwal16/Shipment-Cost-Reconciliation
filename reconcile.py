"""Main reconciliation runner for Shipment Cost Automation.

Reads courier bills from `Done/`, loads Zoho Books dispatch data (from an
existing Cost Report workbook or a standalone Zoho export), reconciles each
AWB / CRN / Order Reference, splits Forward vs Reverse Cost, flags Missing and
Duplicate AWBs, and writes `Reconciled_Cost_Report.xlsx`.
"""

from __future__ import annotations

import argparse
import pathlib
from collections import Counter, defaultdict
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from courier_parsers import clean_str, load_all_courier_bills, norm_awb
from manual_carrier import _is_zero_cost_partner
from zoho_loader import ZOHO_COLUMNS, load_zoho_from_cost_report, load_zoho_from_export

# Styling palette
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
SUBHEADER_FONT = Font(name="Calibri", size=11, bold=True, color="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="E9EDF4")
TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color="000000")

RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(name="Calibri", size=10, bold=True, color="9C0006")
SOFT_RED_FILL = PatternFill("solid", fgColor="FCE4D6")

YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")
YELLOW_FONT = Font(name="Calibri", size=10, bold=True, color="9C6500")
SOFT_YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")

GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
GREEN_FONT = Font(name="Calibri", size=10, bold=True, color="375623")

BLUE_FILL = PatternFill("solid", fgColor="D9E1F2")
BLUE_FONT = Font(name="Calibri", size=10, bold=True, color="1F4E78")
SOFT_BLUE_FILL = PatternFill("solid", fgColor="EDF2F8")

GREY_FILL = PatternFill("solid", fgColor="EDEDED")
GREY_FONT = Font(name="Calibri", size=10, italic=True, color="595959")

BODY_FONT = Font(name="Calibri", size=10, color="000000")
THIN_SIDE = Side(style="thin", color="D9D9D9")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

NUM_FMT_CURR = r'[>=10000000]"₹"##\,##\,##\,##0.00;[>=100000]"₹"##\,##\,##0.00;"₹"#,##0.00'
NUM_FMT_PCT = "0.00%"
NUM_FMT_WT = "#,##0.00"
NUM_FMT_INT = "#,##0"


def _is_reverse_status(status: str) -> bool:
    s = status.strip().upper()
    return s in {"RTO", "REVERSE PICKUP", "RETURN", "DTO"} or s.startswith("RVP")


def _canonical_courier_key(name: str) -> str:
    """Map Zoho Courier Name or Bill courier_group to a canonical partner key."""
    low = clean_str(name).lower().replace("_", " ")
    if not low:
        return ""
    if "ashrey" in low:
        return "ashrey"
    if "sub solution" in low or "subsolution" in low:
        return "sub_solutions"
    if "bluedart" in low or "blue dart" in low:
        return "bluedart"
    if "delhivery" in low:
        return "delhivery"
    if "dtdc" in low:
        return "dtdc"
    if "porter" in low:
        return "porter"
    if "shadowfax" in low:
        return "shadowfax"
    if "shiprocket" in low:
        return "shiprocket"
    return low


def _courier_matches(zoho_courier: str, bill_group: str) -> bool:
    zk = _canonical_courier_key(zoho_courier)
    bk = _canonical_courier_key(bill_group)
    return bool(zk and bk and zk == bk)


def reconcile_records(
    bill_records: list[dict[str, Any]],
    zoho_rows: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Reconcile normalized courier bill lines against Zoho SO/Invoice rows."""
    by_courier_awb: dict[tuple[str, str], list[int]] = defaultdict(list)
    by_blank_courier_awb: dict[str, list[int]] = defaultdict(list)
    by_any_awb: dict[str, list[int]] = defaultdict(list)
    by_ref: dict[str, list[int]] = defaultdict(list)
    by_partner: dict[str, list[int]] = defaultdict(list)
    zoho_ca_counts: Counter[tuple[str, str]] = Counter()

    for idx, z in enumerate(zoho_rows):
        z_ckey = _canonical_courier_key(z["Courier Name"] or z["Logistics Partner Name"])
        tokens = z.get("_awb_tokens") or ([z["Tracking Number/AWB"]] if z["Tracking Number/AWB"] else [])
        for tok in tokens:
            by_any_awb[tok].append(idx)
            if z_ckey:
                by_courier_awb[(z_ckey, tok)].append(idx)
                zoho_ca_counts[(z_ckey, tok)] += 1
            else:
                by_blank_courier_awb[tok].append(idx)
        if z["_so_token"]:
            by_ref[z["_so_token"]].append(idx)
        for tok in z["_inv_tokens"]:
            by_ref[tok].append(idx)
        p_key = clean_str(z["Logistics Partner Name"]).lower()
        c_key = clean_str(z["Courier Name"]).lower()
        if p_key:
            by_partner[p_key].append(idx)
        if c_key and c_key != p_key:
            by_partner[c_key].append(idx)

    bill_ca_counts: Counter[tuple[str, str]] = Counter(
        (_canonical_courier_key(r["courier_group"]), r["awb"])
        for r in bill_records
        if r["awb"] and r["charge_type"] == "Shipment" and "_partner_lumpsum" not in r
    )

    matched_zoho_indices: set[int] = set()
    z_id_map: dict[int, int] = {id(z): i for i, z in enumerate(zoho_rows)}
    master_rows: list[dict[str, Any]] = []

    def build_row(
        z: dict[str, Any] | None,
        b: dict[str, Any] | None,
        recon_status: str,
        awb_flag: str,
        match_method: str,
        remarks: str = "",
        *,
        club_group: str = "",
        club_role: str = "",
    ) -> dict[str, Any]:
        # Determine final Forward vs Reverse split
        is_member = club_role == "member"
        fwd = 0.0 if is_member else (b["forward_cost"] if b else 0.0)
        rev = 0.0 if is_member else (b["reverse_cost"] if b else 0.0)
        tot = round(fwd + rev, 2)
        if not is_member and b and z and _is_reverse_status(z["Shipment Status"]) and "_partner_lumpsum" not in b:
            # Preserve exact leg split when courier bill already separates DL vs RTO/DTO or Forward vs RTO
            has_split_legs = (
                (b["courier_group"] == "Courier_Delhivery B2C" and b["details"].get("charge_DL", 0) > 0 and b["details"].get("charge_RTO", 0) > 0)
                or (b["courier_group"] == "Courier_Shiprocket" and b["details"].get("Forward charges", 0) > 0 and b["details"].get("RTO Charges", 0) > 0)
            )
            if not has_split_legs:
                fwd = 0.0
                rev = tot

        awb_val = (b["awb"] if b and b["awb"] else "") or (z["Tracking Number/AWB"] if z else "")
        final_remarks = remarks
        if not z and b and b["order_ref"]:
            ref_note = f"Bill Order Ref: {b['order_ref']}"
            final_remarks = f"{remarks} | {ref_note}" if remarks else ref_note
        row = {
            "SO": z["SO"] if z else "",
            "Invoice Date": z["Invoice Date"] if z else "",
            "Invoice Number": z["Invoice Number"] if z else "",
            "Warehouse": z["Warehouse"] if z else "",
            "Customer Name": z["Customer Name"] if z else "",
            "Customer Type": z["Customer Type"] if z else "",
            "City Name": z["City Name"] if z else (b["details"].get("city", "") if b else ""),
            "Payment Terms": z["Payment Terms"] if z else "",
            "Courier Name": (z["Courier Name"] if z and z["Courier Name"] else (b["courier_group"] if b else "")),
            "Logistics Partner Name": (
                z["Logistics Partner Name"]
                if z and z["Logistics Partner Name"]
                else (b["details"].get("FORWARDING AGENT") or b["details"].get("SubCourier") or b["courier_group"] if b else "")
            ),
            "Tracking Number/AWB": awb_val,
            "Shipment Connected Date": z["Shipment Connected Date"] if z else (b["bill_date"] if b else ""),
            "Shipment Status": z["Shipment Status"] if z else (b["raw_status"] if b else ""),
            "Invoice Value": z["Invoice Value"] if z else 0.0,
            "WT": 0.0 if is_member else (b["weight"] if b else 0.0),
            "Forward Cost": round(fwd, 2),
            "Reverse Cost": round(rev, 2),
            "Total Cost": round(fwd + rev, 2),
            "Recon Status": recon_status,
            "AWB Flag": awb_flag,
            "Courier Invoice No": b["courier_invoice_no"] if b else "",
            "Source File": b["source_file"] if b else "",
            "Zoho Source Tab": z["_source_tab"] if z else "",
            "Match Method": match_method,
            "Remarks": final_remarks,
            "_courier_tab": b["courier_tab"] if b else _infer_tab_from_zoho(z),
            "_courier_group": b["courier_group"] if b else (z["Courier Name"] if z else ""),
            "_category": z["_category"] if z else ("Porter" if (b and b["courier_group"] == "Local_Porter") else "Courier"),
            "_taxable": 0.0 if is_member else (b["taxable_amount"] if b else 0.0),
            "_gst": 0.0 if is_member else (b["gst_amount"] if b else 0.0),
            "_details": b["details"] if b else {},
            "_charge_type": b["charge_type"] if b else "Zoho_Only",
            "_club_group": club_group,
            "_club_role": club_role,
            "_zoho_idx": z_id_map.get(id(z)) if z is not None else None,
        }
        return row

    # 1. Match each courier bill record against Zoho (automated AWB bills first, partner lump-sum bills second)
    ordered_bills = [b for b in bill_records if "_partner_lumpsum" not in b] + [
        b for b in bill_records if "_partner_lumpsum" in b
    ]
    for b in ordered_bills:
        awb = b["awb"]
        base_awb = b["base_awb"]
        ref_tok = b["order_ref"].upper().replace(" ", "")

        # 1a. Manual partner-level lump-sum cost rows match by Courier Partner Name
        if "_partner_lumpsum" in b:
            partner_name = b["_partner_lumpsum"]
            p_key = clean_str(partner_name).lower()
            cands = [idx for idx in by_partner.get(p_key, []) if idx not in matched_zoho_indices]
            if len(cands) >= 2:
                club_id = f"PARTNER:{p_key}"
                rem = f"Clubbed partner lump-sum ({partner_name}): {len(cands)} orders"
                for pos, idx in enumerate(cands):
                    matched_zoho_indices.add(idx)
                    master_rows.append(
                        build_row(
                            zoho_rows[idx],
                            b,
                            "Matched (Partner Lump-Sum)",
                            "CLUBBED SHIPMENT",
                            "Partner Name",
                            rem,
                            club_group=club_id,
                            club_role="leader" if pos == 0 else "member",
                        )
                    )
            elif len(cands) == 1:
                idx = cands[0]
                matched_zoho_indices.add(idx)
                master_rows.append(
                    build_row(
                        zoho_rows[idx],
                        b,
                        "Matched (Partner Cost)",
                        "MATCHED",
                        "Partner Name",
                        f"Matched by partner name ({partner_name})",
                    )
                )
            else:
                master_rows.append(
                    build_row(
                        None,
                        b,
                        "AWB Not Found in Zoho",
                        "AWB NOT IN ZOHO",
                        "Unmatched",
                        f"Partner '{partner_name}' has no unmatched orders in Zoho.",
                    )
                )
            continue

        if b["charge_type"] != "Shipment":
            master_rows.append(
                build_row(
                    None,
                    b,
                    recon_status="Non-Order Expense",
                    awb_flag="NON-ORDER FEE",
                    match_method="N/A",
                    remarks=f"{b['charge_type']}: {b['raw_status']}",
                )
            )
            continue

        if not awb:
            # No AWB on bill row; try order_ref within same courier (or blank courier)
            b_ckey = _canonical_courier_key(b["courier_group"])
            ref_hits = [
                idx
                for idx in (by_ref.get(ref_tok, []) if ref_tok else [])
                if idx not in matched_zoho_indices
                and (not zoho_rows[idx]["Courier Name"] or _courier_matches(zoho_rows[idx]["Courier Name"], b["courier_group"]))
            ]
            if ref_hits:
                z_idx = ref_hits[0]
                matched_zoho_indices.add(z_idx)
                master_rows.append(
                    build_row(
                        zoho_rows[z_idx],
                        b,
                        recon_status="Matched (Blank Bill AWB)",
                        awb_flag="MISSING AWB",
                        match_method="Order/Inv Ref",
                        remarks="Bill AWB was blank; matched via Order/Invoice Ref.",
                    )
                )
            else:
                master_rows.append(
                    build_row(
                        None,
                        b,
                        recon_status="Missing AWB in Bill",
                        awb_flag="MISSING AWB",
                        match_method="Unmatched",
                        remarks="Blank AWB in courier bill.",
                    )
                )
            continue

        # Match strictly within the same Courier Partner + AWB (falling back to blank Zoho Courier only)
        b_ckey = _canonical_courier_key(b["courier_group"])
        candidates = by_courier_awb.get((b_ckey, awb), []) or by_blank_courier_awb.get(awb, [])
        match_method = "Exact AWB"
        if not candidates and base_awb != awb:
            candidates = by_courier_awb.get((b_ckey, base_awb), []) or by_blank_courier_awb.get(base_awb, [])
            match_method = "Base AWB (RTO Suffix)"
        if not candidates and ref_tok and ref_tok in by_ref:
            ref_candidates = [
                idx
                for idx in by_ref[ref_tok]
                if idx not in matched_zoho_indices
                and (not zoho_rows[idx]["Courier Name"] or _courier_matches(zoho_rows[idx]["Courier Name"], b["courier_group"]))
            ]
            if ref_candidates:
                candidates = ref_candidates
                match_method = "Order/Inv Ref"

        if candidates:
            # Check for Clubbed Shipment: >=2 unmatched single-AWB Zoho orders of the SAME courier sharing 1 bill AWB
            unmatched_single = [
                idx
                for idx in candidates
                if idx not in matched_zoho_indices and len(zoho_rows[idx].get("_awb_tokens") or []) <= 1
            ]
            if (
                match_method in {"Exact AWB", "Base AWB (RTO Suffix)"}
                and bill_ca_counts.get((b_ckey, awb), 0) == 1
                and len(unmatched_single) >= 2
            ):
                club_id = f"AWB:{b_ckey}:{awb}"
                club_rem = f"Clubbed shipment ({b['courier_group']}): {len(unmatched_single)} orders share AWB {awb}"
                for pos, idx in enumerate(unmatched_single):
                    matched_zoho_indices.add(idx)
                    master_rows.append(
                        build_row(
                            zoho_rows[idx],
                            b,
                            "Matched (Clubbed - Same AWB)",
                            "CLUBBED SHIPMENT",
                            match_method,
                            club_rem,
                            club_group=club_id,
                            club_role="leader" if pos == 0 else "member",
                        )
                    )
                continue

            # Pick an unmatched single-AWB Zoho row first
            chosen_idx = None
            for prefer_single in (True, False):
                for idx in candidates:
                    if idx in matched_zoho_indices:
                        continue
                    is_single = len(zoho_rows[idx].get("_awb_tokens") or []) <= 1
                    if prefer_single and not is_single:
                        continue
                    chosen_idx = idx
                    break
                if chosen_idx is not None:
                    break
            if chosen_idx is None:
                chosen_idx = candidates[0]

            matched_zoho_indices.add(chosen_idx)
            z = zoho_rows[chosen_idx]
            z_tokens = set(z.get("_awb_tokens") or ([z["Tracking Number/AWB"]] if z["Tracking Number/AWB"] else []))
            z_cnt = zoho_ca_counts.get((b_ckey, awb), 0)
            b_cnt = bill_ca_counts.get((b_ckey, awb), 0)
            is_dup = b_cnt > 1
            awb_mismatch = bool(z_tokens and awb not in z_tokens and base_awb not in z_tokens and match_method == "Order/Inv Ref")

            if is_dup:
                flag = "DUPLICATE BILL"
                status = "Duplicate Bill / AWB"
                rem = f"Same courier billed AWB {awb} {b_cnt} times (Zoho rows: {z_cnt})."
            elif awb_mismatch:
                flag = "AWB MISMATCH"
                status = "Matched (AWB Mismatch)"
                rem = f"Zoho AWB={z['Tracking Number/AWB']} vs Bill AWB={awb}"
            else:
                flag = "MATCHED"
                status = "Matched"
                rem = "RTO leg matched via base AWB" if match_method == "Base AWB (RTO Suffix)" else ""

            master_rows.append(build_row(z, b, status, flag, match_method, rem))
        else:
            other_z_couriers = sorted(
                {zoho_rows[i]["Courier Name"] for i in by_any_awb.get(awb, []) if zoho_rows[i]["Courier Name"]}
            )
            b_cnt = bill_ca_counts.get((b_ckey, awb), 0)
            is_dup_bill = b_cnt > 1
            if is_dup_bill:
                flag = "DUPLICATE BILL"
                status = "Duplicate Unmatched Bill"
                rem = f"Billed {b_cnt} times by {b['courier_group']} and not found in Zoho."
            else:
                flag = "AWB NOT IN ZOHO"
                status = "AWB Not Found in Zoho"
                rem = f"Billed by {b['courier_group']} but AWB not found in Zoho for this courier."
            if other_z_couriers:
                rem += f" (Note: AWB exists in Zoho under {', '.join(other_z_couriers)})"
            master_rows.append(build_row(None, b, status, flag, "Unmatched", rem))

    # 2. Add Zoho rows that had no matching courier bill
    for idx, z in enumerate(zoho_rows):
        if idx in matched_zoho_indices:
            continue
        awb = z["Tracking Number/AWB"]
        z_ckey = _canonical_courier_key(z["Courier Name"] or z["Logistics Partner Name"])
        z_tokens = z.get("_awb_tokens") or ([awb] if awb else [])
        max_z_dup = max((zoho_ca_counts.get((z_ckey, t), 0) for t in z_tokens), default=0)
        partner_label = z["Logistics Partner Name"] or z["Courier Name"] or "Unspecified"
        if not z["Invoice Number"] and not awb:
            flag = "UNINVOICED SO"
            status = "Uninvoiced SO"
            rem = "Sales Order has no Invoice Number or AWB in Zoho."
            method = "Uninvoiced"
        elif _is_zero_cost_partner(partner_label):
            flag = "ZERO COST (MATCHED)"
            status = "Zero Cost - Matched"
            rem = f"Zero-cost channel ('{partner_label}') — ₹0 bill expected."
            method = "Zero Cost Channel"
        elif not awb:
            flag = "MISSING AWB"
            status = "Missing AWB in Zoho"
            rem = "Tracking Number/AWB is blank in Zoho."
            method = "Unmatched"
        else:
            flag = "MISSING BILL"
            status = "Missing Bill"
            method = "Unmatched"
            if z.get("_category") == "Non-Courier":
                rem = f"'{partner_label}' has no manual cost entered."
            elif max_z_dup > 1:
                rem = f"Clubbed AWB ({max_z_dup} Zoho orders under {z['Courier Name']}), not found in uploaded courier bills."
            else:
                rem = "Shipped in Zoho with AWB, but no bill found in uploaded courier files."
        master_rows.append(build_row(z, None, status, flag, method, rem))

    flag_order = {
        "MATCHED": 0,
        "CLUBBED SHIPMENT": 1,
        "ZERO COST (MATCHED)": 2,
        "DUPLICATE BILL": 3,
        "AWB MISMATCH": 4,
        "MISSING AWB": 5,
        "AWB NOT IN ZOHO": 6,
        "MISSING BILL": 7,
        "NON-ORDER FEE": 8,
        "UNINVOICED SO": 9,
    }
    master_rows.sort(
        key=lambda r: (
            flag_order.get(r["AWB Flag"], 10),
            r["_club_group"] or r["Courier Name"],
            0 if r["_club_role"] == "leader" else (1 if r["_club_role"] == "member" else 2),
            r["Invoice Date"] or r["Shipment Connected Date"],
            r["Tracking Number/AWB"],
            r["SO"],
        )
    )

    exceptions = [
        r for r in master_rows if r["AWB Flag"] not in {"MATCHED", "CLUBBED SHIPMENT", "ZERO COST (MATCHED)", "UNINVOICED SO"}
    ]
    return master_rows, exceptions


def _infer_tab_from_zoho(z: dict[str, Any] | None) -> str:
    if not z:
        return "Other"
    cn = z["Courier Name"].lower()
    if "ashrey" in cn:
        return "Ashrey Logistics"
    if "bluedart" in cn or "blue dart" in cn:
        return "Blue dart"
    if "delhivery" in cn:
        return "Courier_Delhivery B2C"
    if "shiprocket" in cn:
        return "Shiprocket"
    if "sub solution" in cn:
        return "Sub Solutions Private Limited"
    if "shadowfax" in cn:
        return "Shadowfax"
    if "dtdc" in cn:
        return "DTDC"
    if "porter" in cn:
        return "Porter"
    return "Other"


def _style_header_row(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int, num_cols: int) -> None:
    ws.row_dimensions[row_idx].height = 24
    for c in range(1, num_cols + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER


def _auto_fit_columns(ws: openpyxl.worksheet.worksheet.Worksheet, max_width: int = 38) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col[:250]:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "123,456.78"
            longest = max(longest, min(len(val), max_width))
        ws.column_dimensions[col_letter].width = max(11, longest + 3)


def _apply_row_highlight(ws: openpyxl.worksheet.worksheet.Worksheet, r: int, num_cols: int, awb_flag: str, flag_col: int, awb_col: int) -> None:
    if awb_flag in {"OK", "MATCHED", "ZERO COST (MATCHED)"}:
        return
    if awb_flag in {"CLUBBED AWB", "CLUBBED SHIPMENT"}:
        row_fill = SOFT_BLUE_FILL
        badge_fill = BLUE_FILL
        badge_font = BLUE_FONT
    elif awb_flag in {
        "MISSING AWB",
        "AWB NOT IN ZOHO",
        "MISSING BILL",
        "AWB MISMATCH",
    }:
        row_fill = SOFT_RED_FILL
        badge_fill = RED_FILL
        badge_font = RED_FONT
    elif awb_flag in {"DUPLICATE AWB", "DUPLICATE BILL"}:
        row_fill = SOFT_YELLOW_FILL
        badge_fill = YELLOW_FILL
        badge_font = YELLOW_FONT
    else:
        row_fill = GREY_FILL
        badge_fill = GREY_FILL
        badge_font = GREY_FONT

    for c in range(1, num_cols + 1):
        ws.cell(r, c).fill = row_fill
    ws.cell(r, flag_col).fill = badge_fill
    ws.cell(r, flag_col).font = badge_font
    ws.cell(r, awb_col).fill = badge_fill
    ws.cell(r, awb_col).font = badge_font


def _merge_clubbed_rows(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    columns: list[str],
    club_groups: list[str],
    merge_col_names: set[str],
) -> None:
    """Vertically merge cost/weight columns for consecutive rows in the same clubbed group."""
    if not club_groups or not merge_col_names:
        return
    col_index = {h: i + 1 for i, h in enumerate(columns)}
    merge_cols = [col_index[name] for name in merge_col_names if name in col_index]
    if not merge_cols:
        return

    n = len(club_groups)
    i = 0
    while i < n:
        gid = club_groups[i]
        if not gid:
            i += 1
            continue
        j = i
        while j + 1 < n and club_groups[j + 1] == gid:
            j += 1
        if j > i:
            start_r = i + 2
            end_r = j + 2
            for c_idx in merge_cols:
                for r in range(start_r + 1, end_r + 1):
                    ws.cell(r, c_idx).value = None
                ws.merge_cells(start_row=start_r, start_column=c_idx, end_row=end_r, end_column=c_idx)
                ws.cell(start_r, c_idx).alignment = Alignment(horizontal="right", vertical="center")
        i = j + 1


def _write_table_sheet(
    wb: openpyxl.Workbook,
    title: str,
    columns: list[str],
    rows_data: list[list[Any]],
    *,
    currency_cols: set[str],
    pct_cols: set[str] | None = None,
    wt_cols: set[str] | None = None,
    flag_col_name: str | None = "AWB Flag",
    awb_col_name: str | None = "Tracking Number/AWB",
    awb_flags: list[str] | None = None,
    club_groups: list[str] | None = None,
    merge_col_names: set[str] | None = None,
) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(title[:31])
    pct_cols = pct_cols or set()
    wt_cols = wt_cols or set()

    for c_idx, h in enumerate(columns, start=1):
        ws.cell(1, c_idx, h)
    _style_header_row(ws, 1, len(columns))

    col_index = {h: i + 1 for i, h in enumerate(columns)}
    flag_col = col_index.get(flag_col_name or "")
    awb_col = col_index.get(awb_col_name or "")

    for r_offset, row_vals in enumerate(rows_data, start=2):
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(r_offset, c_idx, val)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            col_name = columns[c_idx - 1]
            if col_name in currency_cols:
                cell.number_format = NUM_FMT_CURR
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in pct_cols:
                cell.number_format = NUM_FMT_PCT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in wt_cols:
                cell.number_format = NUM_FMT_WT
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")

        if awb_flags and flag_col and awb_col:
            _apply_row_highlight(ws, r_offset, len(columns), awb_flags[r_offset - 2], flag_col, awb_col)

    if club_groups and merge_col_names:
        _merge_clubbed_rows(ws, columns, club_groups, merge_col_names)

    ws.freeze_panes = "A2"
    if rows_data:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(rows_data) + 1}"
    _auto_fit_columns(ws)
    return ws


def _write_master_subset_sheet(
    wb: openpyxl.Workbook,
    title: str,
    rows: list[dict[str, Any]],
    main_cols: list[str],
    *,
    merge_clubbed: bool = True,
) -> None:
    """Write Courier Main Sheet or a filtered view (Matched & Clubbed, Extra Billing, Missing in Bills, etc.)."""
    vals: list[list[Any]] = []
    flags: list[str] = []
    clubs: list[str] = []

    club_end_idx: dict[int, int] = {}
    if merge_clubbed:
        i_span = 0
        while i_span < len(rows):
            gid = rows[i_span].get("_club_group", "")
            if not gid:
                i_span += 1
                continue
            j_span = i_span
            while j_span + 1 < len(rows) and rows[j_span + 1].get("_club_group", "") == gid:
                j_span += 1
            if j_span > i_span:
                club_end_idx[i_span] = j_span
            i_span = j_span + 1

    for i_row, r in enumerate(rows):
        idx = i_row + 2
        if i_row in club_end_idx:
            end_excel_r = club_end_idx[i_row] + 2
            cost_pct_formula = f"=IFERROR(R{idx}/SUM(N{idx}:N{end_excel_r}),0)"
        else:
            cost_pct_formula = f"=IFERROR(R{idx}/N{idx},0)"
        vals.append(
            [
                r["SO"],
                r["Invoice Date"],
                r["Invoice Number"],
                r["Warehouse"],
                r["Customer Name"],
                r["Customer Type"],
                r["City Name"],
                r["Payment Terms"],
                r["Courier Name"],
                r["Logistics Partner Name"],
                r["Tracking Number/AWB"],
                r["Shipment Connected Date"],
                r["Shipment Status"],
                r["Invoice Value"],
                r["WT"],
                r["Forward Cost"],
                r["Reverse Cost"],
                f"=P{idx}+Q{idx}",
                cost_pct_formula,
                r["Recon Status"],
                r["AWB Flag"],
                r["Courier Invoice No"],
                r["Source File"],
                r["Zoho Source Tab"],
                r["Match Method"],
                r["Remarks"],
            ]
        )
        flags.append(r["AWB Flag"])
        clubs.append(r.get("_club_group", "") if merge_clubbed else "")

    _write_table_sheet(
        wb,
        title,
        main_cols,
        vals,
        currency_cols={"Invoice Value", "Forward Cost", "Reverse Cost", "Total Cost"},
        pct_cols={"Cost %"},
        wt_cols={"WT"},
        awb_flags=flags,
        club_groups=clubs if merge_clubbed else None,
        merge_col_names={"WT", "Forward Cost", "Reverse Cost", "Total Cost", "Cost %"} if merge_clubbed else None,
    )


def build_workbook(
    output_path: pathlib.Path,
    master_rows: list[dict[str, Any]],
    exceptions: list[dict[str, Any]],
    bill_records: list[dict[str, Any]],
    audit_log: list[dict[str, Any]],
    report_title: str = "Shipment Cost Reconciliation Summary",
) -> None:
    """Create the reconciled Excel workbook in the refined Cost Report format."""
    wb = openpyxl.Workbook()
    default_ws = wb.active

    # 1. Summary Sheet (formulas referencing Courier Main Sheet)
    ws_sum = wb.create_sheet("Summary")
    wb.remove(default_ws)
    _build_summary_sheet(ws_sum, master_rows, report_title=report_title)

    # 2. Harshit (Vendor Bills Tie-Out)
    _build_vendor_bills_sheet(wb, bill_records, master_rows)

    main_cols = ZOHO_COLUMNS + [
        "WT",
        "Forward Cost",
        "Reverse Cost",
        "Total Cost",
        "Cost %",
        "Recon Status",
        "AWB Flag",
        "Courier Invoice No",
        "Source File",
        "Zoho Source Tab",
        "Match Method",
        "Remarks",
    ]

    # 3. Courier Main Sheet (Master Sheet)
    _write_master_subset_sheet(wb, "Courier Main Sheet", master_rows, main_cols, merge_clubbed=True)

    # 4. Separate Reconciliation Outcome Tabs
    matched_rows = [r for r in master_rows if r["AWB Flag"] in {"MATCHED", "CLUBBED SHIPMENT", "ZERO COST (MATCHED)"}]
    awb_not_in_zoho_rows = [r for r in master_rows if r["AWB Flag"] in {"AWB NOT IN ZOHO", "NON-ORDER FEE"}]
    missing_bill_rows = [r for r in master_rows if r["AWB Flag"] == "MISSING BILL" or (r["AWB Flag"] == "MISSING AWB" and r["SO"])]
    dup_mismatch_rows = [r for r in master_rows if r["AWB Flag"] in {"DUPLICATE BILL", "AWB MISMATCH"} or (r["AWB Flag"] == "MISSING AWB" and not r["SO"])]

    _write_master_subset_sheet(wb, "Matched & Clubbed", matched_rows, main_cols, merge_clubbed=True)
    _write_master_subset_sheet(wb, "AWB Not Found in Zoho", awb_not_in_zoho_rows, main_cols, merge_clubbed=False)
    _write_master_subset_sheet(wb, "Missing Bills", missing_bill_rows, main_cols, merge_clubbed=False)
    if dup_mismatch_rows:
        _write_master_subset_sheet(wb, "Duplicate Bills", dup_mismatch_rows, main_cols, merge_clubbed=False)

    # 5. Individual Courier Tabs (preserving Zoho A:N + Forward/Reverse/Total + courier details)
    courier_tabs = [
        ("Ashrey Logistics", ["FORWARDING AGENT", "Basic Amount", "FSC", "DOCKET CHARGES", "FOV", "Green tax", "COD Charges", "ODA", "RTO", "Appointment", "RVP", "PACKAGES", "DD"]),
        ("Blue dart", ["CCUSTCODE", "CORGAREA", "CDSTAREA", "NFREIGHT", "NFSAMT", "NCAFAMT", "NDOCCHRG", "NFODCHRG", "NODACHRG"]),
        ("Courier_Delhivery B2C", ["freight_base", "vas_other", "zone", "charge_DL", "charge_RTO", "charge_DTO", "charge_COD", "charge_FS"]),
        ("Shadowfax", ["Period"]),
        ("Shiprocket", ["SubCourier", "Forward charges", "RTO Charges", "COD Charges"]),
        ("DTDC", []),
        ("Porter", ["city", "vehicle_type", "customer_gstin", "customer_remarks"]),
        ("Sub Solutions Private Limited", ["consignee_company_name", "Base Chrg.", "Docket", "ROV-Owner", "Environment", "Freight Chrg.", "FSC", "Extra Vehicle"]),
        ("Manual & Local Carriers", []),
    ]

    for tab_name, detail_cols in courier_tabs:
        tab_rows = [r for r in master_rows if r["_courier_tab"] == tab_name]
        if not tab_rows:
            continue
        cols = ZOHO_COLUMNS + [
            "WT",
            "Forward Cost",
            "Reverse Cost",
            "Total Cost",
            "Taxable Amt",
            "GST",
            "Recon Status",
            "AWB Flag",
            "Courier Invoice No",
        ] + detail_cols
        vals = []
        flags = []
        tab_clubs = []
        for idx, r in enumerate(tab_rows, start=2):
            base = [
                r["SO"],
                r["Invoice Date"],
                r["Invoice Number"],
                r["Warehouse"],
                r["Customer Name"],
                r["Customer Type"],
                r["City Name"],
                r["Payment Terms"],
                r["Courier Name"],
                r["Logistics Partner Name"],
                r["Tracking Number/AWB"],
                r["Shipment Connected Date"],
                r["Shipment Status"],
                r["Invoice Value"],
                r["WT"],
                r["Forward Cost"],
                r["Reverse Cost"],
                f"=P{idx}+Q{idx}",
                r["_taxable"],
                r["_gst"],
                r["Recon Status"],
                r["AWB Flag"],
                r["Courier Invoice No"],
            ]
            extra = [r["_details"].get(dc, "") for dc in detail_cols]
            vals.append(base + extra)
            flags.append(r["AWB Flag"])
            tab_clubs.append(r.get("_club_group", ""))

        curr_set = {"Invoice Value", "Forward Cost", "Reverse Cost", "Total Cost", "Taxable Amt", "GST"} | {
            dc for dc in detail_cols if dc not in {"FORWARDING AGENT", "DD", "CCUSTCODE", "CORGAREA", "CDSTAREA", "zone", "Period", "SubCourier", "city", "vehicle_type", "customer_gstin", "customer_remarks", "consignee_company_name", "Bill Group ID", "Remarks"}
        }
        _write_table_sheet(
            wb,
            tab_name,
            cols,
            vals,
            currency_cols=curr_set,
            wt_cols={"WT", "PACKAGES"},
            awb_flags=flags,
            club_groups=tab_clubs,
            merge_col_names={"WT", "Forward Cost", "Reverse Cost", "Total Cost", "Taxable Amt", "GST"},
        )

    # 6. Audit Log sheet
    audit_cols = ["Source File", "Courier Group", "Rows Kept", "Rows Skipped / Deduplicated", "Bill Total (INR)", "Notes"]
    audit_vals = [
        [a["file"], a["courier"], a["rows_kept"], a["rows_skipped"], a["total_amount"], a["note"]]
        for a in audit_log
    ]
    _write_table_sheet(
        wb,
        "Audit Log",
        audit_cols,
        audit_vals,
        currency_cols={"Bill Total (INR)"},
        flag_col_name=None,
        awb_col_name=None,
    )

    wb.save(output_path)


def _fulfilment_type(courier_name: str) -> str:
    """Classify a Courier Name into the high-level Fulfilment Cost bucket."""
    cl = courier_name.lower()
    if "porter" in cl:
        return "Porter"
    if cl.startswith("courier_") or any(
        k in cl for k in ("ashrey", "bluedart", "blue dart", "delhivery", "shadowfax", "shiprocket", "sub solution", "dtdc")
    ):
        return "Courier"
    if cl.startswith("local_") or "tempo" in cl:
        return "Local"
    if cl.startswith("intercity_") or "ftl" in cl or "ptl" in cl:
        return "Intercity"
    return "Dropship / Amazon / Other"


def _build_summary_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    master_rows: list[dict[str, Any]],
    report_title: str = "Shipment Cost Reconciliation Summary",
) -> None:
    """Build live formula-based executive Summary sheet matching Cost Report layout."""
    last_row = max(len(master_rows) + 1, 2)
    ws["A1"] = report_title
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")

    # Section 1: By Courier / Partner Name (Total Bill Cost vs Reconciled Matched Cost)
    ws["A3"] = "1. Courier-wise Bill Cost vs. Reconciled Cost Breakdown"
    ws["A3"].font = SUBHEADER_FONT
    hdr1 = [
        "Courier Name",
        "Fulfilment Type",
        "Total Rows",
        "Matched",
        "Duplicate AWB",
        "Missing / Unmatched",
        "Invoice Amount",
        "Forward Cost",
        "Reverse Cost",
        "Total Bill Cost",
        "Reconciled Matched Cost",
        "Duplicate Cost",
        "Unmatched Bill Cost",
        "Cost %",
    ]
    for c, h in enumerate(hdr1, start=1):
        ws.cell(4, c, h)
    _style_header_row(ws, 4, len(hdr1))

    couriers = sorted({r["Courier Name"] or "(Blank)" for r in master_rows})
    r_idx = 5
    for cname in couriers:
        ws.cell(r_idx, 1, cname)
        ws.cell(r_idx, 2, _fulfilment_type(cname))
        ws.cell(r_idx, 3, f'=COUNTIF(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx})')
        ws.cell(
            r_idx,
            4,
            f'=COUNTIFS(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "MATCHED")'
            f'+COUNTIFS(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "CLUBBED SHIPMENT")'
            f'+COUNTIFS(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "ZERO COST (MATCHED)")'
            f'+COUNTIFS(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "AWB MISMATCH")',
        )
        ws.cell(r_idx, 5, f'=COUNTIFS(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "DUPLICATE BILL")')
        ws.cell(r_idx, 6, f'=C{r_idx}-D{r_idx}-E{r_idx}')
        ws.cell(r_idx, 7, f'=SUMIF(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$N$2:$N${last_row})')
        ws.cell(r_idx, 8, f'=SUMIF(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$P$2:$P${last_row})')
        ws.cell(r_idx, 9, f'=SUMIF(\'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$Q$2:$Q${last_row})')
        ws.cell(r_idx, 10, f'=H{r_idx}+I{r_idx}')
        ws.cell(
            r_idx,
            11,
            f'=SUMIFS(\'Courier Main Sheet\'!$P$2:$P${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "MATCHED")'
            f'+SUMIFS(\'Courier Main Sheet\'!$Q$2:$Q${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "MATCHED")'
            f'+SUMIFS(\'Courier Main Sheet\'!$P$2:$P${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "CLUBBED SHIPMENT")'
            f'+SUMIFS(\'Courier Main Sheet\'!$Q$2:$Q${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "CLUBBED SHIPMENT")'
            f'+SUMIFS(\'Courier Main Sheet\'!$P$2:$P${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "AWB MISMATCH")'
            f'+SUMIFS(\'Courier Main Sheet\'!$Q$2:$Q${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "AWB MISMATCH")',
        )
        ws.cell(
            r_idx,
            12,
            f'=SUMIFS(\'Courier Main Sheet\'!$P$2:$P${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "DUPLICATE BILL")'
            f'+SUMIFS(\'Courier Main Sheet\'!$Q$2:$Q${last_row}, \'Courier Main Sheet\'!$I$2:$I${last_row}, A{r_idx}, \'Courier Main Sheet\'!$U$2:$U${last_row}, "DUPLICATE BILL")',
        )
        ws.cell(r_idx, 13, f'=J{r_idx}-K{r_idx}-L{r_idx}')
        ws.cell(r_idx, 14, f'=IFERROR(J{r_idx}/G{r_idx}, 0)')
        for c in range(1, 15):
            cell = ws.cell(r_idx, c)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if 3 <= c <= 6:
                cell.number_format = NUM_FMT_INT
            elif 7 <= c <= 13:
                cell.number_format = NUM_FMT_CURR
            elif c == 14:
                cell.number_format = NUM_FMT_PCT
        r_idx += 1

    # Grand Total Row for Section 1
    end1 = max(r_idx - 1, 5)
    ws.cell(r_idx, 1, "Grand Total")
    ws.cell(r_idx, 2, "")
    for c in range(3, 14):
        col_l = get_column_letter(c)
        ws.cell(r_idx, c, f"=SUM({col_l}5:{col_l}{end1})")
    ws.cell(r_idx, 14, f"=IFERROR(J{r_idx}/G{r_idx}, 0)")
    for c in range(1, 15):
        cell = ws.cell(r_idx, c)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = CELL_BORDER
        if 3 <= c <= 6:
            cell.number_format = NUM_FMT_INT
        elif 7 <= c <= 13:
            cell.number_format = NUM_FMT_CURR
        elif c == 14:
            cell.number_format = NUM_FMT_PCT

    # Section 2: Fulfilment Cost Summary (matching October 2026 Cost Report layout)
    sec_ful_start = r_idx + 3
    ws.cell(sec_ful_start - 1, 1, "2. Fulfilment Cost Summary").font = SUBHEADER_FONT
    hdr_ful = [
        "Shipment Type",
        "Total Rows",
        "Matched",
        "Invoice Amount",
        "Total Bill Cost",
        "Reconciled Matched Cost",
        "Unmatched Bill Cost",
        "Cost %",
    ]
    for c, h in enumerate(hdr_ful, start=1):
        ws.cell(sec_ful_start, c, h)
    _style_header_row(ws, sec_ful_start, len(hdr_ful))

    rf = sec_ful_start + 1
    for ftype in ("Courier", "Local", "Porter", "Intercity", "Dropship / Amazon / Other"):
        ws.cell(rf, 1, ftype)
        ws.cell(rf, 2, f"=SUMIF($B$5:$B${end1}, A{rf}, $C$5:$C${end1})")
        ws.cell(rf, 3, f"=SUMIF($B$5:$B${end1}, A{rf}, $D$5:$D${end1})")
        ws.cell(rf, 4, f"=SUMIF($B$5:$B${end1}, A{rf}, $G$5:$G${end1})")
        ws.cell(rf, 5, f"=SUMIF($B$5:$B${end1}, A{rf}, $J$5:$J${end1})")
        ws.cell(rf, 6, f"=SUMIF($B$5:$B${end1}, A{rf}, $K$5:$K${end1})")
        ws.cell(rf, 7, f"=SUMIF($B$5:$B${end1}, A{rf}, $M$5:$M${end1})")
        ws.cell(rf, 8, f"=IFERROR(E{rf}/D{rf}, 0)")
        for c in range(1, 9):
            cell = ws.cell(rf, c)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if c in (2, 3):
                cell.number_format = NUM_FMT_INT
            elif 4 <= c <= 7:
                cell.number_format = NUM_FMT_CURR
            elif c == 8:
                cell.number_format = NUM_FMT_PCT
        rf += 1

    ws.cell(rf, 1, "Grand Total")
    for c in range(2, 8):
        col_l = get_column_letter(c)
        ws.cell(rf, c, f"=SUM({col_l}{sec_ful_start + 1}:{col_l}{rf - 1})")
    ws.cell(rf, 8, f"=IFERROR(E{rf}/D{rf}, 0)")
    for c in range(1, 9):
        cell = ws.cell(rf, c)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = CELL_BORDER
        if c in (2, 3):
            cell.number_format = NUM_FMT_INT
        elif 4 <= c <= 7:
            cell.number_format = NUM_FMT_CURR
        elif c == 8:
            cell.number_format = NUM_FMT_PCT

    # Section 3: By AWB Flag
    sec2_start = rf + 3
    ws.cell(sec2_start - 1, 1, "3. Reconciliation Health (AWB Flags)").font = SUBHEADER_FONT
    hdr2 = ["AWB Flag", "Row Count", "Invoice Value", "Forward Cost", "Reverse Cost", "Total Cost"]
    for c, h in enumerate(hdr2, start=1):
        ws.cell(sec2_start, c, h)
    _style_header_row(ws, sec2_start, len(hdr2))

    flags_order = [
        "MATCHED",
        "CLUBBED SHIPMENT",
        "ZERO COST (MATCHED)",
        "DUPLICATE BILL",
        "AWB NOT IN ZOHO",
        "MISSING BILL",
        "MISSING AWB",
        "AWB MISMATCH",
        "NON-ORDER FEE",
        "UNINVOICED SO",
    ]
    present_flags = [f for f in flags_order if any(r["AWB Flag"] == f for r in master_rows)]
    r2 = sec2_start + 1
    for fl in present_flags:
        ws.cell(r2, 1, fl)
        ws.cell(r2, 2, f'=COUNTIF(\'Courier Main Sheet\'!$U$2:$U${last_row}, A{r2})')
        ws.cell(r2, 3, f'=SUMIF(\'Courier Main Sheet\'!$U$2:$U${last_row}, A{r2}, \'Courier Main Sheet\'!$N$2:$N${last_row})')
        ws.cell(r2, 4, f'=SUMIF(\'Courier Main Sheet\'!$U$2:$U${last_row}, A{r2}, \'Courier Main Sheet\'!$P$2:$P${last_row})')
        ws.cell(r2, 5, f'=SUMIF(\'Courier Main Sheet\'!$U$2:$U${last_row}, A{r2}, \'Courier Main Sheet\'!$Q$2:$Q${last_row})')
        ws.cell(r2, 6, f'=D{r2}+E{r2}')
        for c in range(1, 7):
            cell = ws.cell(r2, c)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if c == 2:
                cell.number_format = NUM_FMT_INT
            elif c >= 3:
                cell.number_format = NUM_FMT_CURR
        if fl == "DUPLICATE BILL":
            ws.cell(r2, 1).fill = YELLOW_FILL
            ws.cell(r2, 1).font = YELLOW_FONT
        elif fl == "CLUBBED SHIPMENT":
            ws.cell(r2, 1).fill = BLUE_FILL
            ws.cell(r2, 1).font = BLUE_FONT
        elif fl in {"MISSING AWB", "AWB NOT IN ZOHO", "MISSING BILL", "AWB MISMATCH"}:
            ws.cell(r2, 1).fill = RED_FILL
            ws.cell(r2, 1).font = RED_FONT
        elif fl in {"MATCHED", "ZERO COST (MATCHED)"}:
            ws.cell(r2, 1).fill = GREEN_FILL
            ws.cell(r2, 1).font = GREEN_FONT
        elif fl in {"NON-ORDER FEE", "UNINVOICED SO"}:
            ws.cell(r2, 1).fill = GREY_FILL
            ws.cell(r2, 1).font = GREY_FONT
        r2 += 1

    _auto_fit_columns(ws)


def _build_vendor_bills_sheet(
    wb: openpyxl.Workbook,
    bill_records: list[dict[str, Any]],
    master_rows: list[dict[str, Any]],
) -> None:
    """Build the vendor-level bill summary (`Harshit`) tying out `Done/` totals."""
    by_courier: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"files": set(), "rows": 0, "taxable": 0.0, "gst": 0.0, "total": 0.0, "fwd": 0.0, "rev": 0.0, "matched": 0.0, "unmatched": 0.0}
    )
    for b in bill_records:
        d = by_courier[b["courier_group"]]
        d["files"].add(b["source_file"])
        d["rows"] += 1
        d["taxable"] += b["taxable_amount"]
        d["gst"] += b["gst_amount"]
        d["total"] += b["total_amount"]
        d["fwd"] += b["forward_cost"]
        d["rev"] += b["reverse_cost"]

    for r in master_rows:
        if r["Source File"]:
            d = by_courier[r["_courier_group"]]
            if r["AWB Flag"] in {"MATCHED", "CLUBBED SHIPMENT", "DUPLICATE BILL", "AWB MISMATCH"} and r["Recon Status"] not in {"AWB Not Found in Zoho", "Duplicate Unmatched Bill"}:
                d["matched"] += r["Total Cost"]
            else:
                d["unmatched"] += r["Total Cost"]

    cols = [
        "Vendor / Courier Group",
        "Bill Rows",
        "Taxable Amount",
        "GST",
        "Total Billed (Incl GST)",
        "Forward Cost",
        "Reverse Cost",
        "Matched to Zoho",
        "Unmatched / Non-Order",
        "Match %",
        "Source Files",
    ]
    rows_vals = []
    for idx_k, k in enumerate(sorted(by_courier), start=2):
        d = by_courier[k]
        rows_vals.append(
            [
                k,
                d["rows"],
                round(d["taxable"], 2),
                round(d["gst"], 2),
                round(d["total"], 2),
                round(d["fwd"], 2),
                round(d["rev"], 2),
                round(d["matched"], 2),
                round(d["unmatched"], 2),
                f"=IFERROR(H{idx_k}/E{idx_k},0)",
                ", ".join(sorted(d["files"])),
            ]
        )

    ws = _write_table_sheet(
        wb,
        "Harshit (Vendor Bills)",
        cols,
        rows_vals,
        currency_cols={"Taxable Amount", "GST", "Total Billed (Incl GST)", "Forward Cost", "Reverse Cost", "Matched to Zoho", "Unmatched / Non-Order"},
        pct_cols={"Match %"},
        flag_col_name=None,
        awb_col_name=None,
    )
    # Add Grand Total row at bottom
    tot_r = len(rows_vals) + 2
    ws.cell(tot_r, 1, "Grand Total")
    for c in range(2, 10):
        col_l = get_column_letter(c)
        ws.cell(tot_r, c, f"=SUM({col_l}2:{col_l}{tot_r - 1})")
    ws.cell(tot_r, 10, f"=IFERROR(H{tot_r}/E{tot_r},0)")
    for c in range(1, 12):
        cell = ws.cell(tot_r, c)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = CELL_BORDER
        if c == 2:
            cell.number_format = NUM_FMT_INT
        elif 3 <= c <= 9:
            cell.number_format = NUM_FMT_CURR
        elif c == 10:
            cell.number_format = NUM_FMT_PCT


def run_reconciliation(
    bill_records: list[dict[str, Any]],
    audit_log: list[dict[str, Any]],
    zoho_rows: list[dict[str, Any]],
    output_path: pathlib.Path,
    report_title: str = "October 2026 Shipment Cost Reconciliation Summary",
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Execute reconciliation and write the formatted Excel report."""
    master_rows, exceptions = reconcile_records(bill_records, zoho_rows)
    build_workbook(
        output_path,
        master_rows,
        exceptions,
        bill_records,
        audit_log,
        report_title=report_title,
    )
    return master_rows, exceptions


def main() -> None:
    parser = argparse.ArgumentParser(description="Reconcile Done/ courier bills with Zoho Books data.")
    parser.add_argument("--done-dir", type=pathlib.Path, default=pathlib.Path("Done"))
    parser.add_argument("--cost-report", type=pathlib.Path, default=pathlib.Path("October 2026 Cost Report.xlsx"))
    parser.add_argument("--zoho-file", type=pathlib.Path, default=None, help="Optional standalone Zoho Books CSV/XLSX export.")
    parser.add_argument("--output", type=pathlib.Path, default=pathlib.Path("Reconciled_Cost_Report.xlsx"))
    parser.add_argument("--title", type=str, default="October 2026 Shipment Cost Reconciliation Summary")
    args = parser.parse_args()

    bill_records, audit_log = load_all_courier_bills(args.done_dir)
    if args.zoho_file:
        zoho_rows = load_zoho_from_export(args.zoho_file)
    else:
        zoho_rows = load_zoho_from_cost_report(args.cost_report)

    master_rows, _ = run_reconciliation(bill_records, audit_log, zoho_rows, args.output, report_title=args.title)

    flag_counts = Counter(r["AWB Flag"] for r in master_rows)
    print(f"Loaded {len(bill_records)} bill lines from '{args.done_dir}' and {len(zoho_rows)} Zoho rows.")
    print(f"Written reconciled workbook: {args.output.resolve()}")
    print("AWB Flag summary:", dict(flag_counts))
    print(
        f"Total Forward Cost: {sum(r['Forward Cost'] for r in master_rows):,.2f} | "
        f"Total Reverse Cost: {sum(r['Reverse Cost'] for r in master_rows):,.2f} | "
        f"Grand Total Cost: {sum(r['Total Cost'] for r in master_rows):,.2f}"
    )


if __name__ == "__main__":
    main()
