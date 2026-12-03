"""Loader for Zoho Books Sales Order / Invoice dispatch data.

Supports extracting Zoho dispatch columns (A:N) from an existing Cost Report
workbook (such as `October 2026 Cost Report.xlsx`) or from a standalone Zoho
Books CSV/XLSX export.
"""

from __future__ import annotations

import datetime as dt
import pathlib
import re
from typing import Any

import openpyxl

from courier_parsers import clean_str, norm_awb, read_csv_dicts, to_date_str, to_float

ZOHO_COLUMNS = [
    "SO",
    "Invoice Date",
    "Invoice Number",
    "Warehouse",
    "Customer Name",
    "Customer Type",
    "City Name",
    "Payment Terms",
    "Courier Name",
    "Logistics Partner Name",
    "Tracking Number/AWB",
    "Shipment Connected Date",
    "Shipment Status",
    "Invoice Value",
]

EXCEL_EPOCH = dt.datetime(1899, 12, 30)

RECONCILED_COURIER_KEYWORDS = (
    "ashrey",
    "bluedart",
    "delhivery",
    "dtdc",
    "porter",
    "shadowfax",
    "shiprocket",
    "subsolution",
)

WAREHOUSE_CODE_MAP = {
    "C": "Chennai",
    "M": "Mumbai",
    "N": "Noida",
    "K": "Kolkata",
    "B": "Bangalore",
}

ZOHO_HEADER_ALIASES = {
    "so": "SO",
    "so no": "SO",
    "sales order": "SO",
    "sales order number": "SO",
    "sales order#": "SO",
    "invoice date": "Invoice Date",
    "invoice number": "Invoice Number",
    "invoice#": "Invoice Number",
    "warehouse": "Warehouse",
    "customer name": "Customer Name",
    "customer type": "Customer Type",
    "business/customer": "Customer Type",
    "city name": "City Name",
    "shipping city": "Shipping City",
    "shipping state": "Shipping State",
    "payment terms": "Payment Terms",
    "courier name": "Courier Name",
    "logistics partner name": "Logistics Partner Name",
    "carrier name": "Logistics Partner Name",
    "tracking number/awb": "Tracking Number/AWB",
    "tracking number": "Tracking Number/AWB",
    "awb": "Tracking Number/AWB",
    "awb number": "Tracking Number/AWB",
    "shipment connected date": "Shipment Connected Date",
    "date of shipment created date": "Shipment Connected Date",
    "shipment status": "Shipment Status",
    "status": "Shipment Status",
    "invoice value": "Invoice Value",
    "total": "Invoice Value",
}


def parse_zoho_date(val: Any) -> str:
    """Convert datetime, Excel serial float/int, or date string into YYYY-MM-DD."""
    if val is None or val == "":
        return ""
    if isinstance(val, (int, float)) and 30000 < float(val) < 70000:
        return (EXCEL_EPOCH + dt.timedelta(days=float(val))).strftime("%Y-%m-%d")
    return to_date_str(val)


def split_invoice_tokens(inv_str: str) -> list[str]:
    """Split comma-separated invoice numbers into normalized lookup tokens."""
    if not inv_str:
        return []
    tokens = []
    for part in inv_str.split(","):
        t = clean_str(part).upper().replace(" ", "")
        if t:
            tokens.append(t)
    return tokens


def split_awb_tokens(awb_str: str) -> list[str]:
    """Split comma/semicolon-separated AWBs or CRNs into normalized tokens."""
    cleaned = clean_str(awb_str)
    if not cleaned:
        return []
    tokens: list[str] = []
    seen: set[str] = set()
    for part in re.split(r"[,;\n]+", cleaned):
        tok = norm_awb(part)
        if tok and tok not in seen:
            seen.add(tok)
            tokens.append(tok)
    return tokens


def _infer_warehouse(so_no: str, inv_no: str) -> str:
    """Infer warehouse location from SO or Invoice number prefix."""
    so_u = so_no.upper()
    if len(so_u) >= 3 and so_u.startswith("SO") and so_u[2] in WAREHOUSE_CODE_MAP:
        return WAREHOUSE_CODE_MAP[so_u[2]]
    inv_u = inv_no.upper()
    if inv_u and inv_u[0] in WAREHOUSE_CODE_MAP:
        return WAREHOUSE_CODE_MAP[inv_u[0]]
    return ""


def _derive_courier_group(partner: str, explicit_courier: str) -> str:
    """Map Zoho Carrier Name / Logistics Partner Name to canonical Courier Name."""
    if explicit_courier:
        return explicit_courier
    if not partner:
        return ""
    pl = partner.lower().replace(" ", "").replace("_", "")
    if "ashrey" in pl:
        return "Courier_Ashrey Logistics"
    if "subsolution" in pl:
        return "Courier_Sub Solutions"
    if "porter" in pl:
        return "Local_Porter"
    return partner


def _classify_category(courier_name: str, partner: str) -> str:
    """Classify row as Porter, Courier (one of the 7 reconciled partners), or Non-Courier."""
    combined = f"{courier_name} {partner}".lower().replace(" ", "").replace("_", "")
    if "porter" in combined:
        return "Porter"
    for kw in RECONCILED_COURIER_KEYWORDS:
        if kw in combined:
            return "Courier"
    return "Non-Courier"


def _normalize_zoho_row(
    raw_map: dict[str, Any],
    *,
    source_tab: str,
    category: str | None = None,
) -> dict[str, Any]:
    inv_no = clean_str(raw_map.get("Invoice Number"))
    so_no = clean_str(raw_map.get("SO"))
    awb_tokens = split_awb_tokens(clean_str(raw_map.get("Tracking Number/AWB")))
    awb_display = ",".join(awb_tokens)
    partner = clean_str(raw_map.get("Logistics Partner Name"))
    courier_name = _derive_courier_group(partner, clean_str(raw_map.get("Courier Name")))
    warehouse = clean_str(raw_map.get("Warehouse")) or _infer_warehouse(so_no, inv_no)

    city_name = clean_str(raw_map.get("City Name"))
    if not city_name:
        ship_city = clean_str(raw_map.get("Shipping City"))
        ship_state = clean_str(raw_map.get("Shipping State"))
        if ship_state and ship_city:
            city_name = f"{ship_state}_{ship_city}"
        else:
            city_name = ship_city or ship_state

    resolved_category = category or _classify_category(courier_name, partner)
    return {
        "SO": so_no,
        "Invoice Date": parse_zoho_date(raw_map.get("Invoice Date")),
        "Invoice Number": inv_no,
        "Warehouse": warehouse,
        "Customer Name": clean_str(raw_map.get("Customer Name")),
        "Customer Type": clean_str(raw_map.get("Customer Type")),
        "City Name": city_name,
        "Payment Terms": clean_str(raw_map.get("Payment Terms")),
        "Courier Name": courier_name,
        "Logistics Partner Name": partner or courier_name,
        "Tracking Number/AWB": awb_display,
        "Shipment Connected Date": parse_zoho_date(raw_map.get("Shipment Connected Date")),
        "Shipment Status": clean_str(raw_map.get("Shipment Status")),
        "Invoice Value": round(to_float(raw_map.get("Invoice Value")), 2),
        "_source_tab": source_tab,
        "_category": resolved_category,
        "_inv_tokens": split_invoice_tokens(inv_no),
        "_awb_tokens": awb_tokens,
        "_so_token": so_no.upper().replace(" ", ""),
    }


def load_zoho_from_cost_report(
    report_path: pathlib.Path,
    tabs: tuple[str, ...] = ("Courier Main Sheet", "Porter"),
) -> list[dict[str, Any]]:
    """Extract Zoho SO/Invoice dispatch rows from tabs in an existing Cost Report workbook."""
    wb = openpyxl.load_workbook(report_path, read_only=True, data_only=True)
    rows: list[dict[str, Any]] = []
    try:
        for tab in tabs:
            if tab not in wb.sheetnames:
                continue
            ws = wb[tab]
            raw_headers = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
            headers = [clean_str(h) for h in raw_headers]
            category = "Porter" if tab == "Porter" else "Courier"
            for raw in ws.iter_rows(min_row=2, values_only=True):
                if not raw or all(x is None or str(x).strip() == "" for x in raw[:14]):
                    continue
                row_map = {headers[i]: raw[i] for i in range(min(len(headers), len(raw))) if headers[i]}
                rows.append(_normalize_zoho_row(row_map, source_tab=tab, category=category))
    finally:
        wb.close()
    return rows


def load_zoho_from_export(export_path: pathlib.Path) -> list[dict[str, Any]]:
    """Load Zoho dispatch data from a standalone CSV or XLSX export."""
    ext = export_path.suffix.lower()
    raw_rows: list[dict[str, Any]] = []
    if ext == ".csv":
        raw_rows = read_csv_dicts(export_path)
    elif ext in {".xlsx", ".xlsm"}:
        wb = openpyxl.load_workbook(export_path, read_only=True, data_only=True)
        if "Courier Main Sheet" in wb.sheetnames:
            wb.close()
            return load_zoho_from_cost_report(export_path, tabs=("Courier Main Sheet", "Porter"))
        ws = wb[wb.sheetnames[0]]
        headers = [clean_str(h) for h in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        for raw in ws.iter_rows(min_row=2, values_only=True):
            if not raw or all(x is None or str(x).strip() == "" for x in raw):
                continue
            raw_rows.append({headers[i]: raw[i] for i in range(min(len(headers), len(raw))) if headers[i]})
        wb.close()
    else:
        raise ValueError(f"Unsupported Zoho export format: {export_path}")

    normalized: list[dict[str, Any]] = []
    for raw in raw_rows:
        mapped: dict[str, Any] = {}
        for k, v in raw.items():
            canonical = ZOHO_HEADER_ALIASES.get(clean_str(k).lower(), clean_str(k))
            if canonical and (canonical not in mapped or clean_str(mapped.get(canonical)) == ""):
                mapped[canonical] = v
        normalized.append(_normalize_zoho_row(mapped, source_tab=export_path.name))
    return normalized
