"""Parsers for courier billing files (.csv, .xlsx, .xlsb).

Supports parsing both from the `Done/` directory layout and from arbitrary
lists of uploaded files per courier (e.g., from the Streamlit monthly UI).
Strips Excel `="..."` wrappers, skips summary/total rows, deduplicates known
overlapping exports, and splits Forward vs. Reverse Cost.
"""

from __future__ import annotations

import csv
import datetime as dt
import pathlib
from typing import Any, Iterable

import openpyxl


HEADER_DETECTION_TOKENS = {
    "awd no.",
    "awb no.",
    "awb no",
    "awb number",
    "awb code",
    "awb",
    "cawbno",
    "waybill_num",
    "waybill_order_id",
    "crn",
    "number",
    "consignment no",
    "consignment number",
    "cn no",
    "docket no",
    "sr no.",
    "crf id",
    "item name",
}


def clean_str(val: Any) -> str:
    """Normalize text values, stripping Excel `="..."` wrappers, Zoho null placeholders, and `.0`."""
    if val is None:
        return ""
    if isinstance(val, float):
        if val != val:  # NaN
            return ""
        if val.is_integer():
            return str(int(val))
    s = str(val).strip()
    if s.lower() in {"-no value-", "nan", "none", "null"}:
        return ""
    if s.startswith('="') and s.endswith('"'):
        s = s[2:-1].strip()
    if s.endswith(".0") and s[:-2].lstrip("-").isdigit():
        s = s[:-2]
    return s


def norm_header(val: Any) -> str:
    """Collapse newlines/multi-spaces in header labels."""
    return " ".join(clean_str(val).split())


def norm_awb(val: Any) -> str:
    """Normalize an AWB / CRN / tracking ID for matching."""
    return "".join(clean_str(val).upper().split())


def _ci_row(row: dict[str, Any]) -> dict[str, Any]:
    """Build a case-insensitive trimmed lookup view for a tabular row."""
    return {norm_header(k).lower(): v for k, v in row.items() if norm_header(k)}


def _get_ci(ci: dict[str, Any], *keys: str) -> Any:
    """Return the first non-empty value for any candidate lowercase/case-insensitive column name."""
    for key in keys:
        kl = norm_header(key).lower()
        if kl in ci and clean_str(ci[kl]) != "":
            return ci[kl]
    for key in keys:
        kl = norm_header(key).lower()
        if kl in ci:
            return ci[kl]
    return None


def _has_col(cols_lower: set[str], *keys: str) -> bool:
    return any(norm_header(k).lower() in cols_lower for k in keys)


def _rows_from_grid(grid: Iterable[tuple[Any, ...] | list[Any]]) -> list[dict[str, Any]]:
    """Detect the real header row in the first 15 rows and convert rows to dicts."""
    buffered: list[tuple[Any, ...]] = []
    it = iter(grid)
    for _ in range(15):
        row = next(it, None)
        if row is None:
            break
        buffered.append(tuple(row))
    if not buffered:
        return []

    header_idx = 0
    best_score = -1
    first_nonempty: int | None = None
    for idx, row in enumerate(buffered):
        normed = [norm_header(c) for c in row]
        nonempty_count = sum(1 for h in normed if h)
        if nonempty_count == 0:
            continue
        if first_nonempty is None:
            first_nonempty = idx
        score = sum(1 for h in normed if h.lower() in HEADER_DETECTION_TOKENS)
        if score > best_score:
            best_score = score
            header_idx = idx
    if best_score <= 0 and first_nonempty is not None:
        header_idx = first_nonempty

    headers = [norm_header(h) for h in buffered[header_idx]]
    rows: list[dict[str, Any]] = []
    for raw in buffered[header_idx + 1 :]:
        if raw and any(x is not None and str(x).strip() != "" for x in raw):
            rows.append({headers[i]: raw[i] for i in range(min(len(headers), len(raw))) if headers[i]})
    for raw in it:
        if raw and any(x is not None and str(x).strip() != "" for x in raw):
            rows.append({headers[i]: raw[i] for i in range(min(len(headers), len(raw))) if headers[i]})
    return rows


def to_float(val: Any) -> float:
    """Safely convert numeric cells (including comma-formatted strings) to float."""
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = clean_str(val).replace(",", "")
    if not s or s in {"-", "#N/A", "#DIV/0!", "NA", "N/A"}:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def to_date_str(val: Any) -> str:
    """Normalize date/datetime values (and Excel date serials) into YYYY-MM-DD strings."""
    if val is None:
        return ""
    if isinstance(val, dt.datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, dt.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)) and not isinstance(val, bool) and 20000 <= float(val) <= 80000:
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(val))).strftime("%Y-%m-%d")
    s = clean_str(val)
    if not s:
        return ""
    for fmt in (
        "%Y-%m-%d %H:%M:%S.%f",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d",
        "%d-%m-%Y %H.%M",
        "%d-%m-%Y",
        "%d-%b-%y",
        "%d-%b-%Y",
        "%m/%d/%Y",
        "%d/%m/%Y",
    ):
        try:
            return dt.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def read_csv_dicts(path: pathlib.Path) -> list[dict[str, str]]:
    """Read a UTF-8/CP1252 CSV file into a list of dictionaries."""
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Could not decode CSV file: {path}")


def read_xlsx_dicts(path: pathlib.Path) -> list[dict[str, Any]]:
    """Read the first sheet of an .xlsx/.xlsm file into a list of dictionaries."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        return _rows_from_grid(ws.iter_rows(values_only=True))
    finally:
        wb.close()


def read_xlsx_all_sheets(path: pathlib.Path) -> dict[str, list[dict[str, Any]]]:
    """Read every worksheet in an .xlsx/.xlsm workbook into `{sheet_name: rows}`."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return {
            name: _rows_from_grid(wb[name].iter_rows(values_only=True))
            for name in wb.sheetnames
        }
    finally:
        wb.close()


def _read_xlsb_pyxlsb(path: pathlib.Path) -> list[dict[str, Any]]:
    """Read the first sheet of an .xlsb file in pure Python via pyxlsb (Linux/Render safe)."""
    import pyxlsb  # type: ignore

    with pyxlsb.open_workbook(str(path)) as wb:
        if not wb.sheets:
            return []
        with wb.get_sheet(1) as sheet:
            grid = [[cell.v for cell in row] for row in sheet.rows(sparse=False)]
            return _rows_from_grid(grid)


def _read_xls_xlrd(path: pathlib.Path) -> list[dict[str, Any]]:
    """Read the first sheet of a legacy .xls file in pure Python via xlrd (Linux/Render safe)."""
    import xlrd  # type: ignore

    wb = xlrd.open_workbook(str(path))
    if wb.nsheets < 1:
        return []
    ws = wb.sheet_by_index(0)
    grid: list[list[Any]] = []
    for r in range(ws.nrows):
        row_vals: list[Any] = []
        for c in range(ws.ncols):
            cell = ws.cell(r, c)
            if cell.ctype == xlrd.XL_CELL_DATE:
                row_vals.append(xlrd.xldate_as_datetime(cell.value, wb.datemode))
            else:
                row_vals.append(cell.value)
        grid.append(row_vals)
    return _rows_from_grid(grid)


def _read_excel_com_sheets(paths: list[pathlib.Path]) -> dict[pathlib.Path, list[dict[str, Any]]]:
    """Read the first sheet of each workbook via Windows Excel COM (fallback only)."""
    if not paths:
        return {}
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "Could not read .xlsb/.xls workbook without Excel COM; install `pyxlsb` and `xlrd`."
        ) from exc

    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    results: dict[pathlib.Path, list[dict[str, Any]]] = {}
    try:
        for path in paths:
            wb = excel.Workbooks.Open(str(path.resolve()), 0, True)
            try:
                ws = wb.Worksheets(1)
                values = ws.UsedRange.Value
                if not values:
                    results[path] = []
                    continue
                results[path] = _rows_from_grid(values)
            finally:
                wb.Close(False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()
    return results


def read_xlsb_sheets(paths: list[pathlib.Path]) -> dict[pathlib.Path, list[dict[str, Any]]]:
    """Read the first sheet of each .xlsb/.xls file cross-platform (pyxlsb/xlrd, COM fallback)."""
    if not paths:
        return {}
    results: dict[pathlib.Path, list[dict[str, Any]]] = {}
    com_fallback: list[pathlib.Path] = []
    for path in paths:
        ext = path.suffix.lower()
        try:
            if ext == ".xls":
                results[path] = _read_xls_xlrd(path)
            else:
                results[path] = _read_xlsb_pyxlsb(path)
        except Exception:
            com_fallback.append(path)

    if com_fallback:
        results.update(_read_excel_com_sheets(com_fallback))
    return results


def read_tabular_file(path: pathlib.Path) -> list[dict[str, Any]]:
    """Read .csv, .xlsx/.xlsm, or .xls/.xlsb generically across Windows and Linux."""
    ext = path.suffix.lower()
    if ext == ".csv":
        return [{norm_header(k): v for k, v in r.items()} for r in read_csv_dicts(path)]
    if ext in {".xlsx", ".xlsm"}:
        return read_xlsx_dicts(path)
    if ext in {".xlsb", ".xls"}:
        return read_xlsb_sheets([path]).get(path, [])
    raise ValueError(f"Unsupported file type: {path}")


def _make_record(
    *,
    courier_group: str,
    courier_tab: str,
    source_file: str,
    courier_invoice_no: str,
    awb: str,
    base_awb: str = "",
    order_ref: str = "",
    bill_date: str = "",
    weight: float = 0.0,
    charge_type: str = "Shipment",
    raw_status: str = "",
    taxable_amount: float = 0.0,
    gst_amount: float = 0.0,
    total_amount: float = 0.0,
    forward_cost: float = 0.0,
    reverse_cost: float = 0.0,
    details: dict[str, Any] | None = None,
) -> dict[str, Any]:
    return {
        "courier_group": courier_group,
        "courier_tab": courier_tab,
        "source_file": source_file,
        "courier_invoice_no": clean_str(courier_invoice_no),
        "awb": norm_awb(awb),
        "base_awb": norm_awb(base_awb or awb),
        "order_ref": clean_str(order_ref),
        "bill_date": bill_date,
        "weight": round(weight, 4),
        "charge_type": charge_type,
        "raw_status": clean_str(raw_status),
        "taxable_amount": round(taxable_amount, 2),
        "gst_amount": round(gst_amount, 2),
        "total_amount": round(total_amount, 2),
        "forward_cost": round(forward_cost, 2),
        "reverse_cost": round(reverse_cost, 2),
        "details": details or {},
    }


def _display_name(path: pathlib.Path, root: pathlib.Path | None) -> str:
    if root:
        try:
            return str(path.relative_to(root))
        except ValueError:
            pass
    return path.name


def parse_ashrey_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Ashrey Logistics Excel/CSV bills."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        rows = read_tabular_file(path)
        rows_read = 0
        skipped_summary = 0
        file_total = 0.0
        for raw in rows:
            row = _ci_row(raw)
            sr_no = clean_str(_get_ci(row, "SR NO.", "SR NO", "S.NO"))
            awb = norm_awb(_get_ci(row, "AWD No.", "AWD NO.", "AWB NO.", "AWB No.", "AWB"))
            if not sr_no and not awb:
                skipped_summary += 1
                continue
            rows_read += 1
            net_amt = to_float(_get_ci(row, "NET AMOUNT", "Sub Total", "Taxable"))
            gst_amt = to_float(_get_ci(row, "GST@18%", "GST"))
            net_total = to_float(_get_ci(row, "NET TOTAL", "TOTAL AMOUNT", "TOTAL"))
            rto_amt = to_float(_get_ci(row, "RTO"))
            rvp_amt = to_float(_get_ci(row, "RVP"))
            rev_taxable = rto_amt + rvp_amt
            rev_cost = round(rev_taxable * 1.18, 2) if rev_taxable > 0 else 0.0
            if rev_cost > net_total:
                rev_cost = net_total
            fwd_cost = round(net_total - rev_cost, 2)
            file_total += net_total
            records.append(
                _make_record(
                    courier_group="Courier_Ashrey Logistics",
                    courier_tab="Ashrey Logistics",
                    source_file=src,
                    courier_invoice_no="",
                    awb=awb,
                    order_ref=clean_str(_get_ci(row, "Remarks")),
                    bill_date=to_date_str(_get_ci(row, "BOOKING DATE", "Pickup Date", "Date")),
                    weight=to_float(_get_ci(row, "WEIGHT", "Chg Wt")),
                    raw_status=clean_str(_get_ci(row, "STATUS")),
                    taxable_amount=net_amt,
                    gst_amount=gst_amt,
                    total_amount=net_total,
                    forward_cost=fwd_cost,
                    reverse_cost=rev_cost,
                    details={
                        "FORWARDING AGENT": clean_str(_get_ci(row, "FORWARDING AGENT")),
                        "Basic Amount": to_float(_get_ci(row, "Basic Amount")),
                        "FSC": to_float(_get_ci(row, "FSC")),
                        "DOCKET CHARGES": to_float(_get_ci(row, "DOCKET CHARGES")),
                        "FOV": to_float(_get_ci(row, "FOV")),
                        "Green tax": to_float(_get_ci(row, "Green tax")),
                        "COD Charges": to_float(_get_ci(row, "COD Charges")),
                        "ODA": to_float(_get_ci(row, "ODA")),
                        "RTO": rto_amt,
                        "Appointment": to_float(_get_ci(row, "Appointment")),
                        "RVP": rvp_amt,
                        "PACKAGES": to_float(_get_ci(row, "PACKAGES")),
                        "DD": clean_str(_get_ci(row, "DD")),
                    },
                )
            )
        audit_log.append(
            {
                "file": src,
                "courier": "Courier_Ashrey Logistics",
                "rows_kept": rows_read,
                "rows_skipped": skipped_summary,
                "total_amount": round(file_total, 2),
                "note": "Skipped bottom summary/grand-total row(s)." if skipped_summary else "All rows imported.",
            }
        )
    return records


def parse_bluedart_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Blue Dart .xlsb/.xlsx/.csv files, deduplicating overlapping branches."""
    path_list = list(paths)
    if not path_list:
        return []

    xlsb_paths = [p for p in path_list if p.suffix.lower() == ".xlsb"]
    other_paths = [p for p in path_list if p.suffix.lower() != ".xlsb"]

    rows_by_path: dict[pathlib.Path, list[dict[str, Any]]] = read_xlsb_sheets(xlsb_paths)
    for p in other_paths:
        rows_by_path[p] = read_tabular_file(p)

    # Process consolidated Chennai master (MAA280851) first when present
    ordered_paths = sorted(path_list, key=lambda p: (0 if "MAA280851" in p.name else 1, str(p)))
    seen_keys: set[tuple[str, str, str]] = set()
    records: list[dict[str, Any]] = []

    for path in ordered_paths:
        src = _display_name(path, root)
        raw_rows = rows_by_path.get(path, [])
        kept = 0
        skipped_summary = 0
        skipped_dup = 0
        file_total = 0.0

        for raw in raw_rows:
            row = _ci_row(raw)
            awb = norm_awb(_get_ci(row, "CAWBNO", "AWB"))
            if not awb:
                skipped_summary += 1
                continue
            cust_code = clean_str(_get_ci(row, "CCUSTCODE"))
            inv_no = clean_str(_get_ci(row, "CINVOICENBR"))
            dedup_key = (cust_code, awb, inv_no)
            if dedup_key in seen_keys:
                skipped_dup += 1
                continue
            seen_keys.add(dedup_key)

            taxable = to_float(_get_ci(row, "NTOTALAMT", "NTOTAMOUNT"))
            gst = to_float(_get_ci(row, "GST"))
            total = to_float(_get_ci(row, "TOTAL AMOUNT", "TOTAL"))
            if not total and taxable:
                total = round(taxable + gst, 2)
            is_rto = awb.endswith("R")
            base_awb = awb[:-1] if is_rto else awb
            fwd_cost = 0.0 if is_rto else total
            rev_cost = total if is_rto else 0.0

            records.append(
                _make_record(
                    courier_group="Courier_Bluedart",
                    courier_tab="Blue dart",
                    source_file=src,
                    courier_invoice_no=inv_no,
                    awb=awb,
                    base_awb=base_awb,
                    order_ref=clean_str(_get_ci(row, "CCRCRDREF")),
                    bill_date=to_date_str(_get_ci(row, "DBATCHDT", "DINVDATE")),
                    weight=to_float(_get_ci(row, "NCHRGWT", "NACTWGT")),
                    raw_status="RTO" if is_rto else clean_str(_get_ci(row, "CPRODCODE")),
                    taxable_amount=taxable,
                    gst_amount=gst,
                    total_amount=total,
                    forward_cost=fwd_cost,
                    reverse_cost=rev_cost,
                    details={
                        "CCUSTCODE": cust_code,
                        "CORGAREA": clean_str(_get_ci(row, "CORGAREA")),
                        "CDSTAREA": clean_str(_get_ci(row, "CDSTAREA")),
                        "NFREIGHT": to_float(_get_ci(row, "NFREIGHT")),
                        "NFSAMT": to_float(_get_ci(row, "NFSAMT")),
                        "NCAFAMT": to_float(_get_ci(row, "NCAFAMT")),
                        "NDOCCHRG": to_float(_get_ci(row, "NDOCCHRG")),
                        "NFODCHRG": to_float(_get_ci(row, "NFODCHRG")),
                        "NODACHRG": to_float(_get_ci(row, "NODACHRG")),
                    },
                )
            )
            kept += 1
            file_total += total

        note_parts = []
        if skipped_summary:
            note_parts.append(f"Skipped {skipped_summary} summary/blank row(s)")
        if skipped_dup:
            note_parts.append(f"Deduplicated {skipped_dup} row(s) already loaded")
        audit_log.append(
            {
                "file": src,
                "courier": "Courier_Bluedart",
                "rows_kept": kept,
                "rows_skipped": skipped_summary + skipped_dup,
                "total_amount": round(file_total, 2),
                "note": "; ".join(note_parts) or "All rows imported.",
            }
        )
    return records


def parse_delhivery_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Delhivery B2C freight & VAS CSVs (skipping redundant rollup workbooks)."""
    freight_by_wbn: dict[str, list[dict[str, Any]]] = {}
    vas_rows: list[dict[str, Any]] = []
    rollup_files: list[tuple[pathlib.Path, list[dict[str, Any]]]] = []

    for path in sorted(paths):
        src = _display_name(path, root)
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            sheets_map = read_xlsx_all_sheets(path)
            waybill_sheet = next(
                (
                    s_rows
                    for s_rows in sheets_map.values()
                    if s_rows and _has_col({norm_header(k).lower() for k in s_rows[0].keys()}, "waybill_num", "waybill", "awb")
                ),
                None,
            )
            if waybill_sheet is not None:
                rollup_files.append((path, waybill_sheet))
                continue
            rows = next((s_rows for s_rows in sheets_map.values() if s_rows), [])
        else:
            rows = read_tabular_file(path)

        if not rows:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": 0,
                    "rows_skipped": 0,
                    "total_amount": 0.0,
                    "note": "Empty file.",
                }
            )
            continue
        cols_lower = {norm_header(k).lower() for k in rows[0].keys()}
        if _has_col(cols_lower, "waybill_num") and _has_col(cols_lower, "gross_amount", "charge_dl") and not _has_col(cols_lower, "vas"):
            file_total = 0.0
            kept = 0
            for raw in rows:
                row = _ci_row(raw)
                wbn = norm_awb(_get_ci(row, "waybill_num", "waybill", "awb"))
                if not wbn:
                    continue
                kept += 1
                gross = to_float(_get_ci(row, "gross_amount"))
                gst = (
                    to_float(_get_ci(row, "IGST"))
                    + to_float(_get_ci(row, "CGST"))
                    + to_float(_get_ci(row, "SGST/UGST"))
                )
                total = to_float(_get_ci(row, "total_amount", "total"))
                dl_amt = to_float(_get_ci(row, "charge_DL"))
                rto_amt = to_float(_get_ci(row, "charge_RTO"))
                dto_amt = to_float(_get_ci(row, "charge_DTO"))
                status = clean_str(_get_ci(row, "status"))

                rev_base = rto_amt + dto_amt
                if rev_base > 0 and (dl_amt + rev_base) > 0:
                    rev_ratio = rev_base / (dl_amt + rev_base)
                    rev_cost = round(total * rev_ratio, 2)
                    fwd_cost = round(total - rev_cost, 2)
                elif status.upper() in {"RTO", "DTO", "RETURN"}:
                    rev_cost = total
                    fwd_cost = 0.0
                else:
                    fwd_cost = total
                    rev_cost = 0.0

                wt_raw = _get_ci(row, "charged_weight")
                if wt_raw is not None:
                    wt_g = to_float(wt_raw)
                    wt_kg = round(wt_g / 1000.0, 4) if wt_g > 50 else wt_g
                else:
                    wt_kg = to_float(_get_ci(row, "wt", "weight"))

                rec = _make_record(
                    courier_group="Courier_Delhivery B2C",
                    courier_tab="Courier_Delhivery B2C",
                    source_file=src,
                    courier_invoice_no=clean_str(_get_ci(row, "serial_number", "invoice_number")),
                    awb=wbn,
                    order_ref=clean_str(_get_ci(row, "order_id", "client_order_id")),
                    bill_date=to_date_str(_get_ci(row, "pickup_date", "order_date")),
                    weight=wt_kg,
                    raw_status=status,
                    taxable_amount=gross,
                    gst_amount=gst,
                    total_amount=total,
                    forward_cost=fwd_cost,
                    reverse_cost=rev_cost,
                    details={
                        "freight_base": total,
                        "vas_other": 0.0,
                        "zone": clean_str(_get_ci(row, "zone")),
                        "charge_DL": dl_amt,
                        "charge_RTO": rto_amt,
                        "charge_DTO": dto_amt,
                        "charge_COD": to_float(_get_ci(row, "charge_COD")),
                        "charge_FS": to_float(_get_ci(row, "charge_FS")),
                    },
                )
                freight_by_wbn.setdefault(wbn, []).append(rec)
                file_total += total

            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": kept,
                    "rows_skipped": len(rows) - kept,
                    "total_amount": round(file_total, 2),
                    "note": "Freight bill CSV.",
                }
            )
        elif _has_col(cols_lower, "waybill_order_id"):
            file_total = 0.0
            for raw in rows:
                row = _ci_row(raw)
                wbn = norm_awb(_get_ci(row, "waybill_order_id"))
                tot = to_float(_get_ci(row, "total_amt"))
                gross = to_float(_get_ci(row, "gross_amt"))
                gst = to_float(_get_ci(row, "sgst")) + to_float(_get_ci(row, "cgst"))
                vas_rows.append(
                    {
                        "awb": wbn,
                        "source_file": src,
                        "invoice_no": clean_str(_get_ci(row, "serial_number")),
                        "channel": clean_str(_get_ci(row, "channel")),
                        "bill_date": to_date_str(_get_ci(row, "status_date", "txn_date")),
                        "gross": gross,
                        "gst": gst,
                        "total": tot,
                    }
                )
                file_total += tot

            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": len(rows),
                    "rows_skipped": 0,
                    "total_amount": round(file_total, 2),
                    "note": "VAS charges (Protect/WhatsApp) rolled into matching waybills.",
                }
            )
        elif _has_col(cols_lower, "row labels") and _has_col(cols_lower, "sum of total_amt", "total_amt"):
            file_total = 0.0
            kept = 0
            skipped = 0
            inv_stem = path.stem
            for raw in rows:
                row = _ci_row(raw)
                raw_label = clean_str(_get_ci(row, "row labels"))
                if not raw_label or raw_label.lower() in {"grand total", "total", "(blank)"}:
                    skipped += 1
                    continue
                wbn = norm_awb(raw_label)
                if not wbn:
                    skipped += 1
                    continue
                tot = to_float(_get_ci(row, "sum of total_amt", "total_amt"))
                gross = round(tot / 1.18, 2)
                gst = round(tot - gross, 2)
                vas_rows.append(
                    {
                        "awb": wbn,
                        "source_file": src,
                        "invoice_no": inv_stem,
                        "channel": "VAS",
                        "bill_date": "",
                        "gross": gross,
                        "gst": gst,
                        "total": tot,
                    }
                )
                kept += 1
                file_total += tot

            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": kept,
                    "rows_skipped": skipped,
                    "total_amount": round(file_total, 2),
                    "note": "VAS pivot summary rolled into matching waybills.",
                }
            )
        elif _has_col(cols_lower, "waybill_num", "waybill", "awb"):
            rollup_files.append((path, rows))
        else:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": 0,
                    "rows_skipped": len(rows),
                    "total_amount": 0.0,
                    "note": f"Unrecognized Delhivery columns: {', '.join(sorted(cols_lower)[:8])}",
                }
            )

    # Only fall back to consolidated rollup workbook if raw freight CSVs were not uploaded
    for rpath, rrows in rollup_files:
        src = _display_name(rpath, root)
        if freight_by_wbn:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": 0,
                    "rows_skipped": len(rrows),
                    "total_amount": 0.0,
                    "note": "Skipped consolidated rollup workbook (already computed from raw freight + VAS CSVs).",
                }
            )
        else:
            file_total = 0.0
            kept = 0
            for raw in rrows:
                row = _ci_row(raw)
                wbn = norm_awb(_get_ci(row, "waybill_num", "waybill", "awb"))
                if not wbn:
                    continue
                kept += 1
                freight_amt = to_float(_get_ci(row, "total_amount", "Total"))
                vas_amt = to_float(_get_ci(row, "VAS", "Other charges"))
                tot = to_float(_get_ci(row, "Total")) or round(freight_amt + vas_amt, 2)
                gross = to_float(_get_ci(row, "gross_amount", "Taxable")) or round(tot / 1.18, 2)
                gst = round(tot - gross, 2)
                dl_amt = to_float(_get_ci(row, "charge_DL"))
                rto_amt = to_float(_get_ci(row, "charge_RTO"))
                dto_amt = to_float(_get_ci(row, "charge_DTO"))
                status = clean_str(_get_ci(row, "status")) or "Forwarded Shipment"

                rev_base = rto_amt + dto_amt
                if rev_base > 0 and (dl_amt + rev_base) > 0:
                    rev_ratio = rev_base / (dl_amt + rev_base)
                    rev_cost = round(freight_amt * rev_ratio, 2)
                    fwd_cost = round(tot - rev_cost, 2)
                elif status.upper() in {"RTO", "DTO", "RETURN"}:
                    rev_cost = freight_amt or tot
                    fwd_cost = round(tot - rev_cost, 2)
                else:
                    fwd_cost = tot
                    rev_cost = 0.0

                file_total += tot
                freight_by_wbn.setdefault(wbn, []).append(
                    _make_record(
                        courier_group="Courier_Delhivery B2C",
                        courier_tab="Courier_Delhivery B2C",
                        source_file=src,
                        courier_invoice_no=clean_str(_get_ci(row, "serial_number", "invoice_number")),
                        awb=wbn,
                        order_ref=clean_str(_get_ci(row, "order_id", "client_order_id")),
                        bill_date=to_date_str(_get_ci(row, "pickup_date", "order_date")),
                        weight=to_float(_get_ci(row, "Wt", "Weight", "charged_weight")),
                        raw_status=status,
                        taxable_amount=gross,
                        gst_amount=gst,
                        total_amount=tot,
                        forward_cost=fwd_cost,
                        reverse_cost=rev_cost,
                        details={
                            "freight_base": freight_amt,
                            "vas_other": vas_amt,
                            "zone": clean_str(_get_ci(row, "zone")),
                            "charge_DL": dl_amt,
                            "charge_RTO": rto_amt,
                            "charge_DTO": dto_amt,
                            "charge_COD": to_float(_get_ci(row, "charge_COD")),
                            "charge_FS": to_float(_get_ci(row, "charge_FS")),
                        },
                    )
                )
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Delhivery B2C",
                    "rows_kept": kept,
                    "rows_skipped": len(rrows) - kept,
                    "total_amount": round(file_total, 2),
                    "note": "Imported from Delhivery consolidated/rollup workbook.",
                }
            )

    unmatched_vas: dict[tuple[str, str], dict[str, Any]] = {}
    for v in vas_rows:
        wbn = v["awb"]
        if wbn in freight_by_wbn:
            target = freight_by_wbn[wbn][0]
            target["taxable_amount"] = round(target["taxable_amount"] + v["gross"], 2)
            target["gst_amount"] = round(target["gst_amount"] + v["gst"], 2)
            target["total_amount"] = round(target["total_amount"] + v["total"], 2)
            target["forward_cost"] = round(target["forward_cost"] + v["total"], 2)
            target["details"]["vas_other"] = round(target["details"]["vas_other"] + v["total"], 2)
            if v["invoice_no"] and v["invoice_no"] not in target["courier_invoice_no"]:
                target["courier_invoice_no"] = f"{target['courier_invoice_no']} + {v['invoice_no']}"
        else:
            key = (wbn, v["invoice_no"])
            if key not in unmatched_vas:
                unmatched_vas[key] = _make_record(
                    courier_group="Courier_Delhivery B2C",
                    courier_tab="Courier_Delhivery B2C",
                    source_file=v["source_file"],
                    courier_invoice_no=v["invoice_no"],
                    awb=wbn,
                    bill_date=v["bill_date"],
                    charge_type=f"VAS_{v['channel'] or 'Other'}",
                    raw_status="VAS Only",
                    taxable_amount=v["gross"],
                    gst_amount=v["gst"],
                    total_amount=v["total"],
                    forward_cost=v["total"],
                    reverse_cost=0.0,
                    details={"vas_other": v["total"]},
                )
            else:
                rec = unmatched_vas[key]
                rec["taxable_amount"] = round(rec["taxable_amount"] + v["gross"], 2)
                rec["gst_amount"] = round(rec["gst_amount"] + v["gst"], 2)
                rec["total_amount"] = round(rec["total_amount"] + v["total"], 2)
                rec["forward_cost"] = round(rec["forward_cost"] + v["total"], 2)
                rec["details"]["vas_other"] = round(rec["details"]["vas_other"] + v["total"], 2)

    records = [rec for lst in freight_by_wbn.values() for rec in lst]
    records.extend(unmatched_vas.values())
    return records


def parse_porter_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Porter CRN billing CSV/XLSX files."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        rows = read_tabular_file(path)
        file_total = 0.0
        kept = 0
        for raw in rows:
            row = _ci_row(raw)
            crn = norm_awb(_get_ci(row, "crn", "awb"))
            if not crn:
                continue
            amt = to_float(_get_ci(row, "taxable_amount", "final_fare", "total_amount", "amount"))
            file_total += amt
            kept += 1
            records.append(
                _make_record(
                    courier_group="Local_Porter",
                    courier_tab="Porter",
                    source_file=src,
                    courier_invoice_no=clean_str(_get_ci(row, "porter_invoice_number", "invoice_number")),
                    awb=crn,
                    bill_date=to_date_str(_get_ci(row, "order_completion_time", "order_date", "date")),
                    raw_status=clean_str(_get_ci(row, "order_status", "trip_status", "status")),
                    taxable_amount=amt,
                    gst_amount=to_float(_get_ci(row, "gst_amount", "gst")),
                    total_amount=amt,
                    forward_cost=amt,
                    reverse_cost=0.0,
                    details={
                        "city": clean_str(_get_ci(row, "city")),
                        "vehicle_type": clean_str(_get_ci(row, "vehicle_type")),
                        "customer_gstin": clean_str(_get_ci(row, "customer_gstin")),
                        "customer_remarks": clean_str(_get_ci(row, "customer_remarks")),
                    },
                )
            )
        audit_log.append(
            {
                "file": src,
                "courier": "Local_Porter",
                "rows_kept": kept,
                "rows_skipped": len(rows) - kept,
                "total_amount": round(file_total, 2),
                "note": "Porter CRN CSV/XLSX (taxable_amount).",
            }
        )
    return records


def parse_shadowfax_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Shadowfax shipping invoice CSV/XLSX files."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        rows = read_tabular_file(path)
        file_total = 0.0
        kept = 0
        for raw in rows:
            row = _ci_row(raw)
            awb = norm_awb(_get_ci(row, "awb number", "awb"))
            if not awb:
                continue
            base = to_float(_get_ci(row, "Base Charge", "Base Amount", "Freight"))
            gst = to_float(_get_ci(row, "GST"))
            total = to_float(_get_ci(row, "Total Charge", "Total Amount", "Total"))
            if not total and base:
                total = round(base + gst, 2)
            stype = clean_str(_get_ci(row, "Shipment Type", "Status")).lower()
            is_rev = stype in {"return", "rto", "reverse"}
            file_total += total
            kept += 1
            records.append(
                _make_record(
                    courier_group="Courier_Shadowfax",
                    courier_tab="Shadowfax",
                    source_file=src,
                    courier_invoice_no=clean_str(_get_ci(row, "Invoice Number", "Invoice No")),
                    awb=awb,
                    order_ref=clean_str(_get_ci(row, "Order Number", "Order ID")),
                    bill_date=to_date_str(_get_ci(row, "Period", "Pickup Date", "Order Date", "Date")),
                    weight=to_float(_get_ci(row, "Weight", "Billed Weight", "Charged Weight")),
                    raw_status=stype or "fwd",
                    taxable_amount=base,
                    gst_amount=gst,
                    total_amount=total,
                    forward_cost=0.0 if is_rev else total,
                    reverse_cost=total if is_rev else 0.0,
                    details={"Period": clean_str(_get_ci(row, "Period"))},
                )
            )
        audit_log.append(
            {
                "file": src,
                "courier": "Courier_Shadowfax",
                "rows_kept": kept,
                "rows_skipped": len(rows) - kept,
                "total_amount": round(file_total, 2),
                "note": "Shadowfax forward & return shipments.",
            }
        )
    return records


def parse_shiprocket_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Shiprocket freight CSVs, recharge convenience fee XLSX, and COD fee CSVs."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        rows = read_tabular_file(path)
        if not rows:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Shiprocket",
                    "rows_kept": 0,
                    "rows_skipped": 0,
                    "total_amount": 0.0,
                    "note": "Empty file.",
                }
            )
            continue
        cols_lower = {norm_header(k).lower() for k in rows[0].keys()}
        if _has_col(cols_lower, "crf id"):
            file_total = 0.0
            for raw in rows:
                row = _ci_row(raw)
                std_fee = to_float(_get_ci(row, "Standard Charges"))
                early_fee = to_float(_get_ci(row, "EARLY COD/ Instant COD CHARGES"))
                fee = std_fee + early_fee
                file_total += fee
                records.append(
                    _make_record(
                        courier_group="Courier_Shiprocket",
                        courier_tab="Shiprocket",
                        source_file=src,
                        courier_invoice_no=clean_str(_get_ci(row, "CRF ID")),
                        awb="",
                        order_ref=clean_str(_get_ci(row, "UTR")),
                        bill_date=to_date_str(_get_ci(row, "DATE")),
                        charge_type="COD_Remittance_Fee",
                        raw_status=clean_str(_get_ci(row, "REMARKS")),
                        taxable_amount=fee,
                        gst_amount=0.0,
                        total_amount=fee,
                        forward_cost=fee,
                        reverse_cost=0.0,
                        details={
                            "COD AVAILABLE": to_float(_get_ci(row, "COD AVAILABLE")),
                            "REMITTANCE AMOUNT": to_float(_get_ci(row, "REMITTANCE AMOUNT")),
                        },
                    )
                )
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Shiprocket",
                    "rows_kept": len(rows),
                    "rows_skipped": 0,
                    "total_amount": round(file_total, 2),
                    "note": "Shiprocket COD Remittance Standard Charges (non-AWB fee).",
                }
            )
        elif _has_col(cols_lower, "awb code") or (
            _has_col(cols_lower, "awb", "awb number") and not _has_col(cols_lower, "item name")
        ):
            file_total = 0.0
            kept = 0
            for raw in rows:
                row = _ci_row(raw)
                awb = norm_awb(_get_ci(row, "awb", "awb code", "awb number"))
                if not awb:
                    continue
                kept += 1
                excl = to_float(_get_ci(row, "Freight Cost (Exclusive GST)", "Taxable Amount", "Sub Total"))
                gst = to_float(_get_ci(row, "GST"))
                total = to_float(
                    _get_ci(
                        row,
                        "Billing Amount (Inclusive GST)",
                        "Total Charges",
                        "Total Amount",
                        "Total",
                    )
                )
                if not total and excl:
                    total = round(excl + gst, 2)
                rto_amt = to_float(_get_ci(row, "RTO Charges"))
                desc = clean_str(_get_ci(row, "Description", "Awb Status", "Shipment Status", "Status"))
                if rto_amt > 0:
                    rev_cost = min(rto_amt, total)
                    fwd_cost = round(total - rev_cost, 2)
                elif "rto" in desc.lower() or "reverse" in desc.lower():
                    rev_cost = total
                    fwd_cost = 0.0
                else:
                    fwd_cost = total
                    rev_cost = 0.0
                file_total += total
                records.append(
                    _make_record(
                        courier_group="Courier_Shiprocket",
                        courier_tab="Shiprocket",
                        source_file=src,
                        courier_invoice_no=clean_str(_get_ci(row, "Invoice Number", "Invoice No")),
                        awb=awb,
                        order_ref=clean_str(_get_ci(row, "Order ID", "Channel Order Id")),
                        bill_date=to_date_str(_get_ci(row, "Awb Assigned Date", "Order Date", "Pickup Date", "Date")),
                        weight=to_float(_get_ci(row, "Charged Weight", "Billed Weight", "Weight")),
                        raw_status=desc,
                        taxable_amount=excl,
                        gst_amount=gst,
                        total_amount=total,
                        forward_cost=fwd_cost,
                        reverse_cost=rev_cost,
                        details={
                            "SubCourier": clean_str(_get_ci(row, "Courier", "Courier Company")),
                            "Forward charges": to_float(_get_ci(row, "Forward charges")),
                            "RTO Charges": rto_amt,
                            "COD Charges": to_float(_get_ci(row, "COD Charges")),
                        },
                    )
                )
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Shiprocket",
                    "rows_kept": kept,
                    "rows_skipped": len(rows) - kept,
                    "total_amount": round(file_total, 2),
                    "note": "Shiprocket AWB shipping charges.",
                }
            )
        elif _has_col(cols_lower, "item name", "total"):
            kept = 0
            file_total = 0.0
            for raw in rows:
                row = _ci_row(raw)
                tot = to_float(_get_ci(row, "Total"))
                if tot == 0 and not clean_str(_get_ci(row, "Item Name")):
                    continue
                igst_pct = to_float(_get_ci(row, "IGST Percentage"))
                taxable = round(tot / (1 + igst_pct / 100.0), 2) if igst_pct else tot
                gst = round(tot - taxable, 2)
                kept += 1
                file_total += tot
                records.append(
                    _make_record(
                        courier_group="Courier_Shiprocket",
                        courier_tab="Shiprocket",
                        source_file=src,
                        courier_invoice_no=clean_str(_get_ci(row, "Order Id")),
                        awb=norm_awb(_get_ci(row, "AWB")),
                        order_ref=clean_str(_get_ci(row, "Channel Order Id")),
                        bill_date=to_date_str(_get_ci(row, "Order Date")),
                        charge_type="Platform_Fee",
                        raw_status=clean_str(_get_ci(row, "Item Name")),
                        taxable_amount=taxable,
                        gst_amount=gst,
                        total_amount=tot,
                        forward_cost=tot,
                        reverse_cost=0.0,
                    )
                )
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Shiprocket",
                    "rows_kept": kept,
                    "rows_skipped": 0,
                    "total_amount": round(file_total, 2),
                    "note": "Shiprocket recharge convenience fee (non-AWB).",
                }
            )
        else:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_Shiprocket",
                    "rows_kept": 0,
                    "rows_skipped": len(rows),
                    "total_amount": 0.0,
                    "note": f"Unrecognized Shiprocket columns: {', '.join(sorted(cols_lower)[:8])}",
                }
            )
    return records


def parse_sub_solutions_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse Sub Solutions Pvt Ltd MIS workbooks/CSVs."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        rows = read_tabular_file(path)
        kept = 0
        skipped = 0
        file_total = 0.0
        for raw in rows:
            row = _ci_row(raw)
            awb = norm_awb(_get_ci(row, "number", "awb", "awb no", "awb number"))
            if not awb:
                if any(v is not None and str(v).strip() != "" for v in raw.values()):
                    skipped += 1
                continue
            sub_total = to_float(_get_ci(row, "Sub Total", "Taxable")) + to_float(_get_ci(row, "Extra Vehicle"))
            gst = to_float(_get_ci(row, "GST"))
            total = to_float(_get_ci(row, "Total", "Total Amount"))
            if not total and sub_total:
                total = round(sub_total + gst, 2)
            kept += 1
            file_total += total
            records.append(
                _make_record(
                    courier_group="Courier_Sub Solutions",
                    courier_tab="Sub Solutions Private Limited",
                    source_file=src,
                    courier_invoice_no=clean_str(_get_ci(row, "Invoice No", "Invoice Number")),
                    awb=awb,
                    bill_date=to_date_str(_get_ci(row, "Pickup Date", "Booking Date", "Date")),
                    weight=to_float(_get_ci(row, "Weight", "Chg. Wt.")),
                    raw_status="Forwarded Shipment",
                    taxable_amount=sub_total,
                    gst_amount=gst,
                    total_amount=total,
                    forward_cost=total,
                    reverse_cost=0.0,
                    details={
                        "consignee_company_name": clean_str(_get_ci(row, "consignee_company_name")),
                        "Base Chrg.": to_float(_get_ci(row, "Base Chrg.")),
                        "Docket": to_float(_get_ci(row, "Docket")),
                        "ROV-Owner": to_float(_get_ci(row, "ROV-Owner")),
                        "Environment": to_float(_get_ci(row, "Environment")),
                        "Freight Chrg.": to_float(_get_ci(row, "Freight Chrg.")),
                        "FSC": to_float(_get_ci(row, "FSC")),
                        "Extra Vehicle": to_float(_get_ci(row, "Extra Vehicle")),
                    },
                )
            )
        audit_log.append(
            {
                "file": src,
                "courier": "Courier_Sub Solutions",
                "rows_kept": kept,
                "rows_skipped": skipped,
                "total_amount": round(file_total, 2),
                "note": "Skipped bottom summary/note rows." if skipped else "All rows imported.",
            }
        )
    return records


def parse_dtdc_files(
    paths: Iterable[pathlib.Path],
    audit_log: list[dict[str, Any]],
    root: pathlib.Path | None = None,
) -> list[dict[str, Any]]:
    """Parse DTDC shipping invoice CSV/XLSX files."""
    records: list[dict[str, Any]] = []
    for path in sorted(paths):
        src = _display_name(path, root)
        rows = read_tabular_file(path)
        if not rows:
            audit_log.append(
                {
                    "file": src,
                    "courier": "Courier_DTDC",
                    "rows_kept": 0,
                    "rows_skipped": 0,
                    "total_amount": 0.0,
                    "note": "Empty file.",
                }
            )
            continue

        file_total = 0.0
        kept = 0
        for raw in rows:
            row = _ci_row(raw)
            awb = norm_awb(
                _get_ci(
                    row,
                    "awb",
                    "awb no",
                    "awb no.",
                    "awb number",
                    "consignment no",
                    "consignment no.",
                    "consignment number",
                    "cn no",
                    "cnno",
                    "docket no",
                    "docket number",
                    "waybill",
                )
            )
            if not awb:
                continue
            taxable = to_float(
                _get_ci(row, "taxable amount", "net amount", "sub total", "freight", "basic amount")
            )
            gst = to_float(_get_ci(row, "gst", "gst@18%", "tax", "igst"))
            total = to_float(
                _get_ci(row, "total amount", "net total", "total cost", "total charges", "total", "gross total", "amount")
            )
            if not total and taxable:
                total = round(taxable + gst, 2)
            if total and not taxable:
                taxable = round(total / 1.18, 2)
                gst = round(total - taxable, 2)
            status = clean_str(_get_ci(row, "status", "shipment status", "service", "product")) or "Delivered"
            sl = status.lower()
            is_rev = any(tok in sl for tok in ("rto", "return", "reverse", "dto", "rvp"))
            kept += 1
            file_total += total
            records.append(
                _make_record(
                    courier_group="Courier_DTDC",
                    courier_tab="DTDC",
                    source_file=src,
                    courier_invoice_no=clean_str(_get_ci(row, "invoice no", "invoice number", "bill no", "inv no")),
                    awb=awb,
                    order_ref=clean_str(_get_ci(row, "order id", "order no", "reference", "ref no")),
                    bill_date=to_date_str(_get_ci(row, "booking date", "pickup date", "dispatch date", "date")),
                    weight=to_float(_get_ci(row, "charged weight", "chargeable weight", "weight", "wt", "actual weight")),
                    raw_status=status,
                    taxable_amount=taxable,
                    gst_amount=gst,
                    total_amount=total,
                    forward_cost=0.0 if is_rev else total,
                    reverse_cost=total if is_rev else 0.0,
                )
            )

        audit_log.append(
            {
                "file": src,
                "courier": "Courier_DTDC",
                "rows_kept": kept,
                "rows_skipped": len(rows) - kept,
                "total_amount": round(file_total, 2),
                "note": "DTDC AWB shipments imported." if kept else f"No DTDC AWBs found in columns: {', '.join(sorted(norm_header(k).lower() for k in rows[0].keys())[:8])}",
            }
        )
    return records


def load_bills_from_grouped_files(
    grouped_files: dict[str, list[pathlib.Path]],
    root: pathlib.Path | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Parse bills from a mapping of courier_key -> list of file paths."""
    audit_log: list[dict[str, Any]] = []
    records: list[dict[str, Any]] = []
    records.extend(parse_ashrey_files(grouped_files.get("ashrey", []), audit_log, root))
    records.extend(parse_bluedart_files(grouped_files.get("bluedart", []), audit_log, root))
    records.extend(parse_delhivery_files(grouped_files.get("delhivery", []), audit_log, root))
    records.extend(parse_dtdc_files(grouped_files.get("dtdc", []), audit_log, root))
    records.extend(parse_porter_files(grouped_files.get("porter", []), audit_log, root))
    records.extend(parse_shadowfax_files(grouped_files.get("shadowfax", []), audit_log, root))
    records.extend(parse_shiprocket_files(grouped_files.get("shiprocket", []), audit_log, root))
    records.extend(parse_sub_solutions_files(grouped_files.get("sub_solutions", []), audit_log, root))
    if grouped_files.get("manual"):
        from manual_carrier import parse_manual_carrier_files

        records.extend(parse_manual_carrier_files(grouped_files["manual"], audit_log, root))
    return records, audit_log


def _collect_files(folder: pathlib.Path, exts: set[str], recursive: bool = False) -> list[pathlib.Path]:
    if not folder.exists():
        return []
    it = folder.rglob("*") if recursive else folder.iterdir()
    return sorted(p for p in it if p.is_file() and p.suffix.lower() in exts)


def load_all_courier_bills(done_root: pathlib.Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Load and normalize all courier bills from a `Done/`-style folder hierarchy."""
    tab_exts = {".csv", ".xlsx", ".xlsm"}
    bd_exts = {".xlsb", ".csv", ".xlsx", ".xlsm"}
    grouped: dict[str, list[pathlib.Path]] = {
        "ashrey": _collect_files(done_root / "Ashrey", tab_exts),
        "bluedart": (
            _collect_files(done_root / "Blue Dart Mumbai", bd_exts, recursive=True)
            + _collect_files(done_root / "Blue Dart_Chennai", bd_exts, recursive=True)
        ),
        "delhivery": _collect_files(done_root / "Delhivery B2C", tab_exts),
        "dtdc": _collect_files(done_root / "DTDC", tab_exts),
        "porter": _collect_files(done_root / "Porter", tab_exts),
        "shadowfax": _collect_files(done_root / "Shadowfax", tab_exts),
        "shiprocket": _collect_files(done_root / "Shiprocket", tab_exts),
        "sub_solutions": _collect_files(done_root / "Sub Solution Pvt Ltd", tab_exts),
    }
    return load_bills_from_grouped_files(grouped, root=done_root)
