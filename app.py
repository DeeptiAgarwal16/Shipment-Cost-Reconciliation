"""Clean, Zoho-driven Streamlit UI for Monthly Shipment Cost Reconciliation."""

from __future__ import annotations

import datetime as dt
import io
import pathlib
import re
import tempfile
from collections import Counter
from typing import Any

import pandas as pd
import streamlit as st

from courier_parsers import load_bills_from_grouped_files
from manual_carrier import (
    analyze_zoho_requirements,
    build_partner_records_from_amounts,
)
from reconcile import _fulfilment_type, build_workbook, run_reconciliation
from zoho_loader import load_zoho_from_export


def _previous_month_label(today: dt.date | None = None) -> str:
    """Return previous calendar month formatted as e.g. 'November 2026'."""
    ref = today or dt.date.today()
    last_prev = ref.replace(day=1) - dt.timedelta(days=1)
    return last_prev.strftime("%B %Y")


def _download_filename(period_text: str) -> str:
    """Build report filename defaulting cleanly to previous calendar month."""
    cleaned = period_text.strip() or _previous_month_label()
    safe_period = re.sub(r"[^A-Za-z0-9_-]+", "_", cleaned)
    return f"{safe_period}_Reconciled_Cost_Report.xlsx"


def _inject_styles() -> None:
    """Apply subtle, theme-aware executive styling without breaking light/dark mode."""
    st.markdown(
        """
        <style>
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2.5rem;
            max-width: 1440px;
        }
        .app-hero {
            background: linear-gradient(135deg, #1E3A5F 0%, #0F2744 100%);
            border: 1px solid rgba(255, 255, 255, 0.12);
            border-radius: 12px;
            padding: 1.25rem 1.5rem;
            margin-bottom: 1.25rem;
            color: #FFFFFF;
            box-shadow: 0 4px 14px rgba(15, 39, 68, 0.18);
        }
        .app-hero-row {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 0.75rem;
        }
        .app-hero h1 {
            margin: 0;
            font-size: 1.65rem;
            font-weight: 700;
            letter-spacing: -0.01em;
            color: #FFFFFF;
        }
        .app-hero p {
            margin: 0.3rem 0 0 0;
            font-size: 0.92rem;
            color: rgba(255, 255, 255, 0.82);
        }
        .period-badge {
            background: rgba(255, 255, 255, 0.14);
            border: 1px solid rgba(255, 255, 255, 0.25);
            border-radius: 999px;
            padding: 0.35rem 0.9rem;
            font-size: 0.85rem;
            font-weight: 600;
            color: #FFFFFF;
            white-space: nowrap;
        }
        .step-header {
            display: flex;
            align-items: center;
            gap: 0.6rem;
            margin-bottom: 0.35rem;
        }
        .step-num {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 26px;
            height: 26px;
            border-radius: 50%;
            background: #2563EB;
            color: #FFFFFF;
            font-size: 0.82rem;
            font-weight: 700;
            flex-shrink: 0;
        }
        .step-title {
            font-size: 1.08rem;
            font-weight: 650;
            margin: 0;
        }
        .breakdown-bar {
            background: rgba(37, 99, 235, 0.08);
            border-left: 4px solid #2563EB;
            border-radius: 6px;
            padding: 0.65rem 1rem;
            margin: 0.5rem 0 1rem 0;
            font-size: 0.88rem;
        }
        /* Keep KPI cards clean and prevent currency values like ₹18,47,645.20 from clipping */
        [data-testid="stMetric"] {
            background: var(--secondary-background-color);
            border: 1px solid rgba(128, 128, 128, 0.22);
            border-radius: 10px;
            padding: 0.85rem 1rem;
        }
        [data-testid="stMetricLabel"] p {
            font-size: 0.82rem !important;
            font-weight: 600 !important;
            opacity: 0.82;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.48rem !important;
            font-weight: 700 !important;
            line-height: 1.25 !important;
        }
        [data-testid="stMetricValue"] > div {
            overflow: visible !important;
            text-overflow: unset !important;
            white-space: nowrap !important;
        }
        /* Keep uploaded file list compact (~1 row visible + scroll) so uploader cards stay uniform height */
        [data-testid="stFileUploader"] ul {
            max-height: 46px;
            overflow-y: auto;
            padding-right: 4px;
            margin-bottom: 0.2rem;
        }
        [data-testid="stFileUploader"] [data-testid="stFileUploaderPagination"] {
            padding-top: 2px;
            padding-bottom: 0;
        }
        /* Match primary buttons (Generate & Download) with solid navy-blue header color */
        button[kind="primary"],
        [data-testid="stBaseButton-primary"] {
            background-color: #1E3A5F !important;
            border: 1px solid #1E3A5F !important;
            color: #FFFFFF !important;
            font-weight: 600 !important;
            box-shadow: 0 2px 6px rgba(15, 39, 68, 0.22) !important;
            transition: background-color 0.15s ease !important;
        }
        button[kind="primary"]:hover,
        [data-testid="stBaseButton-primary"]:hover {
            background-color: #163052 !important;
            border-color: #163052 !important;
            color: #FFFFFF !important;
        }
        button[kind="primary"]:active,
        [data-testid="stBaseButton-primary"]:active {
            background-color: #0F2744 !important;
            border-color: #0F2744 !important;
            color: #FFFFFF !important;
        }
        [data-testid="stElementContainer"]:has([data-testid="stDownloadButton"]),
        [data-testid="stDownloadButton"] {
            width: 100% !important;
            display: flex !important;
            justify-content: flex-end !important;
        }
        [data-testid="stDownloadButton"] button {
            margin-left: auto !important;
        }
        /* Hide Fork, GitHub icon, three-dot menu, and Streamlit footer while keeping sidebar toggle */
        [data-testid="stToolbar"],
        [data-testid="stToolbarActions"],
        [data-testid="stMainMenu"],
        #MainMenu,
        footer {
            visibility: hidden !important;
            display: none !important;
        }
        /* Cleaner tabs */
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.4rem;
            border-bottom: 1px solid rgba(128, 128, 128, 0.25);
        }
        .stTabs [data-baseweb="tab"] {
            padding: 0.5rem 0.95rem;
            border-radius: 6px 6px 0 0;
            font-weight: 600;
            font-size: 0.9rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _step_heading(step_no: int, title: str, subtitle: str = "") -> None:
    st.markdown(
        f'<div class="step-header">'
        f'<span class="step-num">{step_no}</span>'
        f'<span class="step-title">{title}</span>'
        f"</div>",
        unsafe_allow_html=True,
    )
    if subtitle:
        st.caption(subtitle)


def _save_uploaded_files(uploaded_files: list[Any], target_dir: pathlib.Path) -> list[pathlib.Path]:
    target_dir.mkdir(parents=True, exist_ok=True)
    saved: list[pathlib.Path] = []
    for uf in uploaded_files:
        dest = target_dir / pathlib.Path(uf.name).name
        dest.write_bytes(uf.getbuffer())
        saved.append(dest)
    return saved


@st.cache_data(show_spinner=False)
def _parse_zoho_bytes(filename: str, raw_bytes: bytes) -> list[dict[str, Any]]:
    with tempfile.TemporaryDirectory() as td:
        p = pathlib.Path(td) / pathlib.Path(filename).name
        p.write_bytes(raw_bytes)
        return load_zoho_from_export(p)


def format_inr(val: Any) -> str:
    """Format a number in Indian numbering system (`₹1,10,000.00`)."""
    if val is None or pd.isna(val):
        return ""
    num = float(val)
    neg = num < 0
    num = abs(num)
    whole, frac = f"{num:.2f}".split(".")
    if len(whole) > 3:
        last3 = whole[-3:]
        rest = whole[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        formatted = ",".join(reversed(groups)) + "," + last3
    else:
        formatted = whole
    return f"{'-' if neg else ''}₹{formatted}.{frac}"


def _format_money_df(df: pd.DataFrame, *, highlight_flags: bool = False):
    money_cols = [
        c
        for c in (
            "Invoice Value",
            "Invoice_Value",
            "Forward Cost",
            "Reverse Cost",
            "Total Cost",
            "Total_Bill_Cost",
            "Reconciled_Cost",
            "Duplicate_Cost",
            "Unmatched_Cost",
            "total_amount",
        )
        if c in df.columns
    ]
    fmt_map: dict[str, Any] = {c: format_inr for c in money_cols}
    if "Cost %" in df.columns:
        fmt_map["Cost %"] = "{:.2f}%"
    styler = _style_exceptions_df(df) if highlight_flags else df.style
    return styler.format(fmt_map)


def _style_exceptions_df(df: pd.DataFrame):
    def row_style(row: pd.Series) -> list[str]:
        flag = str(row.get("AWB Flag", ""))
        if flag in {"MISSING AWB", "AWB NOT IN ZOHO", "MISSING BILL", "AWB MISMATCH"}:
            return ["background-color: #FCE4D6; color: #7F1D1D"] * len(row)
        if flag == "DUPLICATE BILL":
            return ["background-color: #FFF2CC; color: #78350F"] * len(row)
        if flag == "CLUBBED SHIPMENT":
            return ["background-color: #EDF2F8; color: #1F4E78"] * len(row)
        if flag == "ZERO COST (MATCHED)":
            return ["background-color: #E2EFDA; color: #375623"] * len(row)
        if flag in {"NON-ORDER FEE", "UNINVOICED SO"}:
            return ["background-color: #EDEDED; color: #404040"] * len(row)
        return [""] * len(row)

    return df.style.apply(row_style, axis=1)


def _date_range_str(dates: list[str]) -> str:
    clean_dates = sorted(d for d in dates if d and len(d) >= 10)
    return f"{clean_dates[0]} to {clean_dates[-1]}" if clean_dates else "N/A"


_UI_TABLE_COLS = [
    "AWB Flag",
    "Recon Status",
    "Courier Name",
    "Logistics Partner Name",
    "Tracking Number/AWB",
    "SO",
    "Invoice Number",
    "Invoice Date",
    "Shipment Connected Date",
    "Customer Name",
    "Invoice Value",
    "Forward Cost",
    "Reverse Cost",
    "Total Cost",
    "Source File",
    "Match Method",
    "Remarks",
]


def _render_results(result: dict[str, Any], active_period: str = "") -> None:
    master_rows: list[dict[str, Any]] = result["master_rows"]
    audit_log: list[dict[str, Any]] = result["audit_log"]
    zoho_rows: list[dict[str, Any]] = result["zoho_rows"]
    bill_records: list[dict[str, Any]] = result["bill_records"]

    flag_counts = Counter(r["AWB Flag"] for r in master_rows)
    total_fwd = sum(r["Forward Cost"] for r in master_rows)
    total_rev = sum(r["Reverse Cost"] for r in master_rows)

    # Exact Zoho row partitioning so Matched + Missing Bills + Blank/No-Invoice SO == len(zoho_rows)
    matched_zoho_ids = {
        r["_zoho_idx"]
        for r in master_rows
        if r.get("_zoho_idx") is not None
        and r["AWB Flag"] in {"MATCHED", "CLUBBED SHIPMENT", "ZERO COST (MATCHED)", "DUPLICATE BILL", "AWB MISMATCH"}
    }
    zero_cost_zoho_ids = {
        r["_zoho_idx"]
        for r in master_rows
        if r.get("_zoho_idx") is not None and r["AWB Flag"] == "ZERO COST (MATCHED)"
    }
    manual_entry_zoho_ids = {
        r["_zoho_idx"]
        for r in master_rows
        if r.get("_zoho_idx") is not None and r.get("Match Method") == "Partner Name"
    }
    missing_bill_zoho_ids = {
        r["_zoho_idx"]
        for r in master_rows
        if r.get("_zoho_idx") is not None and r["AWB Flag"] in {"MISSING BILL", "MISSING AWB"}
    }
    uninvoiced_zoho_ids = {
        r["_zoho_idx"]
        for r in master_rows
        if r.get("_zoho_idx") is not None and r["AWB Flag"] == "UNINVOICED SO"
    }

    bill_matched_count = (
        flag_counts.get("MATCHED", 0)
        + flag_counts.get("CLUBBED SHIPMENT", 0)
        + flag_counts.get("DUPLICATE BILL", 0)
    )
    awb_not_in_zoho_cnt = flag_counts.get("AWB NOT IN ZOHO", 0)

    display_res_period = active_period.strip() or result["period_label"]
    dl_name = _download_filename(display_res_period)
    if display_res_period != result["period_label"] or dl_name != result.get("download_name"):
        with tempfile.TemporaryDirectory() as td:
            out_path = pathlib.Path(td) / dl_name
            build_workbook(
                output_path=out_path,
                master_rows=master_rows,
                exceptions=result["exceptions"],
                bill_records=bill_records,
                audit_log=audit_log,
                report_title=f"{display_res_period} Shipment Cost Reconciliation Summary",
            )
            result["excel_bytes"] = out_path.read_bytes()
        result["period_label"] = display_res_period
        result["download_name"] = dl_name

    st.divider()
    hdr_col, dl_col = st.columns([3.2, 1.0], vertical_alignment="center")
    with hdr_col:
        st.subheader(f"Reconciliation Results — {display_res_period}")
    with dl_col:
        st.download_button(
            label="Download Report",
            data=result["excel_bytes"],
            file_name=dl_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=False,
            key=f"download_report_{dl_name}",
        )

    if bill_matched_count == 0 and bill_records and zoho_rows:
        z_dates = [z["Invoice Date"] or z["Shipment Connected Date"] for z in zoho_rows]
        b_dates = [b["bill_date"] for b in bill_records]
        st.error(
            f"0 bill AWBs matched Zoho. Zoho dates: {_date_range_str(z_dates)} | Courier bill dates: {_date_range_str(b_dates)}."
        )

    r1c1, r1c2, r1c3, r1c4 = st.columns(4)
    r1c1.metric("Zoho Total Rows", f"{len(zoho_rows):,}")
    r1c2.metric("Matched", f"{len(matched_zoho_ids):,}")
    r1c3.metric("Zero-Cost Shipments", f"{len(zero_cost_zoho_ids):,}")
    r1c4.metric("Missing Bills", f"{len(missing_bill_zoho_ids):,}")

    r2c1, r2c2, r2c3, r2c4 = st.columns(4)
    r2c1.metric("Manual Entry Rows", f"{len(manual_entry_zoho_ids):,}")
    r2c2.metric("AWB Not Found in Zoho", f"{awb_not_in_zoho_cnt:,}")
    r2c3.metric("Forward Cost", format_inr(total_fwd))
    r2c4.metric("Reverse Cost", format_inr(total_rev))

    st.markdown(
        f'<div class="breakdown-bar">'
        f"<strong>Zoho Row Breakdown:</strong> {len(matched_zoho_ids):,} Matched "
        f"(incl. {len(zero_cost_zoho_ids):,} Zero-Cost &amp; {len(manual_entry_zoho_ids):,} Manual Entry) + "
        f"{len(missing_bill_zoho_ids):,} Missing Bills + {len(uninvoiced_zoho_ids):,} Blank/No-Invoice SO "
        f"= <strong>{len(zoho_rows):,} Zoho Rows</strong>"
        f"</div>",
        unsafe_allow_html=True,
    )

    tab_summary, tab_master, tab_awb_missing, tab_missing_bills, tab_audit = st.tabs(
        [
            "Summary",
            "Master Sheet",
            "AWB Not Found in Zoho",
            "Missing Bills",
            "Audit Log",
        ]
    )

    with tab_summary:
        df_m = pd.DataFrame(master_rows)
        df_m["Courier Display"] = df_m["Courier Name"].replace("", "(Blank)")
        df_m["Fulfilment"] = df_m["Courier Display"].map(_fulfilment_type)
        df_m["Reconciled_Cost"] = df_m.apply(
            lambda r: r["Total Cost"] if r["AWB Flag"] in {"MATCHED", "CLUBBED SHIPMENT", "ZERO COST (MATCHED)", "AWB MISMATCH"} else 0.0,
            axis=1,
        )
        df_m["Duplicate_Cost"] = df_m.apply(
            lambda r: r["Total Cost"] if r["AWB Flag"] == "DUPLICATE BILL" else 0.0,
            axis=1,
        )
        summary_df = (
            df_m.groupby(["Courier Display", "Fulfilment"], dropna=False)
            .agg(
                Rows=("Tracking Number/AWB", "count"),
                Matched=("AWB Flag", lambda s: s.isin(["MATCHED", "CLUBBED SHIPMENT", "ZERO COST (MATCHED)"]).sum()),
                Missing_Bills=("AWB Flag", lambda s: s.isin(["MISSING BILL", "MISSING AWB"]).sum()),
                AWB_Not_In_Zoho=("AWB Flag", lambda s: (s == "AWB NOT IN ZOHO").sum()),
                Duplicate=("AWB Flag", lambda s: (s == "DUPLICATE BILL").sum()),
                Invoice_Value=("Invoice Value", "sum"),
                Total_Bill_Cost=("Total Cost", "sum"),
                Reconciled_Cost=("Reconciled_Cost", "sum"),
                Duplicate_Cost=("Duplicate_Cost", "sum"),
            )
            .reset_index()
            .rename(columns={"Courier Display": "Courier Name"})
        )
        summary_df["Unmatched_Cost"] = (
            summary_df["Total_Bill_Cost"] - summary_df["Reconciled_Cost"] - summary_df["Duplicate_Cost"]
        )
        summary_df["Cost %"] = summary_df.apply(
            lambda r: (r["Total_Bill_Cost"] / r["Invoice_Value"] * 100.0) if r["Invoice_Value"] else 0.0,
            axis=1,
        )
        st.markdown("#### Courier-wise Cost & Match Summary")
        st.dataframe(_format_money_df(summary_df), use_container_width=True, hide_index=True)

        st.markdown("#### Fulfilment Summary")
        ful_df = (
            summary_df.groupby("Fulfilment", dropna=False)[
                ["Rows", "Matched", "Missing_Bills", "Invoice_Value", "Total_Bill_Cost", "Reconciled_Cost", "Unmatched_Cost"]
            ]
            .sum()
            .reset_index()
        )
        ful_df["Cost %"] = ful_df.apply(
            lambda r: (r["Total_Bill_Cost"] / r["Invoice_Value"] * 100.0) if r["Invoice_Value"] else 0.0,
            axis=1,
        )
        st.dataframe(_format_money_df(ful_df), use_container_width=True, hide_index=True)

    with tab_master:
        df_all = pd.DataFrame(master_rows)[_UI_TABLE_COLS]
        flags = sorted(df_all["AWB Flag"].unique())
        sel = st.multiselect("Filter by Status Flag", options=flags, default=flags, key="master_flag_filter")
        filtered = df_all[df_all["AWB Flag"].isin(sel)]
        st.caption(f"Showing {min(len(filtered), 500):,} of {len(filtered):,} rows (full dataset available in downloaded Excel workbook).")
        st.dataframe(_format_money_df(filtered.head(500)), use_container_width=True, hide_index=True)

    with tab_awb_missing:
        extra_rows = [r for r in master_rows if r["AWB Flag"] in {"AWB NOT IN ZOHO", "NON-ORDER FEE"}]
        if not extra_rows:
            st.success("All uploaded courier bill rows matched Zoho.")
        else:
            c1, c2 = st.columns(2)
            c1.metric("Rows Not Found in Zoho / Non-Order", f"{len(extra_rows):,}")
            c2.metric("Total Bill Cost Not in Zoho", format_inr(sum(r["Total Cost"] for r in extra_rows)))
            st.dataframe(
                _format_money_df(pd.DataFrame(extra_rows)[_UI_TABLE_COLS], highlight_flags=True),
                use_container_width=True,
                hide_index=True,
            )

    with tab_missing_bills:
        missing_rows = [
            r for r in master_rows
            if r["AWB Flag"] == "MISSING BILL" or (r["AWB Flag"] == "MISSING AWB" and r["SO"])
        ]
        if not missing_rows:
            st.success("No missing bills for any Zoho order.")
        else:
            c1, c2 = st.columns(2)
            c1.metric("Orders Missing Courier Bills", f"{len(missing_rows):,}")
            c2.metric("Missing Bills (Zoho Invoice Value)", format_inr(sum(r["Invoice Value"] for r in missing_rows)))
            st.dataframe(
                _format_money_df(pd.DataFrame(missing_rows)[_UI_TABLE_COLS], highlight_flags=True),
                use_container_width=True,
                hide_index=True,
            )

    with tab_audit:
        st.caption("File-by-file parsing and manual entry audit trail.")
        st.dataframe(_format_money_df(pd.DataFrame(audit_log)), use_container_width=True, hide_index=True)


def main() -> None:
    st.set_page_config(page_title="Shipment Cost Reconciliation", page_icon="📦", layout="wide")
    _inject_styles()

    default_period = _previous_month_label()
    with st.sidebar:
        st.header("⚙️ Report Settings")
        period_label = st.text_input("Report Period", value=default_period, key="report_period_input")
        st.divider()
        st.markdown("**How It Works**")
        st.markdown(
            "1. Upload your Zoho dispatch export.\n"
            "2. Upload bills for each courier found.\n"
            "3. Enter lump-sum costs for local/intercity partners.\n"
            "4. Generate & download the Excel report."
        )
        st.divider()
        st.markdown(
            "**Row Color Legend**\n"
            "- 🟦 Clubbed / Partner Lump-Sum\n"
            "- 🟩 Zero-Cost Match\n"
            "- 🟥 Missing / Unmatched\n"
            "- 🟨 Duplicate AWB\n"
            "- ⬜ Non-Order / Blank SO"
        )

    display_period = period_label.strip() or default_period
    st.markdown(
        f'<div class="app-hero">'
        f'<div class="app-hero-row">'
        f"<div>"
        f"<h1>📦 Shipment Cost Reconciliation</h1>"
        f"<p>AWB-wise courier bill matching, VAS rollups, and local partner cost allocation</p>"
        f"</div>"
        f'<div class="period-badge">Period: {display_period}</div>'
        f"</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        _step_heading(
            1,
            "Upload Zoho Dispatch Export",
            "Upload your Zoho CSV or Excel export to detect required courier bills, manual partners, and zero-cost channels.",
        )
        zoho_upload = st.file_uploader(
            "Zoho CSV / XLSX",
            type=["csv", "xlsx", "xlsm"],
            key="zoho_upload",
            label_visibility="collapsed",
        )

    if zoho_upload is None:
        st.info("Upload your Zoho export above to see which courier bills and manual partner costs are needed.")
        return

    zoho_rows = _parse_zoho_bytes(zoho_upload.name, bytes(zoho_upload.getbuffer()))
    reqs = analyze_zoho_requirements(zoho_rows)
    req_uploaders = reqs["required_uploaders"]
    manual_partners = reqs["manual_partners"]
    zero_partners = reqs["zero_cost_partners"]

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Zoho Rows Detected", f"{len(zoho_rows):,}")
    m2.metric("Courier Uploaders Needed", f"{len(req_uploaders)}")
    m3.metric("Manual Cost Partners", f"{len(manual_partners)}")
    m4.metric("Zero-Cost Channel Rows", f"{sum(z['zoho_rows'] for z in zero_partners):,}")

    if zero_partners:
        with st.expander(f"Zero-Cost Channels Auto-Matched at ₹0 ({sum(z['zoho_rows'] for z in zero_partners):,} orders)"):
            z_df = pd.DataFrame(zero_partners).rename(columns={"partner": "Partner / Channel", "zoho_rows": "Zoho Orders"})
            st.dataframe(z_df, use_container_width=True, hide_index=True)

    grouped_uploads: dict[str, list[Any]] = {}
    if req_uploaders:
        with st.container(border=True):
            _step_heading(
                2,
                "Upload Required Courier Bills",
                "Only couriers found in your Zoho export are shown below. Multiple files per courier are supported.",
            )
            cols = st.columns(2)
            for idx, item in enumerate(req_uploaders):
                key = item["key"]
                with cols[idx % 2]:
                    with st.container(border=True, height=250):
                        st.markdown(f"**{item['label']}** · `{item['zoho_rows']:,} orders`")
                        uploaded = st.file_uploader(
                            f"Upload {item['label']} files",
                            type=["csv", "xlsx", "xlsm", "xls", "xlsb"],
                            accept_multiple_files=True,
                            key=f"up_{key}",
                            label_visibility="collapsed",
                        )
                        grouped_uploads[key] = uploaded
                        if uploaded:
                            st.caption(f"✅ {len(uploaded)} file(s) attached")
                        else:
                            st.caption("⏳ Waiting for bill upload")

    partner_amounts: dict[str, float] = {}
    if manual_partners:
        with st.container(border=True):
            _step_heading(
                3,
                "Enter Total Cost for Local / Intercity / Manual Partners",
                "Enter the total monthly lump-sum amount for non-AWB partners. Leave blank if no bill was received.",
            )
            m_cols = st.columns(3)
            for idx, item in enumerate(manual_partners):
                p_name = item["partner"]
                inv_str = format_inr(item["invoice_value"])
                with m_cols[idx % 3]:
                    entered = st.number_input(
                        f"{p_name}",
                        min_value=0.0,
                        step=100.0,
                        value=None,
                        placeholder="Enter cost",
                        format="%.2f",
                        help=f"{item['zoho_rows']:,} Zoho orders · Invoice value {inv_str}",
                        key=f"man_{p_name}",
                    )
                    partner_amounts[p_name] = float(entered) if entered is not None else 0.0
                    st.caption(f"{item['zoho_rows']:,} orders · Inv Value {inv_str}")

    has_any_bill = any(grouped_uploads.values()) or any(v > 0 for v in partner_amounts.values())
    st.markdown("")
    _, btn_col, _ = st.columns([1.8, 1.4, 1.8])
    with btn_col:
        run_btn = st.button("Generate Reconciled Report", type="primary", use_container_width=True)

    if run_btn:
        if not has_any_bill:
            st.error("Upload at least one courier bill or enter a manual partner cost before running.")
            st.stop()

        with st.spinner("Reconciling shipments, VAS rollups, and courier bills..."):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = pathlib.Path(tmpdir)
                grouped_paths: dict[str, list[pathlib.Path]] = {}
                for key, files in grouped_uploads.items():
                    if files:
                        grouped_paths[key] = _save_uploaded_files(files, tmp_path / "bills" / key)

                bill_records, audit_log = load_bills_from_grouped_files(grouped_paths)
                bill_records.extend(build_partner_records_from_amounts(partner_amounts, audit_log))

                out_name = _download_filename(display_period)
                out_path = tmp_path / out_name
                master_rows, exceptions = run_reconciliation(
                    bill_records=bill_records,
                    audit_log=audit_log,
                    zoho_rows=zoho_rows,
                    output_path=out_path,
                    report_title=f"{display_period} Shipment Cost Reconciliation Summary",
                )
                excel_bytes = io.BytesIO(out_path.read_bytes()).getvalue()

        st.session_state["recon_result"] = {
            "period_label": display_period,
            "download_name": out_name,
            "excel_bytes": excel_bytes,
            "master_rows": master_rows,
            "exceptions": exceptions,
            "audit_log": audit_log,
            "zoho_rows": zoho_rows,
            "bill_records": bill_records,
        }

    if "recon_result" in st.session_state:
        _render_results(st.session_state["recon_result"], display_period)


if __name__ == "__main__":
    main()
