"""Streamlit app for Rx diversity trend analysis."""
from __future__ import annotations

import io
import re
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st

CHECKPOINTS = ["RET min tilt", "RET max tilt", "All other TU lock test"]


def norm(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value).lower())


def find_column(columns, aliases):
    normalized = {norm(c): c for c in columns}
    for alias in aliases:
        if norm(alias) in normalized:
            return normalized[norm(alias)]
    for col in columns:
        if any(norm(alias) in norm(col) for alias in aliases):
            return col
    return None


def load_data(file_bytes: bytes):
    """Find the first sheet/header row containing timestamp and carrier columns."""
    book = pd.ExcelFile(io.BytesIO(file_bytes))
    found = None
    time_aliases = ["timestamp", "datetime", "date time", "measurement time", "time"]
    carrier_aliases = ["LNCEL", "Rx carrier", "carrier id", "cell id"]
    for sheet in book.sheet_names:
        preview = pd.read_excel(book, sheet_name=sheet, header=None, nrows=40)
        for row_no, row in preview.iterrows():
            values = [str(v).strip() for v in row if pd.notna(v)]
            if find_column(values, time_aliases) and find_column(values, carrier_aliases):
                found = (sheet, int(row_no))
                break
        if found:
            break
    if not found:
        raise ValueError("No header row containing a timestamp and LNCEL/Rx carrier column was found.")
    sheet, header = found
    df = pd.read_excel(book, sheet_name=sheet, header=header).dropna(how="all").copy()
    meta = {
        "sheet": sheet,
        "time": find_column(df.columns, time_aliases),
        "carrier": find_column(df.columns, carrier_aliases),
        "checkpoint": find_column(df.columns, ["RIC analysis checkpoint", "checkpoint", "lock test", "analysis type"]),
        "tu": find_column(df.columns, ["TU identifier", "TU id", "particular TU", "tuning unit"]),
        "branch": find_column(df.columns, ["Rx branch", "Rx diversity dimension", "receive branch", "antenna branch", "branch", "diversity dimension"]),
        "metric": find_column(df.columns, ["Rx diversity metric", "Rx diversity", "Rx Div", "diversity value"]),
    }
    if meta["metric"] is None:
        choices = [c for c in df.columns if re.search(r"rx.*(div|branch)|diversity", norm(c))]
        if len(choices) == 1:
            meta["metric"] = choices[0]
    if not meta["time"] or not meta["carrier"]:
        raise ValueError("Required timestamp or carrier column could not be mapped.")
    if meta["metric"] is None:
        raise ValueError("Could not identify the Rx diversity metric. Check the column headers.")
    df[meta["time"]] = pd.to_datetime(df[meta["time"]], errors="coerce")
    df[meta["metric"]] = pd.to_numeric(df[meta["metric"]], errors="coerce")
    bad = df[meta["time"]].isna() | df[meta["carrier"]].isna() | df[meta["metric"]].isna()
    skipped = int(bad.sum())
    df = df.loc[~bad].copy()
    if df.empty:
        raise ValueError("No valid rows remain after timestamp, carrier, and metric validation.")
    return df, meta, skipped


def create_outputs(data, meta, start, end, checkpoints, tu_id, carriers):
    time_col, carrier_col = meta["time"], meta["carrier"]
    metric_col, branch_col = meta["metric"], meta["branch"]
    window = data[data[time_col].between(pd.Timestamp(start), pd.Timestamp(end))].copy()
    if checkpoints and meta["checkpoint"]:
        ccol = meta["checkpoint"]
        window = window[window[ccol].astype(str).apply(lambda value: any(norm(c) in norm(value) for c in checkpoints))]
    if tu_id and meta["tu"]:
        window = window[window[meta["tu"]].astype(str).str.casefold() == str(tu_id).casefold()]
    if window.empty:
        raise ValueError("No rows match this time window and checkpoint/TU selection.")

    xlsx = io.BytesIO()
    pngs = {}
    with pd.ExcelWriter(xlsx, engine="xlsxwriter", datetime_format="yyyy-mm-dd hh:mm:ss") as writer:
        for carrier in carriers:
            part = window[window[carrier_col].astype(str) == str(carrier)].copy()
            if part.empty:
                continue
            if branch_col:
                pivot = part.pivot_table(index=time_col, columns=branch_col, values=metric_col, aggfunc="mean").sort_index()
            else:
                pivot = part.groupby(time_col)[metric_col].mean().to_frame("Rx diversity").sort_index()
            if pivot.empty:
                continue
            fig, ax = plt.subplots(figsize=(11, 5))
            pivot.plot(ax=ax)
            label = ", ".join(checkpoints) if checkpoints else "All available checkpoints"
            if tu_id:
                label += f"; TU {tu_id}"
            ax.set_title(f"Rx diversity trend — {carrier}\n{label}")
            ax.set_xlabel("Timestamp")
            ax.set_ylabel(str(metric_col))
            ax.legend(title=str(branch_col) if branch_col else "Series", loc="best")
            ax.grid(True, alpha=.25)
            fig.tight_layout()
            png = io.BytesIO()
            fig.savefig(png, format="png", dpi=150)
            plt.close(fig)
            pngs[str(carrier)] = png.getvalue()

            sheet = ("Pivot_" + re.sub(r"[^A-Za-z0-9_-]+", "_", str(carrier)))[:31]
            pivot.to_excel(writer, sheet_name=sheet)
            ws = writer.sheets[sheet]
            ws.freeze_panes(1, 1)
            chart = writer.book.add_chart({"type": "line"})
            for col in range(1, len(pivot.columns) + 1):
                chart.add_series({
                    "name": [sheet, 0, col],
                    "categories": [sheet, 1, 0, len(pivot), 0],
                    "values": [sheet, 1, col, len(pivot), col],
                })
            chart.set_title({"name": f"Rx diversity trend — {carrier}"})
            chart.set_x_axis({"name": "Timestamp", "date_axis": True})
            chart.set_y_axis({"name": str(metric_col)})
            chart.set_legend({"position": "bottom"})
            ws.insert_chart(1, len(pivot.columns) + 3, chart)
            row = len(pivot) + 4
            ws.write(row, 0, "Source data slice (traceability)")
            part.to_excel(writer, sheet_name=sheet, startrow=row + 1, index=False)
            ws.set_column(0, max(1, len(pivot.columns)), 20)
    xlsx.seek(0)
    return xlsx.getvalue(), pngs, len(window)


def main():
    st.set_page_config(page_title="Rx Diversity Trend Analyzer", layout="wide")
    st.title("Rx Diversity Trend Analyzer")
    st.write("Upload a trend workbook, choose a time window and analysis filters, then download pivot charts and source slices.")
    uploaded = st.file_uploader("Excel input workbook", type=["xlsx", "xlsm"])
    if uploaded is None:
        st.info("Upload an Excel workbook to begin.")
        return
    fingerprint = f"{uploaded.name}:{uploaded.size}"
    if st.session_state.get("file_key") != fingerprint:
        try:
            data, meta, skipped = load_data(uploaded.getvalue())
        except Exception as exc:
            st.error(f"Could not load workbook: {exc}")
            return
        st.session_state.update(file_key=fingerprint, data=data, meta=meta, skipped=skipped)
    data, meta, skipped = st.session_state["data"], st.session_state["meta"], st.session_state["skipped"]
    tcol, ccol = meta["time"], meta["carrier"]
    st.success(f"Loaded sheet: {meta['sheet']} | {len(data):,} valid rows | {skipped:,} skipped rows")
    st.caption(f"Detected columns — timestamp: {tcol}; carrier: {ccol}; metric: {meta['metric']}; branch: {meta['branch']}; checkpoint: {meta['checkpoint']}; TU: {meta['tu']}")
    st.write(f"**Time range:** {data[tcol].min()} through {data[tcol].max()}")
    st.write("**Carrier IDs:** " + ", ".join(data[ccol].astype(str).unique()))
    if meta["checkpoint"]:
        st.write("**RIC checkpoint labels:** " + ", ".join(data[meta["checkpoint"]].dropna().astype(str).unique()))

    min_date, max_date = data[tcol].min().date(), data[tcol].max().date()
    a, b = st.columns(2)
    start_date = a.date_input("Start date", value=min_date, min_value=min_date, max_value=max_date)
    end_date = b.date_input("End date", value=max_date, min_value=min_date, max_value=max_date)
    start, end = st.columns(2)
    start_time = start.time_input("Start time", value=data[tcol].min().time())
    end_time = end.time_input("End time", value=data[tcol].max().time())
    start_dt, end_dt = pd.Timestamp.combine(start_date, start_time), pd.Timestamp.combine(end_date, end_time)
    cp_values = data[meta["checkpoint"]].dropna().astype(str).unique().tolist() if meta["checkpoint"] else []
    if cp_values:
        st.subheader("RIC analysis checkpoints")
        options = [x for x in CHECKPOINTS if any(norm(x) in norm(v) for v in cp_values)]
        if not options:
            options = cp_values
        chosen_checkpoints = st.multiselect("Choose one or more checkpoints (empty means all)", options)
    else:
        chosen_checkpoints = []
        st.info("No checkpoint column detected; all checkpoint values will be included.")
    tu_id = None
    if meta["tu"]:
        tu_values = data[meta["tu"]].dropna().astype(str).unique().tolist()
        if tu_values:
            particular = st.checkbox("Lock only a particular TU")
            if particular:
                tu_id = st.selectbox("TU identifier", tu_values)
    selectable = data
    if chosen_checkpoints and meta["checkpoint"]:
        selectable = selectable[selectable[meta["checkpoint"]].astype(str).apply(lambda v: any(norm(x) in norm(v) for x in chosen_checkpoints))]
    carriers = selectable[ccol].dropna().astype(str).unique().tolist()
    selected_carriers = st.multiselect("LNCEL / Rx carrier(s) to chart", carriers)
    if start_dt > end_dt:
        st.error("End time must be at or after start time.")
    elif start_dt < data[tcol].min() or end_dt > data[tcol].max():
        st.error("The selected start and end must be within the detected data range.")
    elif st.button("Generate pivot charts", type="primary"):
        if not selected_carriers:
            st.error("Select at least one carrier.")
        else:
            try:
                workbook, pngs, row_count = create_outputs(data, meta, start_dt, end_dt, chosen_checkpoints, tu_id, selected_carriers)
                st.session_state["result"] = (workbook, pngs, row_count)
            except Exception as exc:
                st.error(f"Analysis could not be completed: {exc}")
    if "result" in st.session_state:
        workbook, pngs, row_count = st.session_state["result"]
        st.success(f"Created pivot workbook for {len(pngs)} carrier(s) using {row_count:,} filtered rows.")
        st.download_button("Download Excel workbook", workbook, file_name="rx_diversity_analysis.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        for carrier, image_bytes in pngs.items():
            st.subheader(f"Carrier {carrier}")
            st.image(image_bytes, use_container_width=True)
            safe = re.sub(r"[^A-Za-z0-9_-]+", "_", carrier)
            st.download_button(f"Download {carrier} chart (PNG)", image_bytes, file_name=f"rx_diversity_{safe}.png", mime="image/png", key=f"png_{safe}")


if __name__ == "__main__":
    main()
