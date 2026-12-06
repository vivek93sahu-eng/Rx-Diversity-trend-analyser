"""Rx diversity trend agent.

Requirements: pandas, openpyxl, xlsxwriter, matplotlib.
Install: python -m pip install pandas openpyxl xlsxwriter matplotlib
Run: python rx_diversity_agent.py [input.xlsx]
"""
from __future__ import annotations

import argparse
import logging
import re
import sys
from pathlib import Path
from typing import Optional

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

LOG = logging.getLogger("rx_diversity_agent")
CHECKPOINTS = ["RET min tilt", "RET max tilt", "All other TU lock test"]


def norm(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value).lower())


def find_column(columns, aliases) -> Optional[object]:
    normalized = {norm(c): c for c in columns}
    for alias in aliases:
        if norm(alias) in normalized:
            return normalized[norm(alias)]
    for c in columns:
        key = norm(c)
        if any(norm(a) in key for a in aliases):
            return c
    return None


def load_workbook(path: Path):
    if not path.is_file():
        raise ValueError(f"Input file does not exist: {path}")
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Please provide an Excel workbook (.xlsx or .xlsm).")
    book = pd.ExcelFile(path)
    candidates = []
    for sheet in book.sheet_names:
        preview = pd.read_excel(book, sheet_name=sheet, header=None, nrows=30)
        for i, row in preview.iterrows():
            vals = [str(v).strip() for v in row if pd.notna(v)]
            if not vals:
                continue
            t = find_column(vals, ["timestamp", "datetime", "date time", "measurement time", "time"])
            c = find_column(vals, ["LNCEL", "Rx carrier", "carrier id", "cell id"])
            if t and c:
                candidates.append((sheet, int(i)))
                break
    if not candidates:
        raise ValueError("Could not find a header row with timestamp and LNCEL/Rx carrier columns.")
    sheet, header = candidates[0]
    df = pd.read_excel(book, sheet_name=sheet, header=header)
    df = df.dropna(how="all").copy()
    time_col = find_column(df.columns, ["timestamp", "datetime", "date time", "measurement time", "time"])
    carrier_col = find_column(df.columns, ["LNCEL", "Rx carrier", "carrier id", "cell id"])
    checkpoint_col = find_column(df.columns, ["RIC analysis checkpoint", "checkpoint", "lock test", "analysis type"])
    tu_col = find_column(df.columns, ["TU identifier", "TU id", "particular TU", "tuning unit"])
    branch_col = find_column(df.columns, ["Rx branch", "Rx diversity dimension", "receive branch", "antenna branch", "branch", "diversity dimension"])
    # Metric aliases are deliberately specific to avoid accidentally charting unrelated KPIs.
    metric_col = find_column(df.columns, ["Rx diversity metric", "Rx diversity", "Rx Div", "diversity value"])
    if metric_col is None:
        possible = [c for c in df.columns if re.search(r"rx.*(div|branch)|diversity", norm(c))]
        if len(possible) == 1:
            metric_col = possible[0]
    if metric_col is None:
        raise ValueError("Could not identify the Rx diversity metric column from the headers.")
    for col, label in [(time_col, "timestamp"), (carrier_col, "carrier")]:
        if col is None:
            raise ValueError(f"Missing required {label} column.")
    df[time_col] = pd.to_datetime(df[time_col], errors="coerce")
    df[metric_col] = pd.to_numeric(df[metric_col], errors="coerce")
    invalid = df[time_col].isna() | df[carrier_col].isna() | df[metric_col].isna()
    skipped = int(invalid.sum())
    if skipped:
        LOG.warning("Skipped %d rows with missing/invalid timestamp, carrier, or numeric metric.", skipped)
    df = df.loc[~invalid].copy()
    if df.empty:
        raise ValueError("No usable rows remain after validating timestamp, carrier, and metric values.")
    return df, {"sheet": sheet, "time": time_col, "carrier": carrier_col, "checkpoint": checkpoint_col,
                "tu": tu_col, "branch": branch_col, "metric": metric_col, "skipped": skipped}


def prompt_time(label: str, low: pd.Timestamp, high: pd.Timestamp) -> pd.Timestamp:
    while True:
        raw = input(f"{label} ({low} to {high}): ").strip()
        try:
            value = pd.to_datetime(raw, errors="raise")
            if value < low or value > high:
                print("That time is outside the data range. Try again.")
                continue
            return value
        except (ValueError, TypeError):
            print("Enter a valid date/time, for example 2025-04-15 13:30.")


def choose_checkpoints(df, meta):
    col = meta["checkpoint"]
    if col is None:
        print("No RIC checkpoint column was detected; all rows will be included.")
        return df, ["All available data"]
    available = df[col].dropna().astype(str).unique().tolist()
    print("RIC checkpoint values found:", ", ".join(available) if available else "none")
    print("Select checkpoint filters (comma-separated numbers); Enter selects all available values:")
    for i, name in enumerate(CHECKPOINTS, 1):
        print(f"  {i}. {name}")
    if meta["tu"] is not None:
        print("  4. Lock only a particular TU (enter its identifier on the next prompt)")
    while True:
        answer = input("Selection: ").strip()
        if not answer:
            return df, available or ["All available data"]
        try:
            nums = sorted(set(int(x.strip()) for x in answer.split(",")))
            max_option = 4 if meta["tu"] is not None else 3
            if any(n < 1 or n > max_option for n in nums) or (4 in nums and len(nums) > 1):
                raise ValueError
            if nums == [4]:
                return df, ["Particular TU"]
            selected = [CHECKPOINTS[n-1] for n in nums]
            filtered = df[df[col].astype(str).str.casefold().isin({x.casefold() for x in selected})]
            if not filtered.empty:
                return filtered, selected
            # A selected checkpoint may be represented by additional text in source labels.
            filtered = df[df[col].astype(str).apply(lambda x: any(norm(s) in norm(x) for s in selected))]
            if not filtered.empty:
                return filtered, selected
            print("Those checkpoint labels are not present in the data. Choose again.")
        except ValueError:
            print("Enter one or more menu numbers separated by commas, such as 1,3.")


def choose_tu(df, meta):
    col = meta["tu"]
    if col is None:
        return df, []
    values = df[col].dropna().astype(str).unique().tolist()
    print("TU identifiers:", ", ".join(values) if values else "none")
    if not values:
        return df, []
    while True:
        ans = input("Lock only a particular TU? Enter TU ID, or press Enter to skip: ").strip()
        if not ans:
            return df, []
        match = next((v for v in values if v.casefold() == ans.casefold()), None)
        if match is not None:
            return df[df[col].astype(str).str.casefold() == match.casefold()], [f"TU {match}"]
        print("That TU identifier is not present. Try again.")


def choose_carriers(df, col):
    ids = df[col].dropna().astype(str).unique().tolist()
    print("Available LNCEL / Rx carriers:")
    for i, value in enumerate(ids, 1):
        print(f"  {i}. {value}")
    while True:
        ans = input("Select one or more numbers or IDs (comma-separated): ").strip()
        try:
            chosen = []
            for item in ans.split(","):
                item = item.strip()
                if item.isdigit() and 1 <= int(item) <= len(ids):
                    chosen.append(ids[int(item)-1])
                else:
                    found = next((v for v in ids if v.casefold() == item.casefold()), None)
                    if found is None:
                        raise ValueError
                    chosen.append(found)
            chosen = list(dict.fromkeys(chosen))
            if chosen:
                return chosen
        except ValueError:
            pass
        print("Choose valid carrier numbers or IDs, separated by commas.")


def safe_name(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", value).strip("_")[:50] or "carrier"


def export_analysis(source, meta, frame, start, end, carriers, labels, out_path):
    time_col, carrier_col = meta["time"], meta["carrier"]
    branch_col, metric_col = meta["branch"], meta["metric"]
    stamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    out_path = out_path.with_name(f"{out_path.stem}_{stamp}{out_path.suffix}")
    with pd.ExcelWriter(out_path, engine="xlsxwriter", datetime_format="yyyy-mm-dd hh:mm:ss") as writer:
        for carrier in carriers:
            part = frame[(frame[carrier_col].astype(str) == carrier) & frame[time_col].between(start, end)].copy()
            if part.empty:
                print(f"No rows for carrier {carrier} in this window; skipped.")
                continue
            if branch_col is None:
                # With no branch field, the metric is a single series. Duplicate timestamps are averaged.
                pivot = part.groupby(time_col)[metric_col].mean().to_frame("Rx diversity")
            else:
                pivot = part.pivot_table(index=time_col, columns=branch_col, values=metric_col, aggfunc="mean")
            pivot = pivot.sort_index()
            chart_path = out_path.parent / f"{out_path.stem}_{safe_name(carrier)}.png"
            ax = pivot.plot(kind="line", figsize=(11, 5), marker=None)
            ax.set_title(f"Rx diversity trend — {carrier}\nCheckpoints: {', '.join(labels)}")
            ax.set_xlabel("Timestamp")
            ax.set_ylabel(str(metric_col))
            ax.legend(title=str(branch_col) if branch_col is not None else "Series", loc="best")
            ax.grid(True, alpha=.25)
            ax.figure.tight_layout()
            ax.figure.savefig(chart_path, dpi=150)
            plt.close(ax.figure)
            sheet = ("Pivot_" + safe_name(carrier))[:31]
            pivot.to_excel(writer, sheet_name=sheet, startrow=0)
            ws = writer.sheets[sheet]
            ws.freeze_panes(1, 1)
            # Native Excel line chart references the pivot table written above.
            chart = writer.book.add_chart({"type": "line"})
            for col_num in range(1, len(pivot.columns) + 1):
                chart.add_series({
                    "name": [sheet, 0, col_num],
                    "categories": [sheet, 1, 0, len(pivot), 0],
                    "values": [sheet, 1, col_num, len(pivot), col_num],
                })
            chart.set_title({"name": f"Rx diversity trend — {carrier}"})
            chart.set_x_axis({"name": "Timestamp", "date_axis": True})
            chart.set_y_axis({"name": str(metric_col)})
            chart.set_legend({"position": "bottom"})
            ws.insert_chart(1, len(pivot.columns) + 3, chart, {"x_scale": 1.2, "y_scale": 1.2})
            source_row = len(pivot) + 4
            ws.write(source_row, 0, "Source data slice (traceability)")
            part.to_excel(writer, sheet_name=sheet, startrow=source_row + 1, index=False)
            ws.set_column(0, max(1, len(pivot.columns)), 20)
    if not out_path.exists() or out_path.stat().st_size == 0:
        raise IOError("Output workbook was not created successfully.")
    # Reopen to ensure the workbook is readable and contains expected sheets.
    check = pd.ExcelFile(out_path, engine="openpyxl")
    if not check.sheet_names:
        raise IOError("Output workbook validation failed: no sheets found.")
    return out_path


def run_one(df, meta, output_base):
    time_col = meta["time"]
    low, high = df[time_col].min(), df[time_col].max()
    start = prompt_time("Start time", low, high)
    while True:
        end = prompt_time("End time", low, high)
        if end >= start:
            break
        print("End time must be at or after start time. Try again.")
    frame = df[df[time_col].between(start, end)].copy()
    frame, labels = choose_checkpoints(frame, meta)
    frame, tu_labels = choose_tu(frame, meta)
    labels += tu_labels
    if frame.empty:
        print("No rows match this time/checkpoint/TU selection. Restarting analysis questions.")
        return None
    carriers = choose_carriers(frame, meta["carrier"])
    path = export_analysis(df, meta, frame, start, end, carriers, labels, output_base)
    print(f"Created workbook: {path}")
    print("Created PNG chart(s) beside the workbook.")
    return path


def main():
    parser = argparse.ArgumentParser(description="Create pivot-style Rx diversity trend charts from Excel data.")
    parser.add_argument("input", nargs="?", help="Input Excel file path")
    parser.add_argument("-o", "--output", default="rx_diversity_analysis.xlsx", help="Output workbook base path")
    args = parser.parse_args()
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s: %(message)s")
    raw_path = args.input or input("Input Excel file path: ").strip().strip('"')
    try:
        df, meta = load_workbook(Path(raw_path).expanduser())
    except Exception as exc:
        print(f"Could not load input: {exc}", file=sys.stderr)
        return 2
    times = df[meta["time"]]
    print(f"Loaded sheet '{meta['sheet']}' with {len(df)} usable rows ({meta['skipped']} skipped).")
    print(f"Detected columns: timestamp={meta['time']}; carrier={meta['carrier']}; metric={meta['metric']}; branch={meta['branch']}; checkpoint={meta['checkpoint']}; TU={meta['tu']}")
    print(f"Time range: {times.min()} to {times.max()}")
    print("Carrier IDs:", ", ".join(df[meta["carrier"]].astype(str).unique()))
    if meta["checkpoint"] is not None:
        print("RIC checkpoints:", ", ".join(df[meta["checkpoint"]].dropna().astype(str).unique()))
    while True:
        try:
            run_one(df, meta, Path(args.output).expanduser())
        except (KeyboardInterrupt, EOFError):
            print("\nAnalysis ended.")
            return 0
        except Exception as exc:
            print(f"Analysis could not be completed: {exc}", file=sys.stderr)
        while True:
            again = input("Run another analysis? (y/n): ").strip().lower()
            if again in ("y", "yes"):
                break
            if again in ("n", "no"):
                print("Done.")
                return 0
            print("Enter y or n.")


if __name__ == "__main__":
    raise SystemExit(main())
