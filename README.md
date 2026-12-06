# Rx Diversity Trend Analyzer

A Streamlit app that reads an Rx diversity trend workbook, detects its timestamp, carrier, metric, branch, checkpoint, and TU columns, and generates per-carrier pivot tables and trend charts.

## Features

- Upload `.xlsx` or `.xlsm` files in the browser.
- Detect the header row and map common variations in column names.
- Report the detected time range, carriers, checkpoints, and skipped invalid rows.
- Filter by time window, RIC analysis checkpoint, optional TU identifier, and one or more carriers.
- Download an Excel workbook with a pivot sheet and native Excel line chart per selected carrier, plus the filtered source rows for traceability.
- View and download a PNG chart per carrier.

## Run locally

Python 3.9 or newer is recommended.

```bash
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# macOS/Linux:
# source .venv/bin/activate
python -m pip install -r requirements.txt
streamlit run main.py
```

Streamlit prints a local URL (usually `http://localhost:8501`). Open it in a browser and upload the workbook.

## Run as a command-line tool

```bash
python rx_diversity_agent.py "sample input.xlsx"
```

The CLI prompts for the time window, optional checkpoint/TU filters, and carrier selection, then writes a timestamped Excel workbook and PNG chart(s).

## Deploy on Streamlit Community Cloud

1. Push `main.py`, `requirements.txt`, and this `README.md` to the root of a GitHub repository.
2. In Streamlit Community Cloud, create an app from that repository.
3. Set the main file path to `main.py` and deploy.
4. Open the deployed app and upload the Excel workbook.

`requirement.txt` is included as a compatibility copy for systems expecting the singular filename; Streamlit deployment conventionally uses `requirements.txt`.

## Input expectations and validation

The workbook must contain a header row and columns identifying a timestamp, a carrier/LNCEL, and an Rx diversity metric. A branch/dimension column is used to create multiple pivot series when available; otherwise, duplicate measurements at a timestamp are averaged into one series. Checkpoint and TU filters appear when corresponding columns are detected. Rows with invalid timestamps, missing carriers, or nonnumeric metric values are skipped and counted. If a workbook uses different terminology for its metric, update the alias list in `load_data()` in `main.py`.
