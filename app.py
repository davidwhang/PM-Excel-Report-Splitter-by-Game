import streamlit as st
import openpyxl
import pandas as pd
import re
import zipfile
import io

DATA_SHEETS = [
    {"name": "Data Pre Orders",   "header_excel_row": 3, "product_ip_col": "Product IP", "data_start_excel_row": 6},
    {"name": "Data Sell through", "header_excel_row": 2, "product_ip_col": "Product IP", "data_start_excel_row": 6},
    {"name": "U&I stock",         "header_excel_row": 2, "product_ip_col": "Product IP", "data_start_excel_row": 6},
    {"name": "Summary",           "header_excel_row": 4, "product_ip_col": "Product IP", "data_start_excel_row": 9},
]


def sanitize(name):
    return re.sub(r'[\\/:*?"<>|]', "-", name).strip()


def get_games(file_bytes):
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    games = set()
    for cfg in DATA_SHEETS:
        try:
            df = pd.read_excel(xl, sheet_name=cfg["name"], header=cfg["header_excel_row"] - 1)
            if cfg["product_ip_col"] in df.columns:
                games.update(df[cfg["product_ip_col"]].dropna().unique())
        except Exception:
            pass
    return sorted(games)


def find_col(ws, header_row, col_name):
    for cell in ws[header_row]:
        if cell.value == col_name:
            return cell.column
    return None


def filter_sheet(ws, col_idx, data_start, game):
    """
    Fast: collect matching rows, bulk-delete all data rows, re-append matches.
    Stops scanning after 20 consecutive empty rows to avoid iterating 100k+ ghost rows.
    """
    matching = []
    consecutive_empty = 0

    for row_vals in ws.iter_rows(min_row=data_start, values_only=True):
        if not any(v is not None for v in row_vals):
            consecutive_empty += 1
            if consecutive_empty >= 20:
                break
            continue
        consecutive_empty = 0
        try:
            ip_val = row_vals[col_idx - 1]  # col_idx is 1-based
        except IndexError:
            ip_val = None
        if ip_val == game:
            matching.append(list(row_vals))

    # Single bulk delete of all data rows
    max_row = ws.max_row
    if max_row >= data_start:
        ws.delete_rows(data_start, max_row - data_start + 1)

    # Re-append only the matching rows
    for row_data in matching:
        ws.append(row_data)


def process_game(file_bytes, game):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    for cfg in DATA_SHEETS:
        ws = next((wb[n] for n in wb.sheetnames if n.lower() == cfg["name"].lower()), None)
        if not ws:
            continue
        col = find_col(ws, cfg["header_excel_row"], cfg["product_ip_col"])
        if col:
            filter_sheet(ws, col, cfg["data_start_excel_row"], game)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ── UI ────────────────────────────────────────────────────────────────────────

st.set_page_config(page_title="PM Studios Report Splitter", page_icon="🎮", layout="centered")
st.title("🎮 PM Studios Sell-Through Splitter")
st.caption("Upload the weekly master report → get one file per game as a ZIP.")

uploaded = st.file_uploader("Upload master Excel file (.xlsx)", type=["xlsx"])

if uploaded:
    file_bytes = uploaded.read()
    src_stem = uploaded.name.removesuffix(".xlsx")

    with st.spinner("Reading games from file..."):
        games = get_games(file_bytes)

    st.success(f"Found **{len(games)} games**")
    with st.expander("View game list"):
        st.write(", ".join(games))

    if st.button("Generate all reports", type="primary", use_container_width=True):
        progress = st.progress(0)
        status = st.empty()
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, game in enumerate(games):
                status.text(f"Processing {i + 1}/{len(games)}: {game}…")
                game_bytes = process_game(file_bytes, game)
                zf.writestr(f"{src_stem}_{sanitize(game)}.xlsx", game_bytes)
                progress.progress((i + 1) / len(games))

        zip_buffer.seek(0)
        status.text(f"✅ Done — {len(games)} files ready!")
        progress.empty()

        st.download_button(
            label=f"⬇️  Download all {len(games)} files (.zip)",
            data=zip_buffer,
            file_name=f"{src_stem}_all_games.zip",
            mime="application/zip",
            use_container_width=True,
        )
