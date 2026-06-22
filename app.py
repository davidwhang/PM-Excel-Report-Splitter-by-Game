import streamlit as st
import openpyxl
import pandas as pd
import re
import zipfile
import io
import copy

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
    Scan only real data rows (stop after 20 consecutive empty rows).
    Delete only up to the last actual data row — avoids touching ghost rows.
    Re-append only matching rows.
    """
    matching = []
    last_data_row = data_start - 1
    consecutive_empty = 0
    current_row = data_start

    for row_cells in ws.iter_rows(min_row=data_start):
        row_vals = [c.value for c in row_cells]
        if not any(v is not None for v in row_vals):
            consecutive_empty += 1
            current_row += 1
            if consecutive_empty >= 20:
                break
            continue
        consecutive_empty = 0
        last_data_row = current_row
        current_row += 1
        try:
            ip_val = row_vals[col_idx - 1]
        except IndexError:
            ip_val = None
        if ip_val == game:
            matching.append(row_vals)

    if last_data_row >= data_start:
        ws.delete_rows(data_start, last_data_row - data_start + 1)

    for row_data in matching:
        ws.append(row_data)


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

        # Load workbook ONCE — deep copy in memory for each game (much faster than re-parsing)
        status.text("Loading workbook…")
        wb_template = openpyxl.load_workbook(io.BytesIO(file_bytes))

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, game in enumerate(games):
                status.text(f"Processing {i + 1}/{len(games)}: {game}…")

                # Deep copy in memory — avoids re-parsing XML 31 times
                wb = copy.deepcopy(wb_template)

                for cfg in DATA_SHEETS:
                    ws = next((wb[n] for n in wb.sheetnames if n.lower() == cfg["name"].lower()), None)
                    if not ws:
                        continue
                    col = find_col(ws, cfg["header_excel_row"], cfg["product_ip_col"])
                    if col:
                        filter_sheet(ws, col, cfg["data_start_excel_row"], game)

                out = io.BytesIO()
                wb.save(out)
                zf.writestr(f"{src_stem}_{sanitize(game)}.xlsx", out.getvalue())
                del wb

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
