# app.py
import io
import re
import pandas as pd
import numpy as np
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Colorwise Consumption Flattener", layout="wide")

# ---------------------------
# Parsing helpers
# ---------------------------

BASE_COLS = [
    "Material Type", "Outsource Option", "Position", "Construction", "Fabric Type",
    "Material Sub Type", "Composition", "Supplier Name", "Article No.", "Measurement",
    "Garment Size", "Component Size", "Option", "Cutting Directions", "Standard"
]

CONSUMPTION_FIELDS = ["Net Cons.", "New Net Cons.", "Wastage %", "Gross Cons.", "Cons. UOM", "Cons-Remarks"]

META_KEYS = [
    "Customer / Department", "Season", "Style / Product Number", "BOM Description",
    "Product Cycle", "Size Range & Ratio"
]

def ws_to_grid(ws):
    """Read a worksheet to a 2D list and fill merged cells with the top-left value."""
    max_row = ws.max_row
    max_col = ws.max_column
    grid = [[None for _ in range(max_col)] for __ in range(max_row)]
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            grid[r - 1][c - 1] = ws.cell(r, c).value

    # Fill merged cells
    for mr in ws.merged_cells.ranges:
        min_row, min_col, max_row2, max_col2 = mr.min_row, mr.min_col, mr.max_row, mr.max_col
        v = ws.cell(min_row, min_col).value
        for r in range(min_row, max_row2 + 1):
            for c in range(min_col, max_col2 + 1):
                if grid[r - 1][c - 1] in (None, ""):
                    grid[r - 1][c - 1] = v

    def norm(x):
        if x is None:
            return None
        if isinstance(x, str):
            x2 = x.replace("\n", " ").replace("  ", " ").strip()
            return x2 if x2 != "" else None
        return x

    grid = [[norm(v) for v in row] for row in grid]
    return grid

def extract_meta(grid):
    """Extract top-panel meta fields like Customer/Season/Style/etc."""
    meta = {}
    for r, row in enumerate(grid[:50]):
        for c, val in enumerate(row):
            if val in META_KEYS:
                v = None
                # value to the right
                for cc in range(c + 1, len(row)):
                    if row[cc] not in (None, ""):
                        v = row[cc]
                        break
                # or value in same column next row
                if v is None and r + 1 < len(grid) and grid[r + 1][c] not in (None, ""):
                    v = grid[r + 1][c]
                meta[val] = v
    return meta

def find_header(grid):
    """Find header row of base columns and the row where the 'Net Cons.' fields appear."""
    header_row = None
    for r, row in enumerate(grid):
        matches = [col for col in BASE_COLS if col in row]
        if len(matches) >= 5:
            header_row = r
            break
    if header_row is None:
        raise ValueError("Could not find the materials table header (base columns).")

    # Find 'Net Cons.' row within the next few lines
    fields_row, color_row = None, None
    for rr in range(header_row + 1, min(header_row + 20, len(grid))):
        row = grid[rr]
        if row and row.count("Net Cons.") >= 1:
            fields_row = rr
            color_row = rr - 1
            break
    if fields_row is None:
        raise ValueError("Could not locate the 'Net Cons.' row that defines color blocks.")

    # Base col positions to know where colors begin
    base_positions = [i for i, v in enumerate(grid[header_row]) if v in BASE_COLS]
    last_base_col = max(base_positions) if base_positions else 0

    # Color blocks start where 'Net Cons.' appears (repeat)
    field_positions = [i for i, v in enumerate(grid[fields_row]) if v == "Net Cons." and i > last_base_col]
    field_positions.sort()

    # Color names sit in the row above; sometimes one cell shifted; adjust heuristically.
    color_map = {}
    for pos in field_positions:
        name = grid[color_row][pos] if pos < len(grid[color_row]) else None
        if not name or name in CONSUMPTION_FIELDS or name == "Artcile Color":
            prev = grid[color_row][pos - 1] if pos - 1 >= 0 else None
            name = prev or name
        color_map[pos] = name
    return header_row, fields_row, color_row, color_map

def parse_sheet(ws):
    grid = ws_to_grid(ws)
    meta = extract_meta(grid)
    header_row, fields_row, color_row, color_map = find_header(grid)

    # Build base columns order
    header = grid[header_row]
    base_cols, base_idxs = [], []
    for i, v in enumerate(header):
        if v in BASE_COLS:
            base_cols.append(v)
            base_idxs.append(i)

    # Build color blocks (the 6 fields per color)
    fields = grid[fields_row]
    blocks = []
    for start_pos, color in color_map.items():
        seq, j, k = [], start_pos, 0
        while j < len(fields) and k < len(CONSUMPTION_FIELDS):
            if fields[j] == CONSUMPTION_FIELDS[k]:
                seq.append(j)
                k += 1
                j += 1
            else:
                j += 1
        if len(seq) == len(CONSUMPTION_FIELDS):
            blocks.append((color, seq))

    # Iterate data rows and flatten
    rows = []
    for r in range(fields_row + 1, len(grid)):
        row = grid[r]
        if row is None:
            continue
        base_vals = [row[i] if i < len(row) else None for i in base_idxs]
        color_vals_any = any(
            (idx < len(row) and row[idx] not in (None, ""))
            for _, seq in blocks for idx in seq
        )
        if not any(v not in (None, "") for v in base_vals) and not color_vals_any:
            continue

        base_dict = {col: (row[i] if i < len(row) else None) for col, i in zip(base_cols, base_idxs)}
        for color, seq in blocks:
            vals = [row[i] if i < len(row) else None for i in seq]
            if not any(v not in (None, "") for v in vals):
                continue
            rec = {
                **base_dict,
                "Color": color,
                "Net Cons.": vals[0],
                "New Net Cons.": vals[1],
                "Wastage %": vals[2],
                "Gross Cons.": vals[3],
                "Cons. UOM": vals[4],
                "Cons-Remarks": vals[5],
            }
            rows.append(rec)

    df = pd.DataFrame(rows)
    # Attach meta fields
    for k, v in meta.items():
        df[k] = v

    # Clean types
    for col in df.select_dtypes(include=["object"]).columns:
        df[col] = df[col].astype(str).str.replace("\n", " ", regex=False).str.strip().replace({"None": np.nan})
    for col in ["Net Cons.", "New Net Cons.", "Wastage %", "Gross Cons."]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df

def parse_workbook(file_like, source_name=None):
    wb = load_workbook(file_like, data_only=True)
    ws = wb.worksheets[0]  # first sheet only (as per your template)
    df = parse_sheet(ws)
    if source_name:
        df["Source File"] = source_name
    return df

def to_excel_bytes(df: pd.DataFrame, sheet_name="Structured"):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    buf.seek(0)
    return buf

# ---------------------------
# Streamlit UI
# ---------------------------

st.title("Colorwise Consumption → Tidy Table")
st.caption("Upload one or more Excel BOM files with merged/unstructured layout; download a clean, tabular dataset.")

uploaded = st.file_uploader(
    "Drop your Excel file(s) here (XLSX)",
    type=["xlsx", "xlsm", "xls"], accept_multiple_files=True
)

col_left, col_right = st.columns([2, 1])
with col_right:
    long_form = True  # we output tidy/long format by design
    run = st.button("Process files", type="primary", use_container_width=True)

if run and uploaded:
    all_dfs = []
    log = []
    with st.status("Parsing…", expanded=True):
        for f in uploaded:
            try:
                st.write(f"Reading **{f.name}** …")
                df = parse_workbook(f, source_name=f.name)
                all_dfs.append(df)
                st.write(f"→ {len(df):,} rows")
            except Exception as e:
                msg = f"❌ {f.name}: {e}"
                log.append(msg)
                st.write(msg)

    if all_dfs:
        combined = pd.concat(all_dfs, ignore_index=True)
        st.success(f"Done. Combined: {len(combined):,} rows × {combined.shape[1]} columns.")

        # Preview
        st.subheader("Preview")
        st.dataframe(combined.head(100), use_container_width=True)

        # Downloads
        xlsx = to_excel_bytes(combined)
        st.download_button(
            "⬇️ Download Excel (structured)",
            data=xlsx, file_name="ColorwiseConsumption_structured.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.download_button(
            "⬇️ Download CSV (structured)",
            data=combined.to_csv(index=False).encode("utf-8"),
            file_name="ColorwiseConsumption_structured.csv",
            mime="text/csv"
        )

        # Some helpful pivots to validate data
        with st.expander("Quick checks"):
            st.write("Rows by Material Type")
            st.dataframe(combined["Material Type"].value_counts())
            st.write("Rows by Color")
            st.dataframe(combined["Color"].value_counts().head(30))
            if "Style / Product Number" in combined.columns:
                st.write("Rows by Style")
                st.dataframe(combined["Style / Product Number"].value_counts())
    else:
        st.error("No data extracted. Check the logs or share a sample.")
elif run and not uploaded:
    st.warning("Please upload at least one Excel file.")
