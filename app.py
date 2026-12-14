import io
import re
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Route Summary Master Pro", layout="wide")
st.title("🚌 Monthly Route Summary Automator Pro")


def clean_str(val):
    """Normalize string inputs by stripping extra spaces and converting to uppercase."""
    if pd.isna(val):
        return ""
    cleaned = re.sub(r"\s+", " ", str(val)).strip().upper()
    return cleaned


def parse_page_val(val):
    """Convert page values to numeric (int/float) when possible, else clean text/blank."""
    if pd.isna(val):
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, (int, float)):
        num = float(val)
        return int(num) if num.is_integer() else round(num, 4)

    s = str(val).strip()
    if not s or s.upper() in {"NAN", "NONE", "NULL"}:
        return ""

    num = pd.to_numeric(s, errors="coerce")
    if pd.notna(num):
        f_num = float(num)
        return int(f_num) if f_num.is_integer() else round(f_num, 4)
    return s


def is_number(val):
    """Check if a value is a numeric int or float (excluding bool/NaN)."""
    return (
        isinstance(val, (int, float))
        and not isinstance(val, bool)
        and pd.notna(val)
    )


def parse_mapping_file(uploaded_file, target_keywords=("CODE",), is_page=False):
    """Dynamically parses route-to-code or route-to-page mapping sheets."""
    df_raw = pd.read_excel(uploaded_file)

    start_row = 0
    val_col_idx = 0
    route_col_idx = 1
    found_header = False

    for idx, row in df_raw.iterrows():
        row_str = [clean_str(val) for val in row.values if pd.notna(val)]
        if any(any(kw in s for kw in target_keywords) for s in row_str) or any(
            "ROUTE" in s for s in row_str
        ):
            start_row = idx + 1
            found_header = True
            for col_i, val in enumerate(row.values):
                val_s = clean_str(val)
                if any(kw in val_s for kw in target_keywords):
                    val_col_idx = col_i
                elif "ROUTE" in val_s:
                    route_col_idx = col_i
            break

    if not found_header:
        val_col_idx = 0
        route_col_idx = 1 if len(df_raw.columns) > 1 else 0
        start_row = 0

    mapping = {}
    ignored_headers = {
        "CODE",
        "T-CODE",
        "TCODE",
        "PAGE",
        "PAGE NO",
        "PAGE NUMBER",
        "PG",
        "NAN",
        "",
    }

    for idx in range(start_row, len(df_raw)):
        mapped_val = (
            df_raw.iloc[idx, val_col_idx] if val_col_idx < len(df_raw.columns) else ""
        )
        route_val = (
            df_raw.iloc[idx, route_col_idx]
            if route_col_idx < len(df_raw.columns)
            else ""
        )

        if pd.notna(route_val) and pd.notna(mapped_val):
            r_str = clean_str(route_val)
            if r_str in ["ROUTE", "ROUTE NAME", "NAN", "", "NONE"]:
                continue

            if is_page:
                p_val = parse_page_val(mapped_val)
                if str(p_val).upper() not in ignored_headers and p_val != "":
                    mapping[r_str] = p_val
            else:
                c_str = clean_str(mapped_val)
                if c_str not in ignored_headers:
                    mapping[r_str] = c_str

    return mapping


def style_excel_workbook(writer, df_master):
    """Applies clean formatting and cell styling to output workbook safely."""
    header_fill = PatternFill(
        start_color="0D9488", end_color="0D9488", fill_type="solid"
    )
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    total_fill = PatternFill(
        start_color="FEF08A", end_color="FEF08A", fill_type="solid"
    )
    bold_font = Font(name="Calibri", size=11, bold=True)
    center_align = Alignment(horizontal="center", vertical="center")

    # 1. Style Monthly Summary
    if "Monthly Summary" in writer.sheets:
        ws_master = writer.sheets["Monthly Summary"]
        for col_idx in range(1, len(df_master.columns) + 1):
            cell = ws_master.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center_align

        for row_idx in range(2, len(df_master) + 2):
            is_total_row = row_idx == len(df_master) + 1
            for col_idx in range(1, len(df_master.columns) + 1):
                cell = ws_master.cell(row=row_idx, column=col_idx)
                if is_total_row:
                    cell.fill = total_fill
                    cell.font = bold_font

                col_name = df_master.columns[col_idx - 1]
                if col_name == "Code":
                    cell.alignment = center_align
                elif col_name == "Page":
                    cell.alignment = center_align
                    if is_number(cell.value):
                        cell.number_format = (
                            "0" if float(cell.value).is_integer() else "0.##"
                        )
                elif col_name in [
                    "week 1",
                    "week 2",
                    "week 3",
                    "week 4",
                    "Total Shortages Vol",
                ]:
                    cell.number_format = "#,##0.0"
                elif col_name in ["Shortage Amount"]:
                    cell.number_format = "KSh #,##0.00"

    # 2. Style Daily sheets & Safely auto-adjust column widths
    for sheetname in writer.sheets:
        ws_curr = writer.sheets[sheetname]
        if "Daily" in sheetname:
            max_r = ws_curr.max_row
            max_c = ws_curr.max_column
            for c in range(1, max_c + 1):
                ws_curr.cell(row=max_r, column=c).fill = total_fill
                ws_curr.cell(row=max_r, column=c).font = bold_font
            for r in range(1, max_r + 1):
                ws_curr.cell(row=r, column=max_c).font = bold_font
                if r > 1:
                    code_cell = ws_curr.cell(row=r, column=2)
                    page_cell = ws_curr.cell(row=r, column=3)
                    code_cell.alignment = center_align
                    page_cell.alignment = center_align
                    if is_number(page_cell.value):
                        page_cell.number_format = (
                            "0" if float(page_cell.value).is_integer() else "0.##"
                        )

        for col in ws_curr.columns:
            max_len = 0
            for cell in col:
                val_str = str(cell.value or "")
                line_lens = [len(line) for line in val_str.split("\n")]
                if line_lens:
                    max_len = max(max_len, max(line_lens))
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws_curr.column_dimensions[col_letter].width = max(max_len + 4, 14)


# --- UI CONTROLS ---
col1, col2 = st.columns([1, 1])

with col1:
    codes_file = st.file_uploader(
        "🏷️ Step 1a: Upload Route Codes Sheet (Required)",
        type=["xlsx", "xls"],
        key="codes",
    )
    pages_file = st.file_uploader(
        "📖 Step 1b: Upload Route Page Numbers Sheet (Optional)",
        type=["xlsx", "xls"],
        key="pages",
    )
    master_file = st.file_uploader(
        "📁 Step 2: Upload Existing Master File (Optional)",
        type=["xlsx", "xls"],
        key="master",
    )

with col2:
    selected_week = st.selectbox(
        "📅 Step 3: Select Week to Update:",
        ["week 1", "week 2", "week 3", "week 4"],
    )
    daily_file = st.file_uploader(
        f"📄 Step 4: Upload Raw Daily File ({selected_week})",
        type=["xlsx", "xls"],
        key="daily",
    )
    shortage_rate = st.number_input(
        "Shortage Rate per Unit (KSh):", value=60.0, step=1.0
    )

active_route_mapping = {}
active_page_mapping = {}

if codes_file is not None:
    try:
        active_route_mapping = parse_mapping_file(
            codes_file, target_keywords=("CODE",), is_page=False
        )
        st.success(f"✅ Loaded {len(active_route_mapping)} route codes!")
    except Exception as e:
        st.error(f"⚠️ Error reading Route Codes file: {e}")
else:
    st.info("📌 Please upload your Route Codes file in Step 1a to begin.")

if pages_file is not None:
    try:
        active_page_mapping = parse_mapping_file(
            pages_file, target_keywords=("PAGE", "PG"), is_page=True
        )
        st.success(f"✅ Loaded {len(active_page_mapping)} route page numbers!")
    except Exception as e:
        st.error(f"⚠️ Error reading Page Numbers file: {e}")

st.markdown("---")

if daily_file is not None:
    if not active_route_mapping:
        st.error("❌ You must upload a Route Codes file in Step 1a before processing!")
    elif st.button("🚀 Process & Update Master Workbook", type="primary"):
        try:
            # 1. Parse Daily File
            xls_daily = pd.ExcelFile(daily_file)
            df_raw = pd.read_excel(xls_daily, sheet_name=0)

            day_cols_info = []
            header_has_days = any(str(c).strip().isdigit() for c in df_raw.columns)

            if header_has_days:
                for c_idx, col_name in enumerate(df_raw.columns):
                    c_str = str(col_name).strip()
                    if c_str.isdigit() and c_idx > 0:
                        day_cols_info.append((f"Day {int(c_str)}", c_idx - 1, c_idx))
                start_row = 0
            else:
                for c_idx in range(len(df_raw.columns)):
                    val = df_raw.iloc[0, c_idx]
                    if pd.notna(val) and str(val).strip().isdigit() and c_idx > 0:
                        day_cols_info.append(
                            (f"Day {int(str(val).strip())}", c_idx - 1, c_idx)
                        )
                start_row = 1

            route_records = {}
            unmapped_routes = set()
            unmapped_pages = set()

            for day_label, route_col, val_col in day_cols_info:
                for r in range(start_row, len(df_raw)):
                    r_name = (
                        df_raw.iloc[r, route_col]
                        if route_col < len(df_raw.columns)
                        else None
                    )
                    r_var = (
                        df_raw.iloc[r, val_col]
                        if val_col < len(df_raw.columns)
                        else None
                    )
                    if pd.notna(r_name) and clean_str(r_name) not in [
                        "",
                        "0",
                        "ROUTE",
                        "NAN",
                    ]:
                        r_clean = clean_str(r_name)
                        if r_clean not in active_route_mapping:
                            unmapped_routes.add(r_clean)
                        if active_page_mapping and r_clean not in active_page_mapping:
                            unmapped_pages.add(r_clean)
                        if r_clean not in route_records:
                            route_records[r_clean] = {}
                        v_num = (
                            pd.to_numeric(r_var, errors="coerce")
                            if pd.notna(r_var)
                            else 0.0
                        )
                        route_records[r_clean][day_label] = (
                            float(v_num) if pd.notna(v_num) else 0.0
                        )

            if unmapped_routes:
                st.warning(
                    f"⚠️ Unmapped Route Codes: {', '.join(sorted(unmapped_routes))}. Default code 'T00' assigned."
                )
            if unmapped_pages:
                st.warning(
                    f"⚠️ Unmapped Page Numbers: {', '.join(sorted(unmapped_pages))}. Left blank."
                )

            # 2. Build Daily Grid
            df_daily_grid = pd.DataFrame.from_dict(
                route_records, orient="index"
            ).fillna(0.0)
            df_daily_grid.index.name = "Route"
            df_daily_grid = df_daily_grid.reset_index()

            day_cols_sorted = sorted(
                [c for c in df_daily_grid.columns if c != "Route"],
                key=lambda x: int(x.replace("Day ", "")),
            )
            df_daily_grid = df_daily_grid[["Route"] + day_cols_sorted].sort_values(
                "Route"
            )
            weekly_totals = (
                df_daily_grid.set_index("Route")[day_cols_sorted]
                .sum(axis=1)
                .round(2)
                .to_dict()
            )

            df_daily_grid["Code"] = df_daily_grid["Route"].apply(
                lambda x: active_route_mapping.get(clean_str(x), "T00")
            )
            df_daily_grid["Page"] = df_daily_grid["Route"].apply(
                lambda x: active_page_mapping.get(clean_str(x), "")
            )
            df_daily_grid["Total"] = df_daily_grid[day_cols_sorted].sum(axis=1).round(2)

            final_daily_cols = ["Route", "Code", "Page"] + day_cols_sorted + ["Total"]
            df_daily_grid = df_daily_grid[final_daily_cols]

            daily_totals_row = {"Route": "SUM TOTAL", "Code": "", "Page": ""}
            for col in day_cols_sorted + ["Total"]:
                daily_totals_row[col] = round(float(df_daily_grid[col].sum()), 2)

            df_daily_grid_final = pd.concat(
                [df_daily_grid, pd.DataFrame([daily_totals_row])],
                ignore_index=True,
            )

            # 3. Process Master Summary safely
            existing_sheets = {}
            if master_file is not None:
                xls_master = pd.ExcelFile(master_file)
                for s in xls_master.sheet_names:
                    if s != "Monthly Summary":
                        existing_sheets[s] = pd.read_excel(xls_master, sheet_name=s)
                df_master = (
                    pd.read_excel(xls_master, sheet_name="Monthly Summary")
                    if "Monthly Summary" in xls_master.sheet_names
                    else pd.read_excel(xls_master, sheet_name=0)
                )
            else:
                df_master = pd.DataFrame(
                    columns=["Route", "Page", "week 1", "week 2", "week 3", "week 4"]
                )

            if "Route" in df_master.columns and len(df_master) > 0:
                if str(df_master.iloc[0]["Route"]).strip().upper() == "ROUTE":
                    df_master.columns = df_master.iloc[0].values
                    df_master = df_master.iloc[1:].reset_index(drop=True)

            if "Route" in df_master.columns:
                df_master = df_master[
                    df_master["Route"].astype(str).str.strip().str.upper()
                    != "SUM TOTAL"
                ].copy()
                df_master["Route_Clean"] = df_master["Route"].apply(clean_str)
            else:
                df_master["Route_Clean"] = []

            if "Page" not in df_master.columns:
                df_master["Page"] = ""
            else:
                df_master["Page"] = df_master["Page"].apply(parse_page_val)

            for col in ["week 1", "week 2", "week 3", "week 4"]:
                if col not in df_master.columns:
                    df_master[col] = 0.0
                df_master[col] = pd.to_numeric(df_master[col], errors="coerce").fillna(
                    0.0
                )

            if not df_master.empty:
                df_master = df_master.groupby("Route_Clean", as_index=False).agg(
                    {
                        "Route": "first",
                        "Page": "first",
                        "week 1": "sum",
                        "week 2": "sum",
                        "week 3": "sum",
                        "week 4": "sum",
                    }
                )

            all_routes = sorted(
                list(
                    set(
                        df_master["Route_Clean"] if "Route_Clean" in df_master else []
                    ).union(set(weekly_totals.keys()))
                )
            )
            master_dict = (
                df_master.set_index("Route_Clean").to_dict("index")
                if not df_master.empty
                else {}
            )

            updated_rows = []
            for r in all_routes:
                row_data = master_dict.get(
                    r,
                    {
                        "Route": r,
                        "Page": "",
                        "week 1": 0.0,
                        "week 2": 0.0,
                        "week 3": 0.0,
                        "week 4": 0.0,
                    },
                )
                if r in weekly_totals:
                    row_data[selected_week] = weekly_totals[r]

                total_shortages_vol = round(
                    sum(
                        [
                            float(row_data.get(w, 0.0))
                            for w in ["week 1", "week 2", "week 3", "week 4"]
                        ]
                    ),
                    2,
                )
                shortage_amt = round(total_shortages_vol * shortage_rate, 2)
                code = active_route_mapping.get(r, "T00")
                existing_page = parse_page_val(row_data.get("Page", ""))
                page = active_page_mapping.get(r, existing_page)

                row_data["Route"] = row_data.get("Route", r)
                row_data["Code"] = code
                row_data["Page"] = page
                row_data["Total Shortages Vol"] = total_shortages_vol
                row_data["Shortage Amount"] = shortage_amt
                updated_rows.append(row_data)

            master_cols = [
                "Route",
                "Code",
                "Page",
                "week 1",
                "week 2",
                "week 3",
                "week 4",
                "Total Shortages Vol",
                "Shortage Amount",
            ]
            df_updated_master = pd.DataFrame(updated_rows)[master_cols]

            # 4. Build Final Totals
            total_row = {
                "Route": "SUM TOTAL",
                "Code": "",
                "Page": "",
                "week 1": round(df_updated_master["week 1"].sum(), 2),
                "week 2": round(df_updated_master["week 2"].sum(), 2),
                "week 3": round(df_updated_master["week 3"].sum(), 2),
                "week 4": round(df_updated_master["week 4"].sum(), 2),
                "Total Shortages Vol": round(
                    df_updated_master["Total Shortages Vol"].sum(), 2
                ),
                "Shortage Amount": round(
                    df_updated_master["Shortage Amount"].sum(), 2
                ),
            }
            df_final_master = pd.concat(
                [df_updated_master, pd.DataFrame([total_row])],
                ignore_index=True,
            )

            daily_sheet_name = f"{selected_week.capitalize()} Daily"

            st.success(f"Successfully processed **{selected_week}**!")

            # Executive Summary Metrics
            m1, m2 = st.columns(2)
            m1.metric(
                "Total Shortages Volume",
                f"{df_updated_master['Total Shortages Vol'].sum():,.1f}",
            )
            m2.metric(
                "Total Shortages Amount",
                f"KSh {df_updated_master['Shortage Amount'].sum():,.2f}",
            )

            tab1, tab2 = st.tabs(
                [
                    "📊 Cumulative Monthly Summary",
                    f"📅 {selected_week.capitalize()} Daily Breakdown",
                ]
            )
            with tab1:
                st.dataframe(df_final_master, use_container_width=True)
            with tab2:
                st.dataframe(df_daily_grid_final, use_container_width=True)

            # 5. Write to Excel Output Safely
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df_final_master.to_excel(
                    writer, sheet_name="Monthly Summary", index=False
                )
                df_daily_grid_final.to_excel(
                    writer, sheet_name=daily_sheet_name, index=False
                )

                for s_name, s_df in existing_sheets.items():
                    if s_name not in ["Monthly Summary", daily_sheet_name]:
                        s_df.to_excel(writer, sheet_name=s_name, index=False)

                style_excel_workbook(writer, df_final_master)

            st.download_button(
                label="📥 Download Formatted Master Workbook (.xlsx)",
                data=output.getvalue(),
                file_name=f"Monthly_Route_Summary_Master_{selected_week.replace(' ', '_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        except Exception as e:
            st.error(f"Error processing workbook: {e}")
