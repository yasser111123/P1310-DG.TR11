from datetime import datetime
import io
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import streamlit as st


# =========================================================
# PAGE CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="P1310 PDB DG.TR11",
    page_icon="🇱",
    layout="centered"
)

if "light_mode" not in st.session_state:
    st.session_state.light_mode = False

if "active_mode" not in st.session_state:
    st.session_state.active_mode = "Prog"


# =========================================================
# DARK / LIGHT MODE
# =========================================================

_, top_btn_col = st.columns([6, 1.4])

with top_btn_col:
    toggle_label = "🌙 Dark" if st.session_state.light_mode else "☀️ Light"

    if st.button(toggle_label, key="theme_toggle_btn"):
        st.session_state.light_mode = not st.session_state.light_mode
        st.rerun()


if st.session_state.light_mode:

    bg_color = "#ffffff"
    text_color = "#0f172a"
    heading_color = "#0f172a"

    textarea_bg = "#f8fafc"
    textarea_text = "#0f172a"
    textarea_border = "#cbd5e1"
    placeholder_color = "#64748b"

    select_bg = "#f8fafc"
    select_text = "#0f172a"
    select_border = "#cbd5e1"

    toggle_bg = "#f1f5f9"
    toggle_text = "#0f172a"
    toggle_border = "#cbd5e1"

    logo_color = "#13294b"
    sub_color = "#475569"

    th_bg = "#e2e8f0"
    th_color = "#13294b"
    th_border = "#cbd5e1"

    td_bg = "#ffffff"
    td_color = "#1e293b"
    td_border = "#e2e8f0"

    hr_color = "#e2e8f0"

    warn_bg = "#fef3c7"
    warn_border = "#f59e0b"
    warn_text = "#78350f"

else:

    bg_color = "#0b0f19"
    text_color = "#e2e8f0"
    heading_color = "#e2e8f0"

    textarea_bg = "#111827"
    textarea_text = "#f3f4f6"
    textarea_border = "#1f2937"
    placeholder_color = "#94a3b8"

    select_bg = "#111827"
    select_text = "#f3f4f6"
    select_border = "#1f2937"

    toggle_bg = "#111827"
    toggle_text = "#f3f4f6"
    toggle_border = "#1f2937"

    logo_color = "#ffffff"
    sub_color = "#94a3b8"

    th_bg = "#1e293b"
    th_color = "#38bdf8"
    th_border = "#334155"

    td_bg = "#0f172a"
    td_color = "#cbd5e1"
    td_border = "#1e293b"

    hr_color = "#1f2937"

    warn_bg = "#2d2208"
    warn_border = "#d97706"
    warn_text = "#fde68a"


# =========================================================
# CUSTOM CSS
# =========================================================

st.markdown(f"""
<style>

.stApp, .main, [data-testid="stAppViewContainer"] {{
    background-color: {bg_color} !important;
    color: {text_color} !important;
}}

h1, h2, h3, h4, h5, h6, p, label, .stMarkdown {{
    color: {heading_color} !important;
}}

hr {{
    border-color: {hr_color} !important;
}}


/* WARNING BOX */

div[data-testid="stAlert"] {{
    background-color: {warn_bg} !important;
    border: 1px solid {warn_border} !important;
    border-radius: 10px !important;
    color: {warn_text} !important;
}}

div[data-testid="stAlert"] p,
div[data-testid="stAlert"] span,
div[data-testid="stAlert"] div {{
    color: {warn_text} !important;
}}

div[data-testid="stAlert"] svg {{
    fill: {warn_text} !important;
    color: {warn_text} !important;
}}


/* TEXT AREA */

.stTextArea textarea {{
    background-color: {textarea_bg} !important;
    color: {textarea_text} !important;
    border: 1px solid {textarea_border} !important;
    font-family: 'Consolas', monospace !important;
    font-size: 15px !important;
}}

.stTextArea textarea::placeholder {{
    color: {placeholder_color} !important;
    opacity: 1 !important;
}}

.stTextArea textarea:focus {{
    border-color: #3b82f6 !important;
    box-shadow: 0 0 8px rgba(59, 130, 246, 0.4) !important;
}}


/* SELECT BOX */

div[data-baseweb="select"] > div {{
    background-color: {select_bg} !important;
    color: {select_text} !important;
    border: 1px solid {select_border} !important;
    border-radius: 8px !important;
}}


/* MAIN BUTTONS AND DOWNLOAD BUTTONS */

div.stButton > button,
div[data-testid="stDownloadButton"] > button {{
    background-color: #2563eb !important;
    color: #ffffff !important;
    font-weight: bold !important;
    width: 100%;
    border: none !important;
    padding: 12px !important;
    border-radius: 8px !important;
    transition: background-color 0.2s ease, box-shadow 0.2s ease !important;
}}

div.stButton > button:hover,
div[data-testid="stDownloadButton"] > button:hover {{
    background-color: #1d4ed8 !important;
    box-shadow: 0 0 12px rgba(37, 99, 235, 0.5) !important;
}}


/* THEME TOGGLE */

.st-key-theme_toggle_btn button {{
    background-color: {toggle_bg} !important;
    color: {toggle_text} !important;
    border: 1px solid {toggle_border} !important;
    padding: 6px 10px !important;
    font-size: 13px !important;
    border-radius: 999px !important;
}}

.st-key-theme_toggle_btn button:hover {{
    border-color: #3b82f6 !important;
    box-shadow: none !important;
}}


/* =====================================================
   PROG / PRINT SLIDING TOGGLE
   ===================================================== */

.st-key-mode_selector {{
    width: 100% !important;
    margin: 0 auto !important;
}}

.st-key-mode_selector [data-testid="stRadio"] {{
    width: 100% !important;
}}

.st-key-mode_selector [role="radiogroup"] {{
    display: flex !important;
    flex-direction: row !important;
    flex-wrap: nowrap !important;
    justify-content: space-between !important;
    align-items: center !important;

    background: #9333ff !important;

    padding: 7px !important;
    border-radius: 100px !important;

    gap: 0 !important;
    width: 100% !important;
    box-sizing: border-box !important;
}}

.st-key-mode_selector [role="radiogroup"] label {{
    flex: 1 1 50% !important;
    width: 50% !important;
    min-width: 0 !important;

    display: flex !important;
    justify-content: center !important;
    align-items: center !important;

    padding: 15px 10px !important;
    margin: 0 !important;

    border-radius: 100px !important;
    cursor: pointer !important;

    transition: background-color 0.3s ease !important;
}}

.st-key-mode_selector [role="radiogroup"] label > div:first-child {{
    display: none !important;
}}

.st-key-mode_selector [role="radiogroup"] label p {{
    color: #ffffff !important;
    font-size: 17px !important;
    font-weight: 800 !important;
    margin: 0 !important;
    transition: color 0.3s ease !important;
}}

.st-key-mode_selector [role="radiogroup"] label:has(input:checked) {{
    background: #ffffff !important;
    box-shadow: 0 2px 8px rgba(0,0,0,0.15) !important;
}}

.st-key-mode_selector [role="radiogroup"] label:has(input:checked) p {{
    color: #9333ff !important;
}}

.st-key-mode_selector [role="radiogroup"] label:hover {{
    opacity: 0.9 !important;
}}


/* LOGO */

.brand-logo-container {{
    text-align: center;
    margin-bottom: 8px;
}}

.brand-logo {{
    font-family: 'Arial Black', sans-serif;
    font-size: 54px;
    font-weight: 900;
    color: {logo_color} !important;
    letter-spacing: 4px;
    margin-bottom: -5px;
    transition: color 0.25s ease;
}}

.brand-sub {{
    color: {sub_color} !important;
    font-family: 'Consolas', monospace;
    font-size: 13px;
    font-weight: bold;
    letter-spacing: 1.5px;
}}


/* TABLES */

th {{
    background-color: {th_bg} !important;
    color: {th_color} !important;
    text-align: center !important;
    border-bottom: 2px solid {th_border} !important;
}}

td {{
    background-color: {td_bg} !important;
    color: {td_color} !important;
    text-align: center !important;
    border-bottom: 1px solid {td_border} !important;
}}

</style>
""", unsafe_allow_html=True)


# =========================================================
# CONFIGURATION
# =========================================================

EXCEL_FILE = "DG.TR11.  Splices_X1310_HARN DASHBOARD DG(1).xlsx"

SHEET_NAME = "Synthese"

CAROUSEL_OPTIONS = [
    "CAROUSEL 1",
    "CAROUSEL 2",
    "CAROUSEL 3",
    "CAROUSEL 4"
]

SHIFT_OPTIONS = ["Matin", "AM"]


# =========================================================
# HELPER FUNCTIONS
# =========================================================

def sanitize_filename_part(text):

    cleaned = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        str(text or "").strip()
    )

    return cleaned.strip("_")


def build_print_xlsx_filename(
    carousel_val,
    shift_val,
    matched_refs_text,
    dt_obj
):

    parts = ["P1310_PDB_DG"]

    c_part = sanitize_filename_part(carousel_val)
    s_part = sanitize_filename_part(shift_val)

    if c_part:
        parts.append(c_part)

    if s_part:
        parts.append(s_part)

    if matched_refs_text and matched_refs_text != "-":

        ref_tokens = [
            sanitize_filename_part(r)
            for r in matched_refs_text.splitlines()
            if sanitize_filename_part(r)
        ]

        if ref_tokens:

            refs_joined = "-".join(ref_tokens[:3])

            if len(ref_tokens) > 3:
                refs_joined += f"_plus{len(ref_tokens) - 3}"

            parts.append(refs_joined[:45])

    parts.append(dt_obj.strftime("%Y-%m-%d_%H-%M-%S"))

    return "_".join(parts) + ".xlsx"


def clean_digits(val):

    if val is None:
        return ""

    s = str(val).strip()

    if len(s) > 4 and s[-1].isalpha() and "--" not in s:
        s = s[:-1]

    return "".join(c for c in s if c.isdigit())


def format_num_val(val):

    if val is None or str(val).strip() == "":
        return "-"

    if isinstance(val, (int, float)) and float(val).is_integer():
        return str(int(val))

    return str(val).strip()


def extract_ref_and_qty(line_text):

    tokens = re.findall(r"\d+[a-zA-Z0-9_-]*", line_text)

    if not tokens:
        return 1, ""

    qty_sum = 0
    ref_token = ""

    for tok in tokens:

        digits = "".join(c for c in tok if c.isdigit())

        if len(digits) >= 4:
            ref_token = tok

        elif digits.isdigit():
            qty_sum += int(digits)

    if not ref_token:

        ref_token = tokens[-1]

        digits_last = "".join(
            c for c in ref_token if c.isdigit()
        )

        if digits_last.isdigit() and len(digits_last) < 4:

            if qty_sum >= int(digits_last):
                qty_sum -= int(digits_last)

    if qty_sum == 0:
        qty_sum = 1

    return qty_sum, ref_token


# =========================================================
# EXCEL GENERATION
# =========================================================

def build_single_table_xlsx(
    sheet_title,
    rows_data,
    top_banner_lines=None,
    title_banner=None
):

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title

    title_fill = PatternFill(
        start_color="13294B",
        end_color="13294B",
        fill_type="solid"
    )

    title_font = Font(
        name="Calibri",
        size=14,
        bold=True,
        color="FFFFFF"
    )

    banner_label_fill = PatternFill(
        start_color="E2E8F0",
        end_color="E2E8F0",
        fill_type="solid"
    )

    banner_label_font = Font(
        name="Calibri",
        size=11,
        bold=True,
        color="13294B"
    )

    banner_val_fill = PatternFill(
        start_color="F8FAFC",
        end_color="F8FAFC",
        fill_type="solid"
    )

    banner_val_font = Font(
        name="Calibri",
        size=11,
        bold=True,
        color="0F172A"
    )

    header_fill = PatternFill(
        start_color="13294B",
        end_color="13294B",
        fill_type="solid"
    )

    header_font = Font(
        name="Calibri",
        size=11,
        bold=True,
        color="FFFFFF"
    )

    total_fill = PatternFill(
        start_color="E2E8F0",
        end_color="E2E8F0",
        fill_type="solid"
    )

    total_font = Font(
        name="Calibri",
        size=11,
        bold=True,
        color="0F172A"
    )

    body_font = Font(
        name="Calibri",
        size=11,
        color="0F172A"
    )

    thin_side = Side(
        border_style="thin",
        color="CBD5E1"
    )

    cell_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side
    )

    num_cols = max(
        len(rows_data[0].keys()) if rows_data else 4,
        4
    )

    current_row = 1

    if title_banner:

        ws.merge_cells(
            start_row=current_row,
            start_column=1,
            end_row=current_row,
            end_column=num_cols
        )

        t_cell = ws.cell(
            current_row,
            1,
            str(title_banner).upper()
        )

        t_cell.fill = title_fill
        t_cell.font = title_font

        t_cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

        for c_i in range(1, num_cols + 1):
            ws.cell(current_row, c_i).border = cell_border

        ws.row_dimensions[current_row].height = 28

        current_row += 1

    if top_banner_lines:

        for row_pairs in top_banner_lines:

            pairs = (
                row_pairs
                if isinstance(row_pairs[0], (list, tuple))
                else [row_pairs]
            )

            col_cursor = 1
            max_lines_in_row = 1

            for label_txt, val_txt in pairs:

                val_str = str(val_txt or "")

                line_count = max(
                    val_str.count("\n") + 1,
                    1
                )

                max_lines_in_row = max(
                    max_lines_in_row,
                    line_count
                )

                c_lbl = ws.cell(
                    current_row,
                    col_cursor,
                    label_txt
                )

                c_lbl.fill = banner_label_fill
                c_lbl.font = banner_label_font

                c_lbl.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True
                )

                c_lbl.border = cell_border

                c_val = ws.cell(
                    current_row,
                    col_cursor + 1,
                    val_str
                )

                c_val.fill = banner_val_fill
                c_val.font = banner_val_font

                c_val.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True
                )

                c_val.border = cell_border

                col_cursor += 2

            ws.row_dimensions[current_row].height = max(
                20,
                max_lines_in_row * 18 + 4
            )

            current_row += 1

        ws.row_dimensions[current_row].height = 10
        current_row += 1

    if not rows_data:

        ws.cell(current_row, 1, "No Data")

    else:

        headers = list(rows_data[0].keys())

        header_row_idx = current_row

        for col_idx, h_name in enumerate(headers, start=1):

            cell = ws.cell(
                header_row_idx,
                col_idx,
                h_name
            )

            cell.fill = header_fill
            cell.font = header_font

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

            cell.border = cell_border

        ws.row_dimensions[header_row_idx].height = 24

        current_row += 1

        for row_dict in rows_data:

            vals = [
                row_dict.get(h, "")
                for h in headers
            ]

            is_total = (
                str(vals[0]).strip().upper() == "TOTAL"
            )

            max_lines = max(
                str(v or "").count("\n") + 1
                for v in vals
            )

            ws.row_dimensions[current_row].height = max(
                20,
                max_lines * 18 + 4
            )

            for c_idx, val in enumerate(vals, start=1):

                c_cell = ws.cell(
                    current_row,
                    c_idx,
                    val
                )

                c_cell.font = (
                    total_font if is_total else body_font
                )

                if is_total:
                    c_cell.fill = total_fill

                c_cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                    wrap_text=True
                )

                c_cell.border = cell_border

            current_row += 1

        for col_cells in ws.columns:

            col_letter = openpyxl.utils.get_column_letter(
                col_cells[0].column
            )

            longest_line = 0

            for cell in col_cells:

                for part in str(cell.value or "").splitlines():

                    longest_line = max(
                        longest_line,
                        len(part)
                    )

            ws.column_dimensions[col_letter].width = max(
                longest_line + 6,
                15
            )

    buf = io.BytesIO()

    wb.save(buf)

    buf.seek(0)

    return buf.getvalue()


# =========================================================
# LOAD SYNTHese DATA
# =========================================================

@st.cache_data
def load_synthese_data(excel_path):

    if not os.path.exists(excel_path):
        return None

    wb = openpyxl.load_workbook(
        excel_path,
        data_only=True
    )

    if SHEET_NAME not in wb.sheetnames:
        return None

    ws = wb[SHEET_NAME]

    col_map = {}

    for c in range(1, ws.max_column + 1):

        header_val = ws.cell(2, c).value

        if header_val is not None:

            col_map[str(header_val).strip()] = c

    cond_col = col_map.get("Cond", 3)
    version_col = col_map.get("Version", 4)

    wires_left_col = col_map.get("Wires Left", 10)
    wires_right_col = col_map.get("Wires Right", 11)

    n_ref_col = col_map.get("N ref(s)", 18)

    ref_columns = []

    for c in range(n_ref_col + 1, ws.max_column + 1):

        full_ref = ws.cell(1, c).value
        short_ref = ws.cell(2, c).value

        if full_ref is not None or short_ref is not None:

            full_str = (
                str(full_ref).strip()
                if full_ref is not None
                else str(short_ref).strip()
            )

            ref_columns.append({

                "col": c,

                "full_ref": full_str,

                "short_ref": (
                    str(short_ref).strip()
                    if short_ref is not None
                    else ""
                ),

                "digits": clean_digits(
                    full_str if full_ref is not None else short_ref
                )

            })

    rows = []
    wires_map = {}
    cond_options = set()

    for r in range(3, ws.max_row + 1):

        cond_val = ws.cell(r, cond_col).value

        if cond_val is None or str(cond_val).strip() == "":
            continue

        cond_str = str(cond_val).strip()

        cond_options.add(cond_str)

        ver_str = format_num_val(
            ws.cell(r, version_col).value
        )

        w_left = format_num_val(
            ws.cell(r, wires_left_col).value
        )

        w_right = format_num_val(
            ws.cell(r, wires_right_col).value
        )

        wires_map[(cond_str, ver_str)] = (
            f"{w_left}/{w_right}"
        )

        active_refs = []

        for rc in ref_columns:

            cell_val = ws.cell(r, rc["col"]).value

            if (
                cell_val is not None
                and str(cell_val).strip() != ""
                and str(cell_val).strip() != "0"
            ):

                active_refs.append(rc)

        rows.append({

            "cond": cond_str,

            "version": ver_str,

            "active_refs": active_refs

        })

    return {

        "ref_columns": ref_columns,

        "rows": rows,

        "wires_map": wires_map,

        "cond_options": sorted(cond_options)

    }


# =========================================================
# MATCH REFERENCES
# =========================================================

def compute_matches(
    lines,
    selected_conds,
    deselected_conds,
    data
):

    matches_table = []
    cond_ver_qty = {}

    total_qty = 0

    selected_set = set(selected_conds or [])
    deselected_set = set(deselected_conds or [])

    has_ep_filter = bool(
        selected_set or deselected_set
    )

    for line in lines:

        qty, raw_ref = extract_ref_and_qty(line)

        search_d = clean_digits(raw_ref)

        if not search_d:
            continue

        matched_cols = [

            rc for rc in data["ref_columns"]

            if (
                rc["digits"].endswith(search_d)
                or search_d.endswith(rc["digits"])
            )

        ]

        if not matched_cols:
            continue

        matched_col_indices = {
            mc["col"] for mc in matched_cols
        }

        found_any_row = False

        for row in data["rows"]:

            cond_name = row["cond"]

            if selected_set and cond_name not in selected_set:
                continue

            if deselected_set and cond_name in deselected_set:
                continue

            for active in row["active_refs"]:

                if active["col"] in matched_col_indices:

                    found_any_row = True

                    ver_name = row["version"]

                    key = (cond_name, ver_name)

                    cond_ver_qty[key] = (
                        cond_ver_qty.get(key, 0) + qty
                    )

                    total_qty += qty

                    matches_table.append({

                        "Input": search_d,

                        "Reference": active["full_ref"],

                        "EP": cond_name,

                        "Version": ver_name,

                        "Qty": qty

                    })

        if not found_any_row and not has_ep_filter:

            matches_table.append({

                "Input": search_d,

                "Reference": matched_cols[0]["full_ref"],

                "EP": "Not in any EP",

                "Version": "-",

                "Qty": qty

            })

    return matches_table, cond_ver_qty, total_qty


# =========================================================
# FIND UNMATCHED REFERENCES
# =========================================================

def find_unmatched_refs(lines, data):

    not_found = []

    for line in lines:

        _, raw_ref = extract_ref_and_qty(line)

        search_d = clean_digits(raw_ref)

        if not search_d:
            continue

        matched = [

            rc["full_ref"]

            for rc in data["ref_columns"]

            if (
                rc["digits"].endswith(search_d)
                or search_d.endswith(rc["digits"])
            )

        ]

        if not matched and search_d not in not_found:

            not_found.append(search_d)

    return not_found


# =========================================================
# EXTRACT ENTERED REFERENCES
# =========================================================

def extract_entered_refs_stacked(lines, data):

    refs_out = []

    for line in lines:

        _, raw_ref = extract_ref_and_qty(line)

        search_d = clean_digits(raw_ref)

        if not search_d:
            continue

        matched = [

            rc["full_ref"]

            for rc in data["ref_columns"]

            if (
                rc["digits"].endswith(search_d)
                or search_d.endswith(rc["digits"])
            )

        ]

        if matched:

            chosen = matched[0]

            if chosen not in refs_out:
                refs_out.append(chosen)

    return "\n".join(refs_out) if refs_out else "-"


# =========================================================
# MAIN WINDOW
# =========================================================

def render_main_window(mode_name, data, cond_choices):

    st.markdown(
        "### 📝 Write down the reference with quantity :"
    )

    input_text = st.text_area(

        "",

        height=160,

        placeholder="Example :\n0122 126\n0510 21",

        key=f"input_text_{mode_name}"

    )

    selected_carousel = None
    selected_shift = None

    ep_key = f"filter_ep_{mode_name}"

    deselect_ep_key = f"deselect_ep_{mode_name}"

    # =====================================================
    # PROG MODE
    # =====================================================

    if mode_name == "Prog":

        col_btn, col_filter, col_deselect = st.columns(
            [1.2, 1, 1]
        )

        with col_btn:

            run_clicked = st.button(
                "Press to Continue ",
                key=f"run_btn_{mode_name}"
            )

        with col_filter:

            selected_conds = st.multiselect(

                "Filter EP",

                options=cond_choices,

                placeholder="Select The EPS",

                label_visibility="collapsed",

                key=ep_key

            )

        with col_deselect:

            deselected_conds = st.multiselect(

                "Deselect EP",

                options=cond_choices,

                placeholder="Deselect The EPS",

                label_visibility="collapsed",

                key=deselect_ep_key

            )

    # =====================================================
    # PRINT MODE
    # =====================================================

    else:

        row1_btn, row1_ep, row1_deselect = st.columns(
            [1.2, 1, 1]
        )

        with row1_btn:

            run_clicked = st.button(
                "Press to Continue ",
                key=f"run_btn_{mode_name}"
            )

        with row1_ep:

            selected_conds = st.multiselect(

                "Filter EP",

                options=cond_choices,

                placeholder="Select The EPS",

                label_visibility="collapsed",

                key=ep_key

            )

        with row1_deselect:

            deselected_conds = st.multiselect(

                "Deselect EP",

                options=cond_choices,

                placeholder="Deselect The EPS",

                label_visibility="collapsed",

                key=deselect_ep_key

            )

        row2_carousel, row2_shift = st.columns([1, 1])

        with row2_carousel:

            selected_carousel = st.selectbox(

                "Select Carousel",

                options=["All Carousels"] + CAROUSEL_OPTIONS,

                index=0,

                label_visibility="collapsed",

                key=f"select_carousel_{mode_name}"

            )

        with row2_shift:

            selected_shift = st.selectbox(

                "Select Shift",

                options=["All Shifts"] + SHIFT_OPTIONS,

                index=0,

                label_visibility="collapsed",

                key=f"select_shift_{mode_name}"

            )

    if not run_clicked or data is None:
        return

    if not input_text.strip():

        st.warning(
            "⚠️ Please enter a reference such as `5117` first."
        )

        return

    lines = [
        ln.strip()
        for ln in input_text.strip().splitlines()
        if ln.strip()
    ]

    matches_table, cond_ver_qty, total_qty = compute_matches(
        lines,
        selected_conds,
        deselected_conds,
        data
    )

    unmatched_refs = find_unmatched_refs(lines, data)

    st.markdown("---")

    if unmatched_refs:

        if mode_name == "Print":

            st.warning(
                "⚠️ Reference(s) not found in database "
                "and excluded from Excel: "
                + ", ".join(unmatched_refs)
            )

        else:

            st.warning(
                "⚠️ Reference(s) not found in database: "
                + ", ".join(unmatched_refs)
            )

    # =====================================================
    # PROG RESULTS
    # =====================================================

    if mode_name == "Prog":

        st.markdown("### 🎯 References Details:")

        display_details = (
            matches_table
            if matches_table
            else [
                {
                    "Input": "-",
                    "Reference": "Null",
                    "EP": "-",
                    "Version": "-",
                    "Qty": 0
                }
            ]
        )

        st.table(display_details)

        details_xlsx = build_single_table_xlsx(
            "References Details",
            display_details
        )

        det_btn_col, _ = st.columns([1.2, 1])

        with det_btn_col:

            st.download_button(

                label="📥 Export Details (.xlsx)",

                data=details_xlsx,

                file_name=f"DG_TR11_{mode_name}_References_Details.xlsx",

                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",

                key=f"export_details_xlsx_{mode_name}"

            )

        st.markdown("### 📊Versions And Quantity ")

        summary_rows = []

        for (cond_name, ver_name), q_sum in sorted(

            cond_ver_qty.items(),

            key=lambda item: (

                item[0][0],

                int(item[0][1])
                if item[0][1].isdigit()
                else 9999

            )

        ):

            wires_lr = data["wires_map"].get(
                (cond_name, ver_name),
                "-"
            )

            summary_rows.append({

                "EP": cond_name,

                "Version": ver_name,

                "Total Qty": q_sum,

                "Wires (L/R)": wires_lr

            })

        if summary_rows:

            summary_rows.append({

                "EP": "TOTAL",

                "Version": "-",

                "Total Qty": total_qty,

                "Wires (L/R)": "-"

            })

        else:

            summary_rows.append({

                "EP": "Null",

                "Version": "-",

                "Total Qty": 0,

                "Wires (L/R)": "-"

            })

        st.table(summary_rows)

        summary_xlsx = build_single_table_xlsx(
            "Versions And Quantity",
            summary_rows
        )

        sum_btn_col, _ = st.columns([1.2, 1])

        with sum_btn_col:

            st.download_button(

                label="📥 Export Versions & Qty (.xlsx)",

                data=summary_xlsx,

                file_name=f"DG_TR11_{mode_name}_Versions_And_Quantity.xlsx",

                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",

                key=f"export_summary_xlsx_{mode_name}"

            )

    # =====================================================
    # PRINT RESULTS
    # =====================================================

    else:

        st.markdown("### 📊Versions And Quantity ")

        summary_rows = []

        for (cond_name, ver_name), q_sum in sorted(

            cond_ver_qty.items(),

            key=lambda item: (

                item[0][0],

                int(item[0][1])
                if item[0][1].isdigit()
                else 9999

            )

        ):

            summary_rows.append({

                "EP": cond_name,

                "Version": ver_name,

                "Total Qty": q_sum,

                "Status": "",

                "Delivered": ""

            })

        if summary_rows:

            summary_rows.append({

                "EP": "TOTAL",

                "Version": "-",

                "Total Qty": total_qty,

                "Status": "",

                "Delivered": ""

            })

        else:

            summary_rows.append({

                "EP": "Null",

                "Version": "-",

                "Total Qty": 0,

                "Status": "",

                "Delivered": ""

            })

        st.table(summary_rows)

        now_dt = datetime.now()

        export_date_str = now_dt.strftime("%d/%m/%Y")

        export_time_hms = now_dt.strftime("%H:%M:%S")

        carousel_val = (
            selected_carousel
            if selected_carousel
            else "All Carousels"
        )

        shift_val = (
            selected_shift
            if selected_shift
            else "All Shifts"
        )

        ref_val_stacked = extract_entered_refs_stacked(
            lines,
            data
        )

        top_banner = [

            (
                ("Carousel / Shift", f"{carousel_val} / {shift_val}"),

                ("Ref", ref_val_stacked)

            ),

            (

                ("Date", export_date_str),

                ("Time", export_time_hms)

            )

        ]

        summary_xlsx = build_single_table_xlsx(

            "Versions And Quantity",

            summary_rows,

            top_banner_lines=top_banner,

            title_banner="P1310 PDB DG"

        )

        smart_print_filename = build_print_xlsx_filename(

            carousel_val,

            shift_val,

            ref_val_stacked,

            now_dt

        )

        sum_btn_col, _ = st.columns([1.2, 1])

        with sum_btn_col:

            st.download_button(

                label="📥 Export Versions & Qty (.xlsx)",

                data=summary_xlsx,

                file_name=smart_print_filename,

                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",

                key=f"export_summary_xlsx_{mode_name}"

            )


# =========================================================
# LEONI HEADER
# =========================================================

st.markdown(

    '''
    <div class="brand-logo-container">

        <div class="brand-logo">LEONI</div>

        <div class="brand-sub">
            P1310 PDB DG.TR11
        </div>

    </div>
    ''',

    unsafe_allow_html=True

)


# =========================================================
# PROG / PRINT SLIDING SELECTOR
# =========================================================

selected_mode = st.radio(

    "Mode",

    ["Prog", "Print"],

    index=(
        0 if st.session_state.active_mode == "Prog"
        else 1
    ),

    horizontal=True,

    label_visibility="collapsed",

    key="mode_selector"

)

st.session_state.active_mode = selected_mode


# =========================================================
# LOAD EXCEL DATABASE
# =========================================================

st.markdown("---")

data = load_synthese_data(EXCEL_FILE)

if data is None:

    st.error(
        f"❌ File '{EXCEL_FILE}' was not found "
        "in the same folder as `app.py`."
    )

else:

    cond_choices = data["cond_options"]

    render_main_window(
        st.session_state.active_mode,
        data,
        cond_choices
    )
