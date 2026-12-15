from datetime import datetime
import io
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import streamlit as st

st.set_page_config(page_title="P1310 PDB DG.TR11", page_icon="🇱", layout="centered")

if "light_mode" not in st.session_state:
    st.session_state.light_mode = False

if "active_mode" not in st.session_state:
    st.session_state.active_mode = "Prog"

# Top bar for Dark / Light mode toggle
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
    inactive_mode_bg = "#e2e8f0"
    inactive_mode_txt = "#475569"
    inactive_mode_border = "#cbd5e1"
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
    inactive_mode_bg = "#161e2e"
    inactive_mode_txt = "#94a3b8"
    inactive_mode_border = "#334155"
    warn_bg = "#2d2208"
    warn_border = "#d97706"
    warn_text = "#fde68a"

active_mode = st.session_state.active_mode

# Distinct active colors for Prog, Print, and Shift Leaders
prog_bg = "#2563eb" if active_mode == "Prog" else inactive_mode_bg
prog_txt = "#ffffff" if active_mode == "Prog" else inactive_mode_txt
prog_border = "#60a5fa" if active_mode == "Prog" else inactive_mode_border
prog_shadow = "0 0 14px rgba(37, 99, 235, 0.55)" if active_mode == "Prog" else "none"

print_bg = "#7c3aed" if active_mode == "Print" else inactive_mode_bg
print_txt = "#ffffff" if active_mode == "Print" else inactive_mode_txt
print_border = "#a78bfa" if active_mode == "Print" else inactive_mode_border
print_shadow = "0 0 14px rgba(124, 58, 237, 0.55)" if active_mode == "Print" else "none"

sl_bg = "#059669" if active_mode == "Shift Leaders" else inactive_mode_bg
sl_txt = "#ffffff" if active_mode == "Shift Leaders" else inactive_mode_txt
sl_border = "#34d399" if active_mode == "Shift Leaders" else inactive_mode_border
sl_shadow = "0 0 14px rgba(5, 150, 105, 0.55)" if active_mode == "Shift Leaders" else "none"

if active_mode == "Prog":
    mode_badge_color = "#3b82f6"
    mode_badge_text = "PROG"
elif active_mode == "Print":
    mode_badge_color = "#8b5cf6"
    mode_badge_text = "PRINT"
else:
    mode_badge_color = "#10b981"
    mode_badge_text = "SHIFT LEADERS"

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

    /* Clean readable warning box in both Light and Dark modes */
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

    div[data-baseweb="select"] > div,
    div[data-baseweb="input"] > div {{
        background-color: {select_bg} !important;
        color: {select_text} !important;
        border: 1px solid {select_border} !important;
        border-radius: 8px !important;
    }}
    div[data-baseweb="input"] input {{
        background-color: {select_bg} !important;
        color: {select_text} !important;
    }}

    /* Action buttons ("Press to Continue") & Download buttons */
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

    /* Theme toggle pill button */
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

    /* Keep Prog, Print & Shift Leaders side-by-side on both PC and phone */
    [data-testid="stHorizontalBlock"]:has(.st-key-mode_prog_btn) {{
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        justify-content: center !important;
        align-items: center !important;
        gap: 10px !important;
        width: 100% !important;
    }}
    [data-testid="stHorizontalBlock"]:has(.st-key-mode_prog_btn) > [data-testid="stColumn"] {{
        flex: 0 0 auto !important;
        width: auto !important;
        min-width: 0 !important;
    }}
    .st-key-mode_prog_btn button,
    .st-key-mode_print_btn button,
    .st-key-mode_sl_btn button {{
        min-width: 106px !important;
        padding: 9px 14px !important;
        border-radius: 10px !important;
        font-size: 14px !important;
        font-weight: 800 !important;
        transition: all 0.2s ease !important;
    }}
    .st-key-mode_sl_btn button {{
        min-width: 132px !important;
    }}
    .st-key-mode_prog_btn button {{
        background-color: {prog_bg} !important;
        color: {prog_txt} !important;
        border: 1.5px solid {prog_border} !important;
        box-shadow: {prog_shadow} !important;
    }}
    .st-key-mode_prog_btn button:hover {{
        background-color: {prog_bg} !important;
        opacity: 0.92;
    }}
    .st-key-mode_print_btn button {{
        background-color: {print_bg} !important;
        color: {print_txt} !important;
        border: 1.5px solid {print_border} !important;
        box-shadow: {print_shadow} !important;
    }}
    .st-key-mode_print_btn button:hover {{
        background-color: {print_bg} !important;
        opacity: 0.92;
    }}
    .st-key-mode_sl_btn button {{
        background-color: {sl_bg} !important;
        color: {sl_txt} !important;
        border: 1.5px solid {sl_border} !important;
        box-shadow: {sl_shadow} !important;
    }}
    .st-key-mode_sl_btn button:hover {{
        background-color: {sl_bg} !important;
        opacity: 0.92;
    }}

    .active-mode-indicator {{
        text-align: center;
        margin-top: 8px;
        font-family: 'Consolas', monospace;
        font-size: 12px;
        font-weight: 700;
        letter-spacing: 1px;
    }}
    .active-mode-dot {{
        display: inline-block;
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background-color: {mode_badge_color};
        margin-right: 6px;
    }}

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

EXCEL_FILE = "DG.TR11.  Splices_X1310_HARN DASHBOARD DG(1).xlsx"
SHEET_NAME = "Synthese"

CAROUSEL_OPTIONS = ["CAROUSEL 1", "CAROUSEL 2", "CAROUSEL 3", "CAROUSEL 4"]
SHIFT_OPTIONS = ["Matin", "AM"]

SHIFT_LEADERS_EPS = {
    "Moufide Manal": [
        "E38", "E41", "E42", "E12", "E13", "E52", "E25", "E53",
        "E48", "E20", "E21", "E49",
    ],
    "Terras Mariem": [
        "E01", "E02", "E03", "E04", "E05", "E50", "E51", "E08",
        "E09", "E39", "E40", "E22", "E46", "ES1", "ES3", "ES2",
        "E47", "E29",
    ],
    "Saadia Lamine": ["E06", "E07", "E10", "E11", "E23", "E24", "E30"],
}
SHIFT_LEADER_NAMES = list(SHIFT_LEADERS_EPS.keys())

# Specific EP pairs to merge into a single row when both appear in the same ref & version
MERGED_EP_PAIRS = [
    ("02", "04"),
    ("03", "05"),
    ("39", "40"),
    ("06", "07"),
    ("41", "42"),
    ("50", "51"),
    ("08", "09"),
    ("10", "11"),
    ("12", "13"),
    ("20", "21"),
]

# Special combined super-pair ONLY for E02/E04 and E03/E05 sharing the same reference
SUPER_PAIR_MEMBERS = ("E02/E04", "E03/E05")
SUPER_PAIR_LABEL = "E02/E04|E03/E05"

# Special combined pair ONLY for ES1 and ES2 sharing the same reference
ES_PAIR_MEMBERS = ("ES1", "ES2")
ES_PAIR_LABEL = "ES1/ES2"


def ep_num_key(ep_str):
    digits = "".join(c for c in str(ep_str or "") if c.isdigit())
    return digits.zfill(2) if digits else str(ep_str or "").strip().upper()


def normalize_ep_token(ep_str):
    s = str(ep_str or "").strip().upper()
    if not s:
        return ""
    if s.startswith("ES"):
        return s
    digits = "".join(c for c in s if c.isdigit())
    if digits:
        return f"E{digits.zfill(2)}"
    return s


def ep_label_matches_leader(ep_label, leader_ep_set):
    if not leader_ep_set:
        return True
    parts = re.split(r"[/|]+", str(ep_label or ""))
    return any(normalize_ep_token(p) in leader_ep_set for p in parts if p.strip())


def format_ep_pair_label(a_code, b_code):
    return f"E{ep_num_key(a_code)}/E{ep_num_key(b_code)}"


def is_valid_wires_str(w_str):
    if not w_str:
        return False
    s = str(w_str).strip()
    return s not in ("", "-", "-/-", "None")


def combine_wires_strings(w1_str, w2_str):
    if is_valid_wires_str(w1_str):
        return str(w1_str).strip()
    if is_valid_wires_str(w2_str):
        return str(w2_str).strip()
    return "-"


def sanitize_filename_part(text):
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", str(text or "").strip())
    return cleaned.strip("_")


def build_print_xlsx_filename(
    carousel_val,
    shift_val,
    matched_refs_text,
    dt_obj,
    prefix="P1310_PDB_DG",
    leader_val=None,
    include_carousel=True,
):
    parts = [prefix]
    if leader_val and leader_val != "All Shift Leaders":
        l_part = sanitize_filename_part(leader_val)
        if l_part:
            parts.append(l_part)
    if include_carousel and carousel_val:
        c_part = sanitize_filename_part(carousel_val)
        if c_part:
            parts.append(c_part)
    s_part = sanitize_filename_part(shift_val)
    if s_part:
        parts.append(s_part)

    if matched_refs_text and matched_refs_text != "-":
        ref_tokens = [sanitize_filename_part(r) for r in matched_refs_text.splitlines() if sanitize_filename_part(r)]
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
        digits_last = "".join(c for c in ref_token if c.isdigit())
        if digits_last.isdigit() and len(digits_last) < 4 and qty_sum >= int(digits_last):
            qty_sum -= int(digits_last)

    if qty_sum == 0:
        qty_sum = 1

    return qty_sum, ref_token


def build_single_table_xlsx(sheet_title, rows_data, top_banner_lines=None, title_banner=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_title

    title_fill = PatternFill(start_color="13294B", end_color="13294B", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")

    banner_label_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    banner_label_font = Font(name="Calibri", size=11, bold=True, color="13294B")
    banner_val_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    banner_val_font = Font(name="Calibri", size=11, bold=True, color="0F172A")

    header_fill = PatternFill(start_color="13294B", end_color="13294B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    total_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    body_font = Font(name="Calibri", size=11, color="0F172A")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    num_cols = max(len(rows_data[0].keys()) if rows_data else 4, 4)
    current_row = 1

    if title_banner:
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=num_cols)
        t_cell = ws.cell(current_row, 1, str(title_banner).upper())
        t_cell.fill = title_fill
        t_cell.font = title_font
        t_cell.alignment = Alignment(horizontal="center", vertical="center")
        for c_i in range(1, num_cols + 1):
            ws.cell(current_row, c_i).border = cell_border
        ws.row_dimensions[current_row].height = 28
        current_row += 1

    if top_banner_lines:
        for row_pairs in top_banner_lines:
            pairs = row_pairs if (isinstance(row_pairs[0], (list, tuple))) else [row_pairs]
            col_cursor = 1
            max_lines_in_row = 1
            for label_txt, val_txt in pairs:
                val_str = str(val_txt or "")
                line_count = max(val_str.count("\n") + 1, 1)
                if line_count > max_lines_in_row:
                    max_lines_in_row = line_count

                c_lbl = ws.cell(current_row, col_cursor, label_txt)
                c_lbl.fill = banner_label_fill
                c_lbl.font = banner_label_font
                c_lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c_lbl.border = cell_border

                c_val = ws.cell(current_row, col_cursor + 1, val_str)
                c_val.fill = banner_val_fill
                c_val.font = banner_val_font
                c_val.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c_val.border = cell_border

                col_cursor += 2

            ws.row_dimensions[current_row].height = max(22, max_lines_in_row * 20 + 6)
            current_row += 1

        ws.row_dimensions[current_row].height = 10
        current_row += 1

    if not rows_data:
        ws.cell(current_row, 1, "No Data")
    else:
        headers = list(rows_data[0].keys())
        header_row_idx = current_row

        for col_idx, h_name in enumerate(headers, start=1):
            cell = ws.cell(header_row_idx, col_idx, h_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border
        ws.row_dimensions[header_row_idx].height = 24
        current_row += 1

        for row_dict in rows_data:
            vals = [row_dict.get(h, "") for h in headers]
            is_total = str(vals[0]).strip().upper() == "TOTAL"
            max_lines = max((str(v or "").count("\n") + 1) for v in vals)
            ws.row_dimensions[current_row].height = max(20, max_lines * 18 + 4)

            for c_idx, val in enumerate(vals, start=1):
                c_cell = ws.cell(current_row, c_idx, val)
                c_cell.font = total_font if is_total else body_font
                if is_total:
                    c_cell.fill = total_fill
                c_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c_cell.border = cell_border
            current_row += 1

        for col_cells in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col_cells[0].column)
            longest_line = 0
            for cell in col_cells:
                for part in str(cell.value or "").splitlines():
                    if len(part) > longest_line:
                        longest_line = len(part)
            ws.column_dimensions[col_letter].width = max(longest_line + 6, 15)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


@st.cache_data
def load_synthese_data(excel_path):
    if not os.path.exists(excel_path):
        return None

    wb = openpyxl.load_workbook(excel_path, data_only=True)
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
            full_str = str(full_ref).strip() if full_ref is not None else str(short_ref).strip()
            ref_columns.append({
                "col": c,
                "full_ref": full_str,
                "short_ref": str(short_ref).strip() if short_ref is not None else "",
                "digits": clean_digits(full_str if full_ref is not None else short_ref),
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
        ver_str = format_num_val(ws.cell(r, version_col).value)
        w_left = format_num_val(ws.cell(r, wires_left_col).value)
        w_right = format_num_val(ws.cell(r, wires_right_col).value)
        wires_map[(cond_str, ver_str)] = f"{w_left}/{w_right}"

        active_refs = []
        for rc in ref_columns:
            cell_val = ws.cell(r, rc["col"]).value
            if cell_val is not None and str(cell_val).strip() != "" and str(cell_val).strip() != "0":
                active_refs.append(rc)

        rows.append({
            "cond": cond_str,
            "version": ver_str,
            "active_refs": active_refs,
        })

    return {
        "ref_columns": ref_columns,
        "rows": rows,
        "wires_map": wires_map,
        "cond_options": sorted(cond_options),
    }


def apply_ep_pair_merging(raw_entries, wires_map):
    by_ref_ver = {}
    for item in raw_entries:
        group_key = (item["ref_key"], item["ver"])
        by_ref_ver.setdefault(group_key, []).append(item)

    merged_rows = []
    for (ref_key, ver_name), items in by_ref_ver.items():
        by_norm_ep = {}
        for it in items:
            norm = ep_num_key(it["ep"])
            by_norm_ep.setdefault(norm, []).append(it)

        consumed_norms = set()

        for a_raw, b_raw in MERGED_EP_PAIRS:
            a_norm = ep_num_key(a_raw)
            b_norm = ep_num_key(b_raw)
            if a_norm in by_norm_ep and b_norm in by_norm_ep:
                a_items = by_norm_ep[a_norm]
                b_items = by_norm_ep[b_norm]
                consumed_norms.add(a_norm)
                consumed_norms.add(b_norm)

                qty_val = a_items[0]["qty"]
                min_order = min(
                    min(x["sort_order"] for x in a_items),
                    min(x["sort_order"] for x in b_items),
                )
                w_a = wires_map.get((a_items[0]["ep"], ver_name), "-")
                w_b = wires_map.get((b_items[0]["ep"], ver_name), "-")
                single_ep_wires = combine_wires_strings(w_a, w_b)

                merged_rows.append({
                    "line_idx": a_items[0]["line_idx"],
                    "ref_key": ref_key,
                    "input": a_items[0]["input"],
                    "reference": a_items[0]["reference"],
                    "ep": format_ep_pair_label(a_norm, b_norm),
                    "version": ver_name,
                    "qty": qty_val,
                    "wires_lr": single_ep_wires,
                    "sort_order": min_order,
                })

        for it in items:
            norm = ep_num_key(it["ep"])
            if norm in consumed_norms:
                continue
            w_single = wires_map.get((it["ep"], ver_name), "-")
            merged_rows.append({
                "line_idx": it["line_idx"],
                "ref_key": ref_key,
                "input": it["input"],
                "reference": it["reference"],
                "ep": it["ep"],
                "version": ver_name,
                "qty": it["qty"],
                "wires_lr": w_single,
                "sort_order": it["sort_order"],
            })

    by_ref_only = {}
    for row in merged_rows:
        by_ref_only.setdefault(row["ref_key"], []).append(row)

    final_rows = []
    for ref_key, r_items in by_ref_only.items():
        first_by_ep = {}
        for r in r_items:
            if r["ep"] in SUPER_PAIR_MEMBERS and r["ep"] not in first_by_ep:
                first_by_ep[r["ep"]] = r

        consumed_super = set()
        if SUPER_PAIR_MEMBERS[0] in first_by_ep and SUPER_PAIR_MEMBERS[1] in first_by_ep:
            p1 = first_by_ep[SUPER_PAIR_MEMBERS[0]]
            p2 = first_by_ep[SUPER_PAIR_MEMBERS[1]]
            min_ord = min(p1["sort_order"], p2["sort_order"])
            combined_ver = f"{p1['version']}|{p2['version']}"
            combined_wires = f"{p1['wires_lr']} | {p2['wires_lr']}"
            consumed_super.update(SUPER_PAIR_MEMBERS)

            final_rows.append({
                "line_idx": p1["line_idx"],
                "ref_key": ref_key,
                "input": p1["input"],
                "reference": p1["reference"],
                "ep": SUPER_PAIR_LABEL,
                "version": combined_ver,
                "qty": p1["qty"],
                "wires_lr": combined_wires,
                "sort_order": min_ord,
            })

        first_by_es = {}
        for r in r_items:
            if r["ep"] in ES_PAIR_MEMBERS and r["ep"] not in first_by_es:
                first_by_es[r["ep"]] = r

        consumed_es = set()
        if ES_PAIR_MEMBERS[0] in first_by_es and ES_PAIR_MEMBERS[1] in first_by_es:
            e1 = first_by_es[ES_PAIR_MEMBERS[0]]
            e2 = first_by_es[ES_PAIR_MEMBERS[1]]
            min_ord = min(e1["sort_order"], e2["sort_order"])
            combined_ver = f"{e1['version']}/{e2['version']}"
            combined_wires = f"{e1['wires_lr']} | {e2['wires_lr']}"
            consumed_es.update(ES_PAIR_MEMBERS)

            final_rows.append({
                "line_idx": e1["line_idx"],
                "ref_key": ref_key,
                "input": e1["input"],
                "reference": e1["reference"],
                "ep": ES_PAIR_LABEL,
                "version": combined_ver,
                "qty": e1["qty"],
                "wires_lr": combined_wires,
                "sort_order": min_ord,
            })

        for r in r_items:
            if r["ep"] not in consumed_super and r["ep"] not in consumed_es:
                final_rows.append(r)

    final_rows.sort(key=lambda r: r["sort_order"])
    return final_rows


def build_summary_entries(merged_items):
    super_by_pair = {}
    es_by_pair = {}
    other_buckets = {}

    for m in merged_items:
        ep_name = m["ep"]
        if ep_name == "Not in any EP":
            continue

        if ep_name in SUPER_PAIR_MEMBERS:
            super_by_pair.setdefault(ep_name, []).append(m)
        elif ep_name in ES_PAIR_MEMBERS:
            es_by_pair.setdefault(ep_name, []).append(m)
        else:
            key = (ep_name, m["version"], m["wires_lr"])
            if key not in other_buckets:
                other_buckets[key] = {
                    "ep": ep_name,
                    "version": m["version"],
                    "total_qty": 0,
                    "wires_lr": m["wires_lr"],
                    "sort_order": m["sort_order"],
                }
            other_buckets[key]["total_qty"] += m["qty"]
            other_buckets[key]["sort_order"] = min(other_buckets[key]["sort_order"], m["sort_order"])

    summary_list = []

    if SUPER_PAIR_MEMBERS[0] in super_by_pair and SUPER_PAIR_MEMBERS[1] in super_by_pair:
        items_1 = super_by_pair[SUPER_PAIR_MEMBERS[0]]
        items_2 = super_by_pair[SUPER_PAIR_MEMBERS[1]]

        ver_1 = "|".join(dict.fromkeys(str(x["version"]) for x in items_1))
        ver_2 = "|".join(dict.fromkeys(str(x["version"]) for x in items_2))
        wires_1 = " | ".join(dict.fromkeys(str(x["wires_lr"]) for x in items_1))
        wires_2 = " | ".join(dict.fromkeys(str(x["wires_lr"]) for x in items_2))

        qty_by_line = {}
        for x in items_1 + items_2:
            l_idx = x["line_idx"]
            if l_idx not in qty_by_line:
                qty_by_line[l_idx] = x["qty"]

        min_ord = min(
            min(x["sort_order"] for x in items_1),
            min(x["sort_order"] for x in items_2),
        )

        summary_list.append({
            "ep": SUPER_PAIR_LABEL,
            "version": f"{ver_1}|{ver_2}",
            "total_qty": sum(qty_by_line.values()),
            "wires_lr": f"{wires_1} | {wires_2}",
            "sort_order": min_ord,
        })
    else:
        for _, m_list in super_by_pair.items():
            sub_buckets = {}
            for m in m_list:
                s_key = (m["ep"], m["version"], m["wires_lr"])
                if s_key not in sub_buckets:
                    sub_buckets[s_key] = {
                        "ep": m["ep"],
                        "version": m["version"],
                        "total_qty": 0,
                        "wires_lr": m["wires_lr"],
                        "sort_order": m["sort_order"],
                    }
                sub_buckets[s_key]["total_qty"] += m["qty"]
                sub_buckets[s_key]["sort_order"] = min(sub_buckets[s_key]["sort_order"], m["sort_order"])
            summary_list.extend(sub_buckets.values())

    if ES_PAIR_MEMBERS[0] in es_by_pair and ES_PAIR_MEMBERS[1] in es_by_pair:
        es_items_1 = es_by_pair[ES_PAIR_MEMBERS[0]]
        es_items_2 = es_by_pair[ES_PAIR_MEMBERS[1]]

        # Pair per ref_key when both ES1 and ES2 exist on the same reference
        by_ref_1 = {}
        for x in es_items_1:
            by_ref_1.setdefault(x["ref_key"], x)
        by_ref_2 = {}
        for x in es_items_2:
            by_ref_2.setdefault(x["ref_key"], x)

        common_refs = [rk for rk in by_ref_1 if rk in by_ref_2]
        if common_refs:
            for rk in common_refs:
                x1 = by_ref_1[rk]
                x2 = by_ref_2[rk]
                summary_list.append({
                    "ep": ES_PAIR_LABEL,
                    "version": f"{x1['version']}/{x2['version']}",
                    "total_qty": x1["qty"],
                    "wires_lr": f"{x1['wires_lr']} | {x2['wires_lr']}",
                    "sort_order": min(x1["sort_order"], x2["sort_order"]),
                })
        else:
            ver_1 = "/".join(dict.fromkeys(str(x["version"]) for x in es_items_1))
            ver_2 = "/".join(dict.fromkeys(str(x["version"]) for x in es_items_2))
            wires_1 = " | ".join(dict.fromkeys(str(x["wires_lr"]) for x in es_items_1))
            wires_2 = " | ".join(dict.fromkeys(str(x["wires_lr"]) for x in es_items_2))

            qty_by_line = {}
            for x in es_items_1 + es_items_2:
                l_idx = x["line_idx"]
                if l_idx not in qty_by_line:
                    qty_by_line[l_idx] = x["qty"]

            min_ord = min(
                min(x["sort_order"] for x in es_items_1),
                min(x["sort_order"] for x in es_items_2),
            )

            summary_list.append({
                "ep": ES_PAIR_LABEL,
                "version": f"{ver_1}/{ver_2}",
                "total_qty": sum(qty_by_line.values()),
                "wires_lr": f"{wires_1} | {wires_2}",
                "sort_order": min_ord,
            })
    else:
        for _, m_list in es_by_pair.items():
            sub_buckets = {}
            for m in m_list:
                s_key = (m["ep"], m["version"], m["wires_lr"])
                if s_key not in sub_buckets:
                    sub_buckets[s_key] = {
                        "ep": m["ep"],
                        "version": m["version"],
                        "total_qty": 0,
                        "wires_lr": m["wires_lr"],
                        "sort_order": m["sort_order"],
                    }
                sub_buckets[s_key]["total_qty"] += m["qty"]
                sub_buckets[s_key]["sort_order"] = min(sub_buckets[s_key]["sort_order"], m["sort_order"])
            summary_list.extend(sub_buckets.values())

    summary_list.extend(other_buckets.values())
    summary_list.sort(key=lambda x: (x["ep"], x["sort_order"]))
    total_qty = sum(x["total_qty"] for x in summary_list)
    return summary_list, total_qty


def compute_matches(lines, selected_conds, deselected_conds, data, leader_ep_set=None):
    raw_entries = []

    selected_set = set(selected_conds or [])
    deselected_set = set(deselected_conds or [])
    has_ep_filter = bool(selected_set or deselected_set or leader_ep_set)

    order_counter = 0

    for line_idx, line in enumerate(lines):
        qty, raw_ref = extract_ref_and_qty(line)
        search_d = clean_digits(raw_ref)

        if not search_d:
            continue

        matched_cols = [
            rc for rc in data["ref_columns"]
            if rc["digits"].endswith(search_d) or search_d.endswith(rc["digits"])
        ]

        if not matched_cols:
            continue

        matched_col_indices = {mc["col"] for mc in matched_cols}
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
                    raw_entries.append({
                        "line_idx": line_idx,
                        "ref_key": f"{line_idx}_{active['full_ref']}",
                        "input": search_d,
                        "reference": active["full_ref"],
                        "ep": cond_name,
                        "ver": ver_name,
                        "qty": qty,
                        "sort_order": order_counter,
                    })
                    order_counter += 1

        if not found_any_row and not has_ep_filter:
            raw_entries.append({
                "line_idx": line_idx,
                "ref_key": f"{line_idx}_{matched_cols[0]['full_ref']}",
                "input": search_d,
                "reference": matched_cols[0]["full_ref"],
                "ep": "Not in any EP",
                "ver": "-",
                "qty": qty,
                "sort_order": order_counter,
            })
            order_counter += 1

    merged_items = apply_ep_pair_merging(raw_entries, data["wires_map"])

    if leader_ep_set:
        merged_items = [
            m for m in merged_items
            if m["ep"] != "Not in any EP" and ep_label_matches_leader(m["ep"], leader_ep_set)
        ]

    matches_table = [
        {
            "Input": m["input"],
            "Reference": m["reference"],
            "EP": m["ep"],
            "Version": m["version"],
            "Qty": m["qty"],
        }
        for m in merged_items
    ]

    summary_entries, total_qty = build_summary_entries(merged_items)
    return matches_table, summary_entries, total_qty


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
            if rc["digits"].endswith(search_d) or search_d.endswith(rc["digits"])
        ]
        if not matched and search_d not in not_found:
            not_found.append(search_d)
    return not_found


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
            if rc["digits"].endswith(search_d) or search_d.endswith(rc["digits"])
        ]
        if matched:
            chosen = matched[0]
            if chosen not in refs_out:
                refs_out.append(chosen)
    return "\n".join(refs_out) if refs_out else "-"


def render_main_window(mode_name, data, cond_choices):
    state_key = sanitize_filename_part(mode_name) or "Mode"

    st.markdown("### 📝 Write down the reference with quantity :")
    input_text = st.text_area(
        "",
        height=160,
        placeholder="Example :\n0122 126\n0510 21",
        key=f"input_text_{state_key}",
    )

    selected_carousel = None
    selected_shift = None
    selected_date = None
    selected_leader = None
    ep_key = f"filter_ep_{state_key}"
    deselect_ep_key = f"deselect_ep_{state_key}"

    if mode_name == "Prog":
        col_btn, col_filter, col_deselect = st.columns([1.2, 1, 1])
        with col_btn:
            run_clicked = st.button("Press to Continue ", key=f"run_btn_{state_key}")
        with col_filter:
            selected_conds = st.multiselect(
                "Filter EP",
                options=cond_choices,
                placeholder="Select The EPS",
                label_visibility="collapsed",
                key=ep_key,
            )
        with col_deselect:
            deselected_conds = st.multiselect(
                "Deselect EP",
                options=cond_choices,
                placeholder="Deselect The EPS",
                label_visibility="collapsed",
                key=deselect_ep_key,
            )
    else:
        row1_btn, row1_ep, row1_deselect = st.columns([1.2, 1, 1])
        with row1_btn:
            run_clicked = st.button("Press to Continue ", key=f"run_btn_{state_key}")
        with row1_ep:
            selected_conds = st.multiselect(
                "Filter EP",
                options=cond_choices,
                placeholder="Select The EPS",
                label_visibility="collapsed",
                key=ep_key,
            )
        with row1_deselect:
            deselected_conds = st.multiselect(
                "Deselect EP",
                options=cond_choices,
                placeholder="Deselect The EPS",
                label_visibility="collapsed",
                key=deselect_ep_key,
            )

        if mode_name == "Shift Leaders":
            row2_leader, row2_shift, row2_date = st.columns([1.2, 1, 1])
            with row2_leader:
                selected_leader = st.selectbox(
                    "Select Shift Leader",
                    options=["All Shift Leaders"] + SHIFT_LEADER_NAMES,
                    index=0,
                    label_visibility="collapsed",
                    key=f"select_leader_{state_key}",
                )
            with row2_shift:
                selected_shift = st.selectbox(
                    "Select Shift",
                    options=["All Shifts"] + SHIFT_OPTIONS,
                    index=0,
                    label_visibility="collapsed",
                    key=f"select_shift_{state_key}",
                )
            with row2_date:
                selected_date = st.date_input(
                    "Date",
                    value=datetime.now().date(),
                    format="DD/MM/YYYY",
                    label_visibility="collapsed",
                    key=f"select_date_{state_key}",
                )
        else:
            row2_carousel, row2_shift, row2_date = st.columns([1, 1, 1])
            with row2_carousel:
                selected_carousel = st.selectbox(
                    "Select Carousel",
                    options=["All Carousels"] + CAROUSEL_OPTIONS,
                    index=0,
                    label_visibility="collapsed",
                    key=f"select_carousel_{state_key}",
                )
            with row2_shift:
                selected_shift = st.selectbox(
                    "Select Shift",
                    options=["All Shifts"] + SHIFT_OPTIONS,
                    index=0,
                    label_visibility="collapsed",
                    key=f"select_shift_{state_key}",
                )
            with row2_date:
                selected_date = st.date_input(
                    "Date",
                    value=datetime.now().date(),
                    format="DD/MM/YYYY",
                    label_visibility="collapsed",
                    key=f"select_date_{state_key}",
                )

    if not run_clicked or data is None:
        return

    if not input_text.strip():
        st.warning("⚠️ Please enter a reference such as `5117` first.")
        return

    leader_ep_set = None
    if mode_name == "Shift Leaders" and selected_leader and selected_leader != "All Shift Leaders":
        leader_ep_set = {normalize_ep_token(ep) for ep in SHIFT_LEADERS_EPS.get(selected_leader, [])}

    lines = [ln.strip() for ln in input_text.strip().splitlines() if ln.strip()]
    matches_table, summary_entries, total_qty = compute_matches(
        lines, selected_conds, deselected_conds, data, leader_ep_set=leader_ep_set
    )
    unmatched_refs = find_unmatched_refs(lines, data)

    st.markdown("---")

    if unmatched_refs:
        if mode_name in ("Print", "Shift Leaders"):
            st.warning(f"⚠️ Reference(s) not found in database and excluded from Excel: {', '.join(unmatched_refs)}")
        else:
            st.warning(f"⚠️ Reference(s) not found in database: {', '.join(unmatched_refs)}")

    if mode_name == "Prog":
        st.markdown("### 🎯 References Details:")
        display_details = matches_table if matches_table else [{"Input": "-", "Reference": "Null", "EP": "-", "Version": "-", "Qty": 0}]
        st.table(display_details)

        details_xlsx = build_single_table_xlsx("References Details", display_details)
        det_btn_col, _ = st.columns([1.2, 1])
        with det_btn_col:
            st.download_button(
                label="📥 Export Details (.xlsx)",
                data=details_xlsx,
                file_name=f"DG_TR11_{state_key}_References_Details.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"export_details_xlsx_{state_key}",
            )

        st.markdown("### 📊Versions And Quantity ")
        summary_rows = []
        for entry in summary_entries:
            summary_rows.append({
                "EP": entry["ep"],
                "Version": entry["version"],
                "Total Qty": entry["total_qty"],
                "Wires (L/R)": entry["wires_lr"],
            })

        if summary_rows:
            summary_rows.append({
                "EP": "TOTAL",
                "Version": "-",
                "Total Qty": total_qty,
                "Wires (L/R)": "-",
            })
        else:
            summary_rows.append({
                "EP": "Null",
                "Version": "-",
                "Total Qty": 0,
                "Wires (L/R)": "-",
            })

        st.table(summary_rows)

        summary_xlsx = build_single_table_xlsx("Versions And Quantity", summary_rows)
        sum_btn_col, _ = st.columns([1.2, 1])
        with sum_btn_col:
            st.download_button(
                label="📥 Export Versions & Qty (.xlsx)",
                data=summary_xlsx,
                file_name=f"DG_TR11_{state_key}_Versions_And_Quantity.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"export_summary_xlsx_{state_key}",
            )

    else:
        if mode_name == "Shift Leaders" and selected_leader:
            st.markdown(f"### 📊Versions And Quantity — `{selected_leader}`")
        else:
            st.markdown("### 📊Versions And Quantity ")

        summary_rows = []
        for entry in summary_entries:
            summary_rows.append({
                "EP": entry["ep"],
                "Version": entry["version"],
                "Total Qty": entry["total_qty"],
                "Status": "",
                "Delivered": "",
            })

        if summary_rows:
            summary_rows.append({
                "EP": "TOTAL",
                "Version": "-",
                "Total Qty": total_qty,
                "Status": "",
                "Delivered": "",
            })
        else:
            summary_rows.append({
                "EP": "Null",
                "Version": "-",
                "Total Qty": 0,
                "Status": "",
                "Delivered": "",
            })

        st.table(summary_rows)

        now_dt = datetime.now()
        chosen_date_obj = selected_date if selected_date else now_dt.date()
        export_date_str = chosen_date_obj.strftime("%d/%m/%Y")
        released_date_str = now_dt.strftime("%d/%m/%Y")
        released_time_hms = now_dt.strftime("%H:%M:%S")
        released_in_val = f"{released_date_str}\n{released_time_hms}"
        shift_val = selected_shift if selected_shift else "All Shifts"
        ref_val_stacked = extract_entered_refs_stacked(lines, data)

        if mode_name == "Shift Leaders":
            carousel_val = None
            include_carousel = False
            top_banner = [
                (("Shift", shift_val), ("Ref", ref_val_stacked)),
                (("Date", export_date_str), ("Released in", released_in_val)),
            ]
        else:
            carousel_val = selected_carousel if selected_carousel else "All Carousels"
            include_carousel = True
            top_banner = [
                (("Carousel / Shift", f"{carousel_val} / {shift_val}"), ("Ref", ref_val_stacked)),
                (("Date", export_date_str), ("Released in", released_in_val)),
            ]

        leader_val = selected_leader if mode_name == "Shift Leaders" else None
        xlsx_title_banner = (
            f"P1310 PDB DG - {leader_val.upper()}"
            if (mode_name == "Shift Leaders" and leader_val and leader_val != "All Shift Leaders")
            else ("P1310 PDB DG - SHIFT LEADERS" if mode_name == "Shift Leaders" else "P1310 PDB DG")
        )
        xlsx_prefix = (
            "Shift_Leaders_P1310_PDB_DG"
            if mode_name == "Shift Leaders"
            else "P1310_PDB_DG"
        )

        summary_xlsx = build_single_table_xlsx(
            "Versions And Quantity",
            summary_rows,
            top_banner_lines=top_banner,
            title_banner=xlsx_title_banner,
        )
        smart_print_filename = build_print_xlsx_filename(
            carousel_val,
            shift_val,
            ref_val_stacked,
            now_dt,
            prefix=xlsx_prefix,
            leader_val=leader_val,
            include_carousel=include_carousel,
        )
        sum_btn_col, _ = st.columns([1.2, 1])
        with sum_btn_col:
            st.download_button(
                label="📥 Export Versions & Qty (.xlsx)",
                data=summary_xlsx,
                file_name=smart_print_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"export_summary_xlsx_{state_key}",
            )


st.markdown(
    '<div class="brand-logo-container"><div class="brand-logo">LEONI</div><div class="brand-sub">P1310 PDB DG.TR11 </div></div>',
    unsafe_allow_html=True,
)

# Prog, Print, and Shift Leaders buttons side-by-side under the logo on both PC and mobile
m_col1, m_col2, m_col3 = st.columns([1, 1, 1.2], gap="small")
with m_col1:
    if st.button("Prog", key="mode_prog_btn"):
        if st.session_state.active_mode != "Prog":
            st.session_state.active_mode = "Prog"
            st.rerun()
with m_col2:
    if st.button("Print", key="mode_print_btn"):
        if st.session_state.active_mode != "Print":
            st.session_state.active_mode = "Print"
            st.rerun()
with m_col3:
    if st.button("Shift Leaders", key="mode_sl_btn"):
        if st.session_state.active_mode != "Shift Leaders":
            st.session_state.active_mode = "Shift Leaders"
            st.rerun()

st.markdown(
    f'<div class="active-mode-indicator"><span class="active-mode-dot"></span>ACTIVE MODE: {mode_badge_text}</div>',
    unsafe_allow_html=True,
)

st.markdown("---")

data = load_synthese_data(EXCEL_FILE)
if data is None:
    st.error(f"❌ File '{EXCEL_FILE}' was not found in the same folder as `app.py`.")
else:
    cond_choices = data["cond_options"]
    render_main_window(st.session_state.active_mode, data, cond_choices)
