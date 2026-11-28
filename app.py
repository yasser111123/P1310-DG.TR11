from datetime import datetime
import io
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="P1310 PDB DG.TR11", page_icon="🇱", layout="centered")

if "light_mode" not in st.session_state:
    st.session_state.light_mode = False

if "active_mode" not in st.session_state:
    st.session_state.active_mode = "Prog"

# Sync mode via query param mnin kayt-glisser / kayt-clika l-slider
qp_mode = st.query_params.get("mode")
if qp_mode in ("Prog", "Print") and st.session_state.active_mode != qp_mode:
    st.session_state.active_mode = qp_mode

# Top bar sghira fiha Moon / Sun toggle button 3la limn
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
    slider_track_bg = "#2563eb"
    slider_thumb_bg = "#ffffff"
    slider_active_txt = "#1d4ed8"
    slider_inactive_txt = "#ffffff"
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
    slider_track_bg = "#2563eb"
    slider_thumb_bg = "#0b0f19"
    slider_active_txt = "#60a5fa"
    slider_inactive_txt = "#ffffff"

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

    div[data-baseweb="select"] > div {{
        background-color: {select_bg} !important;
        color: {select_text} !important;
        border: 1px solid {select_border} !important;
        border-radius: 8px !important;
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
        transition: all 0.2s ease !important;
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

    .brand-logo-container {{
        text-align: center;
        margin-bottom: 6px;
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
            for label_txt, val_txt in pairs:
                c_lbl = ws.cell(current_row, col_cursor, label_txt)
                c_lbl.fill = banner_label_fill
                c_lbl.font = banner_label_font
                c_lbl.alignment = Alignment(horizontal="center", vertical="center")
                c_lbl.border = cell_border

                c_val = ws.cell(current_row, col_cursor + 1, val_txt)
                c_val.fill = banner_val_fill
                c_val.font = banner_val_font
                c_val.alignment = Alignment(horizontal="center", vertical="center")
                c_val.border = cell_border

                col_cursor += 2

            ws.row_dimensions[current_row].height = 20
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
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = cell_border
        ws.row_dimensions[header_row_idx].height = 24
        current_row += 1

        for row_dict in rows_data:
            vals = [row_dict.get(h, "") for h in headers]
            is_total = str(vals[0]).strip().upper() == "TOTAL"
            ws.row_dimensions[current_row].height = 20

            for c_idx, val in enumerate(vals, start=1):
                c_cell = ws.cell(current_row, c_idx, val)
                c_cell.font = total_font if is_total else body_font
                if is_total:
                    c_cell.fill = total_fill
                c_cell.alignment = Alignment(horizontal="center", vertical="center")
                c_cell.border = cell_border
            current_row += 1

        for col_cells in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col_cells[0].column)
            max_len = max(len(str(cell.value or "")) for cell in col_cells)
            ws.column_dimensions[col_letter].width = max(max_len + 6, 15)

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


def compute_matches(lines, selected_conds, data):
    matches_table = []
    cond_ver_qty = {}
    total_qty = 0

    for line in lines:
        qty, raw_ref = extract_ref_and_qty(line)
        search_d = clean_digits(raw_ref)

        if not search_d:
            if not selected_conds:
                matches_table.append({
                    "Input": line,
                    "Reference": "❌ Ghalt",
                    "EP": "-",
                    "Version": "-",
                    "Qty": qty,
                })
            continue

        matched_cols = [
            rc for rc in data["ref_columns"]
            if rc["digits"].endswith(search_d) or search_d.endswith(rc["digits"])
        ]

        if not matched_cols:
            if not selected_conds:
                matches_table.append({
                    "Input": search_d,
                    "Reference": f"❌ {search_d} ma kaynch",
                    "EP": "-",
                    "Version": "-",
                    "Qty": qty,
                })
            continue

        matched_col_indices = {mc["col"] for mc in matched_cols}
        found_any_row = False

        for row in data["rows"]:
            cond_name = row["cond"]
            if selected_conds and cond_name not in selected_conds:
                continue

            for active in row["active_refs"]:
                if active["col"] in matched_col_indices:
                    found_any_row = True
                    ver_name = row["version"]
                    key = (cond_name, ver_name)
                    cond_ver_qty[key] = cond_ver_qty.get(key, 0) + qty
                    total_qty += qty
                    matches_table.append({
                        "Input": search_d,
                        "Reference": active["full_ref"],
                        "EP": cond_name,
                        "Version": ver_name,
                        "Qty": qty,
                    })

        if not found_any_row and not selected_conds:
            matches_table.append({
                "Input": search_d,
                "Reference": matched_cols[0]["full_ref"],
                "EP": "Makayn f hta EP",
                "Version": "-",
                "Qty": qty,
            })

    return matches_table, cond_ver_qty, total_qty


def extract_entered_refs_display(lines, data):
    refs_out = []
    for line in lines:
        _, raw_ref = extract_ref_and_qty(line)
        search_d = clean_digits(raw_ref)
        if not search_d:
            continue
        matched = [rc["full_ref"] for rc in data["ref_columns"] if rc["digits"].endswith(search_d) or search_d.endswith(rc["digits"])]
        chosen = matched[0] if matched else search_d
        if chosen not in refs_out:
            refs_out.append(chosen)
    return " / ".join(refs_out) if refs_out else "-"


def render_sliding_mode_switch(current_mode):
    is_print = current_mode == "Print"
    thumb_left = "50%" if is_print else "4px"
    prog_color = slider_inactive_txt if is_print else slider_active_txt
    print_color = slider_active_txt if is_print else slider_inactive_txt

    html_code = f"""
    <div style="display:flex; justify-content:center; align-items:center; width:100%; height:56px; user-select:none;">
      <div id="pillTrack" style="
        position:relative;
        display:flex;
        align-items:center;
        width:260px;
        height:44px;
        background:{slider_track_bg};
        border-radius:999px;
        padding:4px;
        box-sizing:border-box;
        cursor:grab;
        box-shadow:0 4px 14px rgba(37,99,235,0.28);
      ">
        <div id="pillThumb" style="
          position:absolute;
          top:4px;
          left:{thumb_left};
          width:calc(50% - 4px);
          height:calc(100% - 8px);
          background:{slider_thumb_bg};
          border-radius:999px;
          transition:left 0.24s cubic-bezier(0.22, 1, 0.36, 1);
          box-shadow:0 2px 6px rgba(0,0,0,0.2);
          pointer-events:none;
        "></div>

        <div id="optProg" style="
          position:relative;
          z-index:2;
          flex:1;
          text-align:center;
          font-family:'Segoe UI', sans-serif;
          font-size:15px;
          font-weight:800;
          color:{prog_color};
          transition:color 0.2s ease;
        ">Prog</div>

        <div id="optPrint" style="
          position:relative;
          z-index:2;
          flex:1;
          text-align:center;
          font-family:'Segoe UI', sans-serif;
          font-size:15px;
          font-weight:800;
          color:{print_color};
          transition:color 0.2s ease;
        ">Print</div>
      </div>
    </div>

    <script>
      (function() {{
        const track = document.getElementById("pillTrack");
        const thumb = document.getElementById("pillThumb");
        const optProg = document.getElementById("optProg");
        const optPrint = document.getElementById("optPrint");
        let current = "{current_mode}";
        let dragging = false;
        let startX = 0;

        function applyVisual(modeVal) {{
          const toPrint = modeVal === "Print";
          thumb.style.left = toPrint ? "calc(50%)" : "4px";
          optProg.style.color = toPrint ? "{slider_inactive_txt}" : "{slider_active_txt}";
          optPrint.style.color = toPrint ? "{slider_active_txt}" : "{slider_inactive_txt}";
        }}

        function selectMode(nextMode) {{
          applyVisual(nextMode);
          if (nextMode === current) return;
          current = nextMode;
          try {{
            const parentWin = window.parent;
            const url = new URL(parentWin.location.href);
            url.searchParams.set("mode", nextMode);
            parentWin.history.replaceState({{}}, "", url.toString());
            parentWin.location.href = url.toString();
          }} catch (e) {{}}
        }}

        optProg.addEventListener("click", (ev) => {{
          ev.stopPropagation();
          selectMode("Prog");
        }});

        optPrint.addEventListener("click", (ev) => {{
          ev.stopPropagation();
          selectMode("Print");
        }});

        track.addEventListener("pointerdown", (ev) => {{
          dragging = true;
          startX = ev.clientX;
          thumb.style.transition = "none";
          track.setPointerCapture(ev.pointerId);
        }});

        track.addEventListener("pointermove", (ev) => {{
          if (!dragging) return;
          const dx = ev.clientX - startX;
          const maxShift = (track.clientWidth - 8) / 2;
          let basePx = current === "Print" ? maxShift : 0;
          let nextPx = Math.max(0, Math.min(maxShift, basePx + dx));
          thumb.style.left = (4 + nextPx) + "px";
        }});

        track.addEventListener("pointerup", (ev) => {{
          if (!dragging) return;
          dragging = false;
          thumb.style.transition = "left 0.24s cubic-bezier(0.22, 1, 0.36, 1)";
          const dx = ev.clientX - startX;
          if (Math.abs(dx) > 18) {{
            selectMode(dx > 0 ? "Print" : "Prog");
          }} else {{
            const rect = track.getBoundingClientRect();
            const relX = ev.clientX - rect.left;
            selectMode(relX > rect.width / 2 ? "Print" : "Prog");
          }}
        }});
      }})();
    </script>
    """
    components.html(html_code, height=62)


def render_main_window(mode_name, data, cond_choices):
    st.markdown("### 📝 Write down the reference with quantity :")
    input_text = st.text_area(
        "",
        height=160,
        placeholder="Example :\n0122 126\n0510 21",
        key=f"input_text_{mode_name}",
    )

    selected_carousel = None
    selected_shift = None

    if mode_name == "Prog":
        col_btn, col_filter = st.columns([1.2, 1])
        with col_btn:
            run_clicked = st.button("Press to Continue ", key=f"run_btn_{mode_name}")
        with col_filter:
            selected_conds = st.multiselect(
                "Filter EP",
                options=cond_choices,
                placeholder="Select The EPS",
                label_visibility="collapsed",
                key=f"filter_ep_{mode_name}",
            )
    else:
        row1_btn, row1_ep = st.columns([1.2, 1])
        with row1_btn:
            run_clicked = st.button("Press to Continue ", key=f"run_btn_{mode_name}")
        with row1_ep:
            selected_conds = st.multiselect(
                "Filter EP",
                options=cond_choices,
                placeholder="Select The EPS",
                label_visibility="collapsed",
                key=f"filter_ep_{mode_name}",
            )

        row2_carousel, row2_shift = st.columns([1, 1])
        with row2_carousel:
            selected_carousel = st.selectbox(
                "Select Carousel",
                options=["All Carousels"] + CAROUSEL_OPTIONS,
                index=0,
                label_visibility="collapsed",
                key=f"select_carousel_{mode_name}",
            )
        with row2_shift:
            selected_shift = st.selectbox(
                "Select Shift",
                options=["All Shifts"] + SHIFT_OPTIONS,
                index=0,
                label_visibility="collapsed",
                key=f"select_shift_{mode_name}",
            )

    if not run_clicked or data is None:
        return

    if not input_text.strip():
        st.warning("⚠️ Kteb chi reference bhal `5117` ba3da.")
        return

    lines = [ln.strip() for ln in input_text.strip().splitlines() if ln.strip()]
    matches_table, cond_ver_qty, total_qty = compute_matches(lines, selected_conds, data)

    st.markdown("---")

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
                file_name=f"DG_TR11_{mode_name}_References_Details.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"export_details_xlsx_{mode_name}",
            )

        st.markdown("### 📊Versions And Quantity ")
        summary_rows = []
        for (cond_name, ver_name), q_sum in sorted(
            cond_ver_qty.items(),
            key=lambda item: (item[0][0], int(item[0][1]) if item[0][1].isdigit() else 9999)
        ):
            wires_lr = data["wires_map"].get((cond_name, ver_name), "-")
            summary_rows.append({
                "EP": cond_name,
                "Version": ver_name,
                "Total Qty": q_sum,
                "Wires (L/R)": wires_lr,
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
                file_name=f"DG_TR11_{mode_name}_Versions_And_Quantity.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"export_summary_xlsx_{mode_name}",
            )

    else:
        st.markdown("### 📊Versions And Quantity ")
        summary_rows = []
        for (cond_name, ver_name), q_sum in sorted(
            cond_ver_qty.items(),
            key=lambda item: (item[0][0], int(item[0][1]) if item[0][1].isdigit() else 9999)
        ):
            summary_rows.append({
                "EP": cond_name,
                "Version": ver_name,
                "Total Qty": q_sum,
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
        export_date_str = now_dt.strftime("%d/%m/%Y")
        export_time_hms = now_dt.strftime("%H:%M:%S")
        carousel_val = selected_carousel if selected_carousel else "All Carousels"
        shift_val = selected_shift if selected_shift else "All Shifts"
        ref_val = extract_entered_refs_display(lines, data)

        top_banner = [
            (("Carousel / Shift", f"{carousel_val} / {shift_val}"), ("Ref", ref_val)),
            (("Date", export_date_str), ("Time", export_time_hms)),
        ]

        summary_xlsx = build_single_table_xlsx(
            "Versions And Quantity",
            summary_rows,
            top_banner_lines=top_banner,
            title_banner="P1310 PDB DG",
        )
        sum_btn_col, _ = st.columns([1.2, 1])
        with sum_btn_col:
            st.download_button(
                label="📥 Export Versions & Qty (.xlsx)",
                data=summary_xlsx,
                file_name=f"DG_TR11_{mode_name}_Versions_And_Quantity.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"export_summary_xlsx_{mode_name}",
            )


st.markdown(
    '<div class="brand-logo-container"><div class="brand-logo">LEONI</div><div class="brand-sub">P1310 PDB DG.TR11 </div></div>',
    unsafe_allow_html=True,
)

# Sliding pill switch direct taht l-logo (Prog <-> Print)
render_sliding_mode_switch(st.session_state.active_mode)

st.markdown("---")

data = load_synthese_data(EXCEL_FILE)
if data is None:
    st.error(f"❌ L-fichier '{EXCEL_FILE}' ma l9inahch f nfs l-dossier dyal `app.py`.")
else:
    cond_choices = data["cond_options"]
    render_main_window(st.session_state.active_mode, data, cond_choices)
