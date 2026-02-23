
import re
import html
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================================
# COMMON PATTERNS
# ==========================================================
case_pat = re.compile(
    r"DAMAGE\s+STABILITY\s+Case-(\d+)\s*\(Compartment\s+([^)]+?)\s+Flooded\)",
    re.IGNORECASE
)
intact_pat = re.compile(r"INTACT\s+TOW\s+CONDITION", re.IGNORECASE)
damage_none_pat = re.compile(r"Damage\s*=\s*NONE!?", re.IGNORECASE)

# ==========================================================
# HELPERS (Excel formatting)
# ==========================================================
def autosize_columns(ws, headers, max_width=45):
    for col_idx, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for row_i in range(2, ws.max_row + 1):
            v = ws.cell(row=row_i, column=col_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, max_width)

def style_header(ws, headers):
    header_fill = PatternFill("solid", fgColor="366092")
    header_font = Font(color="FFFFFF", bold=True)
    center = Alignment(horizontal="center", vertical="center")

    ws.append(headers)
    for j in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=j)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center

def format_all_cells_center_2dp(ws):
    center = Alignment(horizontal="center", vertical="center")
    for row_i in range(2, ws.max_row + 1):
        for col_i in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_i, column=col_i)
            if isinstance(cell.value, (int, float)):
                cell.number_format = "0.00"
            cell.alignment = center

# ==========================================================
# PART A: CASE DATA + Intact stability values
# ==========================================================
# include MEAN as well (MEAN(P/S) treated as MID(P/S))
pair_pat = re.compile(r"\b(AFT|FWD|MID|MEAN)\(([PS])\)\s*([0-9]+(?:\.\d+)?)\b", re.IGNORECASE)

roll_pat  = re.compile(r"\bRoll\s*=\s*([+-]?\d+(?:\.\d+)?)\s*Deg\b", re.IGNORECASE)
pitch_pat = re.compile(r"\bPitch\s*=\s*([+-]?\d+(?:\.\d+)?)\s*Deg\b", re.IGNORECASE)

area_ratio_pat = re.compile(
    r"\bArea\s*Ratio\s*(?:\\?&gt;=|>=)\s*([+-]?\d+(?:\.\d+)?)\s+([+-]?\d+(?:\.\d+)?)(?:\s+Passes)?\b",
    re.IGNORECASE
)

# Extract from PASS lines (GM/Intercept/Range)
gm_pat = re.compile(
    r"^\s*GM\s*(?:>=|<=)\s*[0-9]+(?:\.\d+)?\s*M\s*([+-]?\d+(?:\.\d+)?)\s+Passes\b",
    re.IGNORECASE
)
int1_pat = re.compile(
    r"^\s*1st\s+Intercept\s*(?:>=|<=)\s*[0-9]+(?:\.\d+)?\s*DEG\s*([+-]?\d+(?:\.\d+)?)\s+Passes\b",
    re.IGNORECASE
)
range_pat = re.compile(
    r"^\s*Range\s*(?:>=|<=)\s*[0-9]+(?:\.\d+)?\s*DEG\s*([+-]?\d+(?:\.\d+)?)\s+Passes\b",
    re.IGNORECASE
)

def is_draft_marker(line: str) -> bool:
    normalized = re.sub(r"\s+", "", line).upper()
    return "+++DRAFTMARKREADINGS+++" in normalized

def is_stability_marker(line: str) -> bool:
    normalized = re.sub(r"\s+", "", line).upper()
    return "+++STABILITYSUMMARY+++" in normalized

def get_case_key(case_name: str, damage: str) -> str:
    return f"{case_name}__{damage}"

def ensure_case_record(store, case_name, damage):
    key = get_case_key(case_name, damage)
    if key not in store:
        store[key] = {
            "Case": case_name,
            "Damage": damage,

            "AFT(P)": None, "AFT(S)": None,
            "FWD(P)": None, "FWD(S)": None,
            "MID(P)": None, "MID(S)": None,  # MEAN -> MID

            "Roll (Deg)": None, "Pitch (Deg)": None,
            "AreaRatio": None, "AreaRatioReq": None,

            "GM": None,
            "1stIntercept": None,
            "Range": None,
        }
    return store[key]

def extract_case_data(file_path: str):
    records = {}
    current_case = "Damage=NONE"
    current_damage = "NONE"
    in_draft_section = False
    in_stab_section = False
    drafts = {}

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        for raw_line in f:
            line = html.unescape(raw_line)
            s = line.strip()

            if intact_pat.search(s) or damage_none_pat.search(s):
                current_case = "Damage=NONE"
                current_damage = "NONE"

            m_case = case_pat.search(s)
            if m_case:
                current_case = f"Case-{m_case.group(1)}"
                current_damage = m_case.group(2).strip()

            if is_draft_marker(s):
                in_draft_section = True
                drafts = {}
                continue

            if is_stability_marker(s):
                in_stab_section = True
                continue

            if in_draft_section:
                for m in pair_pat.finditer(s):
                    loc = m.group(1).upper()
                    pos = m.group(2).upper()
                    val = float(m.group(3))

                    # normalize MEAN -> MID
                    if loc == "MEAN":
                        loc = "MID"

                    drafts[f"{loc}({pos})"] = val

                needed = {"AFT(P)", "AFT(S)", "FWD(P)", "FWD(S)", "MID(P)", "MID(S)"}
                if needed.issubset(drafts.keys()):
                    rec = ensure_case_record(records, current_case, current_damage)
                    for k in needed:
                        rec[k] = drafts[k]
                    in_draft_section = False

            if in_stab_section:
                rec = ensure_case_record(records, current_case, current_damage)

                mr = roll_pat.search(s)
                if mr:
                    rec["Roll (Deg)"] = float(mr.group(1))

                mp = pitch_pat.search(s)
                if mp:
                    rec["Pitch (Deg)"] = float(mp.group(1))

                mgm = gm_pat.match(s)
                if mgm:
                    rec["GM"] = float(mgm.group(1))

                mi1 = int1_pat.match(s)
                if mi1:
                    rec["1stIntercept"] = float(mi1.group(1))

                mrng = range_pat.match(s)
                if mrng:
                    rec["Range"] = float(mrng.group(1))

                ma = area_ratio_pat.search(s)
                if ma:
                    rec["AreaRatioReq"] = float(ma.group(1))
                    rec["AreaRatio"] = float(ma.group(2))
                    in_stab_section = False

    def sort_key(rec):
        c = rec["Case"]
        if c == "Damage=NONE":
            return (-1, 0)
        m = re.search(r"Case-(\d+)", c)
        return (0, int(m.group(1)) if m else 999999)

    return sorted(records.values(), key=sort_key)

# ==========================================================
# PART B: LONGITUDINAL STRENGTH SUMMARY
# ==========================================================
long_header_pat = re.compile(
    r"\bBARGE\s+LONGITUDINAL\s+STRENGTH\s*-\s*(.+)\b",
    re.IGNORECASE
)
row_pat_long = re.compile(
    r"^\s*([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s*$"
)

def calc_shear_stress_n_per_mm2(max_shear_signed: float, shear_area_m2: float):
    if shear_area_m2 <= 0:
        return None
    F = max_shear_signed * 9.81 * 1000.0
    return (F / shear_area_m2) * 1e-6

def extract_longitudinal_summary(file_path: str, shear_area_m2: float):
    results = []
    current_section = None
    rows = []

    def finalize(section_name, rows_data):
        if not section_name or not rows_data:
            return

        max_abs_shear = None
        max_shear_signed = None
        max_abs_bstress = None
        max_bstress_signed = None

        for loc, shear, bm, bst, dfl in rows_data:
            if max_abs_shear is None or abs(shear) > max_abs_shear:
                max_abs_shear = abs(shear)
                max_shear_signed = shear
            if max_abs_bstress is None or abs(bst) > max_abs_bstress:
                max_abs_bstress = abs(bst)
                max_bstress_signed = bst

        shear_stress = calc_shear_stress_n_per_mm2(max_shear_signed, shear_area_m2)

        results.append({
            "Section": section_name,
            "ShearArea(m^2)": shear_area_m2,
            "MaxShear(signed)": max_shear_signed,
            "ShearStress(N/mm^2)": shear_stress,
            "MaxBStress(signed)": max_bstress_signed,
        })

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        for raw_line in f:
            line = html.unescape(raw_line)
            s = line.strip()

            mh = long_header_pat.search(s)
            if mh:
                finalize(current_section, rows)
                rows = []
                current_section = mh.group(1).strip()
                continue

            mr = row_pat_long.match(s)
            if mr and current_section:
                rows.append((
                    float(mr.group(1)),
                    float(mr.group(2)),
                    float(mr.group(3)),
                    float(mr.group(4)),
                    float(mr.group(5)),
                ))

        finalize(current_section, rows)

    return results

# ==========================================================
# PART C: TANK CONTENTS (%Full > threshold) - ONLY Damage=NONE
# ==========================================================
def is_buoyancy_weight_marker(line: str) -> bool:
    normalized = re.sub(r"\s+", "", line).upper()
    return "+++BUOYANCYANDWEIGHTFOR" in normalized

def is_contents_marker(line: str) -> bool:
    return "--- Contents ---" in line

tank_row_pat = re.compile(
    r"^\s*([A-Za-z0-9_]+)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s*$"
)

def extract_tanks_over_threshold_damage_none(file_path: str, pct_threshold: float):
    out_rows = []
    current_damage = "NONE"
    in_bw_section = False
    in_contents = False

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        for raw_line in f:
            line = html.unescape(raw_line)
            st = line.strip()

            if intact_pat.search(st) or damage_none_pat.search(st):
                current_damage = "NONE"
            if case_pat.search(st):
                current_damage = "DAMAGED"

            if is_buoyancy_weight_marker(st):
                in_bw_section = True
                in_contents = False
                continue

            if in_bw_section and ("+++" in st and not is_buoyancy_weight_marker(st) and not is_contents_marker(st)):
                in_bw_section = False
                in_contents = False

            if in_bw_section and is_contents_marker(st):
                in_contents = True
                continue

            if in_contents and (st.startswith("=======") or st.startswith("Total") or st.startswith("Buoyancy")):
                in_contents = False
                continue

            if in_contents and current_damage == "NONE":
                m = tank_row_pat.match(st)
                if m:
                    pct = float(m.group(7))
                    if pct > pct_threshold:
                        out_rows.append({
                            "Tank No.": m.group(1),
                            "Filling (%)": pct,
                            "Weight (MT)": float(m.group(2)),
                            "LCG (m)": float(m.group(3)),
                            "TCG (m)": float(m.group(4)),
                            "VCG (m)": float(m.group(5)),
                        })
    return out_rows

# ==========================================================
# PART D: LOAD_GRO (Parts) - ONLY INTACT TOW CONDITION
# ==========================================================
part_header_pat = re.compile(r"^-+\s*Part\s+(.+?)\s*-+", re.IGNORECASE)
load_gro_pat = re.compile(
    r"^\s*LOAD_GRO\s+([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s+"
    r"([+-]?\d+(?:\.\d+)?)\s*$",
    re.IGNORECASE
)

def clean_part_description(part_raw: str) -> str:
    p = part_raw.strip()
    p = re.sub(r"^\d+\s*[_\-]?\s*", "", p)
    return p.strip()

def extract_load_groups_damage_none(file_path: str):
    rows = []
    in_intact = False
    in_bw_section = False
    current_part = None
    item_no = 0

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        for raw_line in f:
            line = html.unescape(raw_line)
            st = line.strip()

            if intact_pat.search(st) or damage_none_pat.search(st):
                in_intact = True
            if case_pat.search(st):
                in_intact = False

            if in_intact and is_buoyancy_weight_marker(st):
                in_bw_section = True
                current_part = None
                continue

            if in_bw_section and ("+++" in st and not is_buoyancy_weight_marker(st)):
                in_bw_section = False
                current_part = None

            if in_bw_section and is_contents_marker(st):
                in_bw_section = False
                current_part = None
                continue

            if in_bw_section:
                mp = part_header_pat.match(st)
                if mp:
                    current_part = clean_part_description(mp.group(1))
                    continue

                ml = load_gro_pat.match(st)
                if ml and current_part:
                    item_no += 1
                    rows.append({
                        "Item No.": item_no,
                        "Description": current_part,
                        "Weight (MT)": float(ml.group(1)),
                        "LCG (m)": float(ml.group(2)),
                        "TCG (m)": float(ml.group(3)),
                        "VCG (m)": float(ml.group(4)),
                    })
    return rows

# ==========================================================
# Extract Total line (Disp/LCG/VCG) from Intact Buoyancy&Weight
# ==========================================================
total_line_pat = re.compile(
    r"^\s*Total\s+([+-]?\d+(?:\.\d+)?)\s+([+-]?\d+(?:\.\d+)?)\s+([+-]?\d+(?:\.\d+)?)\s+([+-]?\d+(?:\.\d+)?)\s*$",
    re.IGNORECASE
)

def extract_intact_total_disp_lcg_vcg(file_path: str):
    in_intact = False
    in_bw = False

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        for raw_line in f:
            line = html.unescape(raw_line)
            s = line.strip()

            if intact_pat.search(s) or damage_none_pat.search(s):
                in_intact = True

            if case_pat.search(s):
                in_intact = False
                in_bw = False

            if in_intact and is_buoyancy_weight_marker(s):
                in_bw = True
                continue

            if in_bw and ("+++" in s and not is_buoyancy_weight_marker(s)):
                in_bw = False

            if in_bw:
                mt = total_line_pat.match(s)
                if mt:
                    disp = float(mt.group(1))
                    lcg  = float(mt.group(2))
                    vcg  = float(mt.group(4))
                    return disp, lcg, vcg

    return None, None, None

# ==========================================================
# SHEET WRITERS
# ==========================================================
def write_load_group_sheet(ws, load_rows):
    headers = ["Item No.", "Description", "Weight (MT)", "LCG (m)", "TCG (m)", "VCG (m)"]
    style_header(ws, headers)

    for r in load_rows:
        ws.append([r.get(h) for h in headers])

    center = Alignment(horizontal="center", vertical="center")
    for row_i in range(2, ws.max_row + 1):
        ws.cell(row=row_i, column=1).number_format = "0"
        ws.cell(row=row_i, column=1).alignment = center
        for col_i in range(2, ws.max_column + 1):
            c = ws.cell(row=row_i, column=col_i)
            if isinstance(c.value, (int, float)):
                c.number_format = "0.00"
            c.alignment = center

    autosize_columns(ws, headers)
    ws.freeze_panes = "A2"

def write_tanks_sheet(ws, tank_rows, threshold):
    headers = ["Tank No.", "Filling (%)", "Weight (MT)", "LCG (m)", "TCG (m)", "VCG (m)"]
    style_header(ws, headers)

    for r in tank_rows:
        ws.append([r.get(h) for h in headers])

    format_all_cells_center_2dp(ws)
    autosize_columns(ws, headers)
    ws.freeze_panes = "A2"

def write_intact_stability_sheet(ws, case_rows):
    header_fill = PatternFill("solid", fgColor="366092")
    header_font = Font(color="FFFFFF", bold=True)
    center = Alignment(horizontal="center", vertical="center")

    intact = None
    for r in case_rows:
        if str(r.get("Damage", "")).upper() == "NONE" or r.get("Case") == "Damage=NONE":
            intact = r
            break

    if not intact:
        ws.append(["No Damage=NONE cases found in file"])
        return

    ws.append(["S. No.", "Particulars", "Actual"])
    for col in range(1, 4):
        c = ws.cell(row=1, column=col)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center

    mini = [
        (1, "Metacentric Height (m)", intact.get("GM")),
        (2, "Static Heel Angle due to Wind (deg.)", intact.get("1stIntercept")),
        (3, "Range of Stability (deg.)", intact.get("Range")),
        (4, "Wind Area Ratio", intact.get("AreaRatio")),
    ]
    for s_no, part, val in mini:
        ws.append([s_no, part, val])

    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=1).number_format = "0"
        if isinstance(ws.cell(row=r, column=3).value, (int, float)):
            ws.cell(row=r, column=3).number_format = "0.00"
        for c in range(1, 4):
            ws.cell(row=r, column=c).alignment = center

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 12
    ws.freeze_panes = "A2"

def write_case_data_sheet(ws, case_rows):
    headers = [
        "Case", "Damage",
        "AFT(P)", "AFT(S)", "FWD(P)", "FWD(S)", "MID(P)", "MID(S)",
        "Roll (Deg)", "Pitch (Deg)",
        "AreaRatio", "AreaRatioReq"
    ]
    style_header(ws, headers)

    for r in case_rows:
        row_vals = []
        for h in headers:
            if h == "Damage" and str(r.get("Damage", "")).upper() == "NONE":
                row_vals.append("")  # hide none
            else:
                row_vals.append(r.get(h))
        ws.append(row_vals)

    format_all_cells_center_2dp(ws)
    autosize_columns(ws, headers)
    ws.freeze_panes = "A2"

def write_longitudinal_sheet(ws, long_rows):
    headers = [
        "Section",
        "ShearArea(m^2)",
        "MaxShear(signed)",
        "ShearStress(N/mm^2)",
        "MaxBStress(signed)"
    ]
    style_header(ws, headers)

    for r in long_rows:
        ws.append([r.get(h) for h in headers])

    format_all_cells_center_2dp(ws)

    highlight_header_fill = PatternFill("solid", fgColor="FFD966")
    highlight_fill = PatternFill("solid", fgColor="FFF2CC")
    highlight_font = Font(bold=True, color="000000")

    last_two = ["ShearStress(N/mm^2)", "MaxBStress(signed)"]
    for h in last_two:
        col_idx = headers.index(h) + 1
        hc = ws.cell(row=1, column=col_idx)
        hc.fill = highlight_header_fill
        hc.font = Font(bold=True, color="000000")
        hc.alignment = Alignment(horizontal="center", vertical="center")

        for row_i in range(2, ws.max_row + 1):
            c = ws.cell(row=row_i, column=col_idx)
            c.fill = highlight_fill
            c.font = highlight_font
            c.alignment = Alignment(horizontal="center", vertical="center")

    autosize_columns(ws, headers)
    ws.freeze_panes = "A2"

# ==========================================================
# Intact Tow Summary writer: row-wise (Particulars | Value)
# ==========================================================
def avg(a, b):
    if a is None or b is None:
        return None
    return (a + b) / 2.0

def write_intact_tow_summary_sheet_rowwise(ws, case_rows, disp, lcg, vcg):
    intact = None
    for r in case_rows:
        if str(r.get("Damage", "")).upper() == "NONE" or r.get("Case") == "Damage=NONE":
            intact = r
            break

    if intact:
        draft_fore = avg(intact.get("FWD(P)"), intact.get("FWD(S)"))
        draft_aft  = avg(intact.get("AFT(P)"), intact.get("AFT(S)"))
        draft_mean = avg(intact.get("MID(P)"), intact.get("MID(S)"))  # MEAN stored as MID
        trim_stern = (draft_aft - draft_fore) if (draft_aft is not None and draft_fore is not None) else None
        trim_deg   = intact.get("Pitch (Deg)")
        heel_deg   = intact.get("Roll (Deg)")
    else:
        draft_fore = draft_aft = draft_mean = trim_stern = trim_deg = heel_deg = None

    rows = [
        ("Draft Fore (m)", draft_fore),
        ("Draft Aft (m)", draft_aft),
        ("Draft Mean (m)", draft_mean),
        ("Trim by stern (m)", trim_stern),
        ("Trim (deg)", trim_deg),
        ("Heel (deg)", heel_deg),
        ("LCG (m)", lcg),
        ("VCG (m)", vcg),
        ("Displacement (MT)", disp),
    ]

    header_fill = PatternFill("solid", fgColor="D9D9D9")
    header_font = Font(bold=True, color="000000")
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    center = Alignment(horizontal="center", vertical="center")

    thin = Side(style="thin", color="000000")
    thick = Side(style="thick", color="000000")

    ws["A1"] = "Particulars"
    ws["B1"] = "Value"
    for cell in ("A1", "B1"):
        ws[cell].fill = header_fill
        ws[cell].font = header_font
        ws[cell].alignment = center

    start_row = 2
    for i, (label, value) in enumerate(rows, start=start_row):
        ws.cell(row=i, column=1, value=label).alignment = left
        vcell = ws.cell(row=i, column=2, value=value)
        vcell.alignment = right
        if label == "Displacement (MT)":
            if isinstance(value, (int, float)):
                vcell.number_format = "0"
        else:
            if isinstance(value, (int, float)):
                vcell.number_format = "0.00"

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 12

    last_row = start_row + len(rows) - 1
    for r in range(1, last_row + 1):
        for c in range(1, 3):
            ws.cell(row=r, column=c).border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c in range(1, 3):
        ws.cell(row=1, column=c).border = Border(
            left=thick if c == 1 else thin,
            right=thick if c == 2 else thin,
            top=thick,
            bottom=thin
        )
    for r in range(2, last_row):
        ws.cell(row=r, column=1).border = Border(left=thick, right=thin, top=thin, bottom=thin)
        ws.cell(row=r, column=2).border = Border(left=thin, right=thick, top=thin, bottom=thin)
    for c in range(1, 3):
        ws.cell(row=last_row, column=c).border = Border(
            left=thick if c == 1 else thin,
            right=thick if c == 2 else thin,
            top=thin,
            bottom=thick
        )

    ws.row_dimensions[1].height = 20
    for r in range(2, last_row + 1):
        ws.row_dimensions[r].height = 18

# ==========================================================
# Public function Flask calls
# ==========================================================
def generate_excel(input_txt_path: str,
                   out_xlsx_path: str,
                   shear_area: float = 0.337,
                   pct_threshold: float = 2.00):

    case_rows = extract_case_data(input_txt_path)
    long_rows = extract_longitudinal_summary(input_txt_path, shear_area)
    tank_rows = extract_tanks_over_threshold_damage_none(input_txt_path, pct_threshold)
    load_rows = extract_load_groups_damage_none(input_txt_path)
    disp, lcg, vcg = extract_intact_total_disp_lcg_vcg(input_txt_path)

    wb = Workbook()
    wb.remove(wb.active)

    # Tab order + names
    ws1 = wb.create_sheet("Cargo Details", index=0)
    write_load_group_sheet(ws1, load_rows)

    ws2 = wb.create_sheet("Towing Ballast", index=1)
    write_tanks_sheet(ws2, tank_rows, pct_threshold)

    ws3 = wb.create_sheet("Intact Tow Summary", index=2)
    write_intact_tow_summary_sheet_rowwise(ws3, case_rows, disp, lcg, vcg)

    ws4 = wb.create_sheet("Intact stability", index=3)
    write_intact_stability_sheet(ws4, case_rows)

    ws5 = wb.create_sheet("Damage stability", index=4)
    write_case_data_sheet(ws5, case_rows)

    ws6 = wb.create_sheet("longitudinal strength", index=5)
    write_longitudinal_sheet(ws6, long_rows)

    wb.save(out_xlsx_path)
    return out_xlsx_path
