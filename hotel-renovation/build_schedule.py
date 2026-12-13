from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
import sys

OUT = sys.argv[1]
FONT = "Arial"
wb = Workbook()

# ---------- styles ----------
def f(bold=False, size=9, color="000000", italic=False):
    return Font(name=FONT, bold=bold, size=size, color=color, italic=italic)

def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)

thin = Side(style="thin", color="808080")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

NAVY = "1F3864"
GROUP_COLORS = {
    "ROOM IDENTIFICATION": "D9D9D9",
    "DIMENSIONS & QUANTITIES": "DDEBF7",
    "FLOOR FINISH": "E2EFDA",
    "SKIRTING": "EDEDED",
    "WALL FINISH": "FFF2CC",
    "CEILING FINISH": "FCE4D6",
    "COORDINATION & APPROVAL": "E4DFEC",
}
CALC_FILL = fill("F2F2F2")
EX_FONT = f(color="0000FF")          # example data (blue)
CALC_FONT = f()                      # formulas (black)
AREA_FMT = '#,##0.00;-#,##0.00;""'

SCH = "Room Finish Schedule"
SPEC = "Finish Spec Library"
LST = "Lists"
Q_SCH = f"'{SCH}'"
Q_SPEC = f"'{SPEC}'"

FIRST, LAST = 7, 206      # data rows on schedule

# =====================================================================
# LISTS
# =====================================================================
lst = wb.active
lst.title = LST
lists = {
    "Level": ["Basement", "Ground Floor", "Mezzanine", "First Floor", "Second Floor",
              "Third Floor", "Fourth Floor", "Typical Floor", "Roof", "External"],
    "Room Type": ["Public / Front of House", "Guest Room", "Guest Bathroom", "Circulation",
                  "Wet Area - Public", "BOH - Kitchen / F&B", "BOH - Store", "BOH - Staff",
                  "Plant / MEP", "Stair / Lift Core", "External"],
    "Condition": ["Good", "Fair", "Poor", "Damaged / Unsafe", "N/A - None Existing"],
    "Action": ["Retain as is", "Clean & make good", "Repair & refinish", "Overlay",
               "Remove & replace", "New (no existing)"],
    "Sample Status": ["Not started", "Submitted", "Approved", "Approved as noted",
                      "Rejected - resubmit"],
}
for ci, (k, vals) in enumerate(lists.items(), start=1):
    c = lst.cell(row=1, column=ci, value=k)
    c.font = f(True, 10, "FFFFFF"); c.fill = fill(NAVY); c.border = BORDER
    for ri, v in enumerate(vals, start=2):
        cc = lst.cell(row=ri, column=ci, value=v); cc.font = f(); cc.border = BORDER
    lst.column_dimensions[L(ci)].width = 26
lst.cell(row=14, column=1, value="Edit these lists to suit the project; drop-downs on the schedule read from here.").font = f(italic=True)
list_ref = {k: f"{LST}!${L(i)}$2:${L(i)}${len(v)+1}" for i, (k, v) in enumerate(lists.items(), start=1)}

# =====================================================================
# SPEC LIBRARY
# =====================================================================
spec = wb.create_sheet(SPEC)
spec_cols = [("Code", 9), ("Element", 10), ("Material Type", 18), ("Description (as shown on schedule)", 38),
             ("Size / Thickness", 16), ("Colour / Finish / Texture", 18),
             ("Performance Requirement", 26), ("Substrate Prep / Installation Notes", 34),
             ("Typical Location", 22), ("Unit", 7), ("Wastage %", 9),
             ("Manufacturer / Supplier", 18), ("Product Ref / Sample No.", 16),
             ("Approval Status", 14), ("Remarks", 22)]

spec.merge_cells("A1:O1")
spec["A1"] = "FINISH SPECIFICATION LIBRARY  -  material codes used in the Room Finish Schedule"
spec["A1"].font = f(True, 13, "FFFFFF"); spec["A1"].fill = fill(NAVY)
spec.merge_cells("A2:O2")
spec["A2"] = ("Codes below are a PROPOSED starting set typical for a budget (1-star) hotel refurbishment. "
              "Confirm / amend every line, add manufacturer & product once samples are approved. "
              "Spare codes can be defined and will appear in the schedule drop-downs automatically.")
spec["A2"].font = f(italic=True, color="C00000"); spec["A2"].alignment = WRAP
spec.row_dimensions[2].height = 26
for ci, (h, w) in enumerate(spec_cols, start=1):
    c = spec.cell(row=4, column=ci, value=h)
    c.font = f(True, 9, "FFFFFF"); c.fill = fill("2F5597"); c.alignment = CENTER; c.border = BORDER
    spec.column_dimensions[L(ci)].width = w
spec.row_dimensions[4].height = 30

S = "TBC"
floor = [
    ("FL-01", "Floor", "Porcelain tile", "Glazed porcelain floor tile, matt, rectified edge, on cement-sand bed / adhesive", "600x600x10 mm", "Light grey stone-look, matt", "Slip R10; PEI IV; water absorption <0.5%", "Remove existing finish, check & level screed (SR2), 3 mm joints, epoxy-grade grout in lobby", "Lobby, reception, restaurant, corridors (GF)", "m2", 0.07),
    ("FL-02", "Floor", "Anti-slip porcelain tile", "Anti-slip porcelain floor tile, laid to falls to drain", "300x300x9 mm", "Mid grey, structured", "Slip R11 / wet barefoot B; acid-resistant grout", "Liquid waterproof membrane with 150 mm upstand & corner tape, flood test 24 h before tiling", "Guest bathrooms, public & staff WCs", "m2", 0.10),
    ("FL-03", "Floor", "Luxury vinyl tile (LVT)", "LVT plank, commercial grade, glue-down or click on underlay", "1220x180x5 mm, 0.55 mm wear layer", "Light oak wood-look", "Use class 33/42; fire Bfl-s1; acoustic underlay if click", "Remove carpet & gripper, latex self-levelling compound, moisture test <75% RH", "Guest rooms", "m2", 0.08),
    ("FL-04", "Floor", "Polyurethane cement screed", "Seamless PU-cement heavy-duty floor, anti-slip aggregate", "6-9 mm", "Red / grey, textured", "Slip R11-R12; hygienic, steam-clean resistant, chemical resistant", "Shot-blast substrate, falls to channel drain, integral coved skirting (SK-03)", "Kitchen, dishwash, garbage room", "m2", 0.05),
    ("FL-05", "Floor", "Epoxy floor coating", "Two-coat epoxy floor paint on sealed screed", "2 coats, 300 microns", "Grey RAL 7035, satin", "Abrasion resistant; dust-free", "Grind, fill cracks, primer, 2 coats", "Stores, plant rooms, BOH corridors", "m2", 0.05),
    ("FL-06", "Floor", "Porcelain stair tread & riser", "Porcelain step tread with anti-slip nosing + matching riser", "Tread 330 mm / riser 150 mm", "To match FL-01", "Slip R11 nosing, contrasting nosing strip (visibility)", "Measure treads & risers in lin m; landings in m2 under FL-01", "Stairs", "m2", 0.10),
    ("FL-07", "Floor", "Entrance matting", "Recessed aluminium/textile entrance mat in matwell", "Approx 2.0x1.5 m", "Charcoal", "Heavy traffic", "Form matwell flush with finished floor", "Main entrance", "m2", 0.00),
]
skirt = [
    ("SK-01", "Skirting", "Porcelain skirting", "Porcelain skirting cut from FL-01, flush or 10 mm proud", "100 mm high", "To match FL-01", "-", "Bed in adhesive, silicone at floor joint", "Lobby, restaurant, corridors", "lin m", 0.10),
    ("SK-02", "Skirting", "Vinyl / PVC skirting", "Rigid PVC skirting with cable channel", "70 mm high", "White / match LVT", "Impact resistant", "Adhesive fix, mitred corners", "Guest rooms", "lin m", 0.08),
    ("SK-03", "Skirting", "Coved skirting (PU)", "Integral coved skirting to PU screed", "150 mm high, 50 mm radius", "Match FL-04", "Hygienic, no joints", "Formed with FL-04", "Kitchen", "lin m", 0.05),
    ("SK-04", "Skirting", "Painted timber skirting", "MDF skirting, gloss painted", "100x18 mm", "White gloss", "-", "Fixed with adhesive & pins", "Option - offices", "lin m", 0.10),
]
wall = [
    ("WL-01", "Wall", "Emulsion paint - matt", "1 mist + 2 coats vinyl matt emulsion on skim plaster", "-", "Off-white (colour TBC)", "Low VOC; washable class 2", "Remove loose paint, fill cracks with mesh tape, skim where needed, sand", "Guest rooms, restaurant", "m2", 0.05),
    ("WL-02", "Wall", "Emulsion paint - washable", "2 coats scrubbable eggshell/silk emulsion", "-", "Warm grey (colour TBC)", "Scrub class 1; stain resistant", "As WL-01", "Corridors, lobby, staircases", "m2", 0.05),
    ("WL-03", "Wall", "Ceramic wall tile", "Glazed ceramic wall tile, full height to ceiling", "300x600x8 mm", "White gloss / satin", "Water absorption <10%; mould-resistant grout", "Remove old tiles, render & tanking in shower zone up to 2.1 m", "Guest bathrooms, WCs", "m2", 0.10),
    ("WL-04", "Wall", "Ceramic wall tile - kitchen", "Glazed ceramic wall tile, full height, epoxy grout", "200x200 / 300x600 mm", "White gloss", "Hygienic, steam-clean resistant", "Stainless corner guards at external corners", "Kitchen", "m2", 0.10),
    ("WL-05", "Wall", "Epoxy wall paint", "2 coats water-based epoxy wall paint", "-", "White, satin", "Washable, hygienic", "Primer + 2 coats", "Stores, BOH, staff areas", "m2", 0.05),
    ("WL-06", "Wall", "Vinyl wallcovering - feature", "Type II commercial vinyl wallcovering", "Roll width 520 / 1370 mm", "Pattern TBC", "Fire class B-s1,d0; washable", "Lining paper or primer; check moisture", "Headboard wall, reception back wall", "m2", 0.15),
    ("WL-07", "Wall", "Wall protection", "PVC impact wall protection / corner guards", "Rail 200 mm / corner 1.2 m high", "To match WL-02", "Impact resistant", "Mechanically fixed", "Corridors, service routes", "lin m", 0.05),
]
ceil = [
    ("CL-01", "Ceiling", "Gypsum board ceiling", "12.5 mm gypsum board on galvanised MF suspension, taped, jointed & painted 2 coats matt emulsion", "12.5 mm", "White matt", "Fire class A2-s1,d0", "Allow access panels 600x600 at AC / valves", "Guest rooms, lobby, restaurant", "m2", 0.05),
    ("CL-02", "Ceiling", "Moisture-resistant gypsum ceiling", "12.5 mm MR gypsum board, anti-fungal paint 2 coats", "12.5 mm", "White matt", "Moisture & mould resistant", "Access panel for exhaust fan / plumbing", "Guest bathrooms, WCs", "m2", 0.05),
    ("CL-03", "Ceiling", "Mineral fibre lay-in tile", "Mineral fibre ceiling tile on exposed T-grid", "600x600x15 mm, 24 mm grid", "White, fine fissured", "Fire class A2; RH 90%; acoustic NRC 0.55", "Full access for corridor services", "Corridors, offices, BOH", "m2", 0.05),
    ("CL-04", "Ceiling", "Existing soffit - make good & paint", "Existing concrete soffit, repair spalls, 2 coats emulsion", "-", "White matt", "-", "Treat exposed rebar, repair mortar", "Stores, plant, stairs", "m2", 0.03),
    ("CL-05", "Ceiling", "Metal clip-in ceiling", "Aluminium clip-in / PVC hygienic ceiling panels", "600x600 mm", "White, powder-coated", "Hygienic, washable, moisture resistant", "Coordinate with kitchen hood & fire suppression", "Kitchen", "m2", 0.05),
    ("CL-06", "Ceiling", "Bulkhead / cove", "Gypsum bulkhead or cove for concealed lighting", "Size per drawing", "White matt", "-", "Measure in lin m with girth noted", "Lobby, corridor, guest room entry", "lin m", 0.05),
]
blocks = [("FLOOR", floor, "FL", 12), ("SKIRTING", skirt, "SK", 6), ("WALL", wall, "WL", 12), ("CEILING", ceil, "CL", 10)]
row = 5
code_ranges = {}
for name, items, pfx, n in blocks:
    spec.merge_cells(start_row=row, start_column=1, end_row=row, end_column=15)
    c = spec.cell(row=row, column=1, value=f"{name} FINISHES")
    c.font = f(True, 10); c.fill = fill({"FLOOR": "E2EFDA", "SKIRTING": "EDEDED", "WALL": "FFF2CC", "CEILING": "FCE4D6"}[name])
    row += 1
    start = row
    for i in range(n):
        if i < len(items):
            vals = list(items[i]) + [S, "", "Proposed", ""]
        else:
            vals = [f"{pfx}-{i+1:02d}", name.title(), "", "Spare - define", "", "", "", "", "",
                    "m2" if pfx != "SK" else "lin m", 0.05, "", "", "", ""]
        for ci, v in enumerate(vals, start=1):
            c = spec.cell(row=row, column=ci, value=v)
            c.font = f(bold=(ci == 1)); c.border = BORDER; c.alignment = WRAP
            if ci == 11:
                c.number_format = "0%"; c.font = f(color="0000FF")
        row += 1
    code_ranges[pfx] = (start, row - 1)
    row += 1
spec.freeze_panes = "B5"
spec.page_setup.orientation = "landscape"; spec.page_setup.paperSize = spec.PAPERSIZE_A3
spec.page_setup.fitToWidth = 1; spec.page_setup.fitToHeight = 0
spec.sheet_properties.pageSetUpPr.fitToPage = True
spec.print_title_rows = "4:4"
SPEC_LAST = row

def code_list(pfx):
    a, b = code_ranges[pfx]
    return f"{Q_SPEC}!$A${a}:$A${b}"

# =====================================================================
# ROOM FINISH SCHEDULE
# =====================================================================
ws = wb.create_sheet(SCH, 0)
# (key, header, group, width, kind)  kind: in / calc / lookup
cols = [
    ("item", "Item", "ROOM IDENTIFICATION", 5, "calc"),
    ("level", "Level", "ROOM IDENTIFICATION", 12, "in"),
    ("zone", "Zone / Wing", "ROOM IDENTIFICATION", 9, "in"),
    ("rno", "Room No.", "ROOM IDENTIFICATION", 10, "in"),
    ("rname", "Room Name", "ROOM IDENTIFICATION", 20, "in"),
    ("rtype", "Room Type", "ROOM IDENTIFICATION", 15, "in"),
    ("qty", "No. of Identical Rooms", "DIMENSIONS & QUANTITIES", 8, "in"),
    ("len", "Length (m)", "DIMENSIONS & QUANTITIES", 7, "in"),
    ("wid", "Width (m)", "DIMENSIONS & QUANTITIES", 7, "in"),
    ("ht", "Existing Clear Height (m)", "DIMENSIONS & QUANTITIES", 8, "in"),
    ("area", "Floor Area per Room (m2)", "DIMENSIONS & QUANTITIES", 9, "calc"),
    ("perim", "Perimeter (m)", "DIMENSIONS & QUANTITIES", 8, "calc"),
    ("gwall", "Gross Wall Area (m2)", "DIMENSIONS & QUANTITIES", 9, "calc"),
    ("open", "Openings Deduction - doors/windows (m2)", "DIMENSIONS & QUANTITIES", 10, "in"),
    ("door", "Door Widths for Skirting (m)", "DIMENSIONS & QUANTITIES", 9, "in"),
    ("f_ex", "Existing Floor Finish", "FLOOR FINISH", 16, "in"),
    ("f_cond", "Condition", "FLOOR FINISH", 10, "in"),
    ("f_act", "Action", "FLOOR FINISH", 13, "in"),
    ("f_code", "NEW Floor Code", "FLOOR FINISH", 8, "in"),
    ("f_desc", "New Floor Description (auto)", "FLOOR FINISH", 28, "lookup"),
    ("f_rem", "Floor Remarks (levels, screed, waterproofing)", "FLOOR FINISH", 22, "in"),
    ("s_code", "Skirting Code", "SKIRTING", 8, "in"),
    ("s_desc", "Skirting Description (auto)", "SKIRTING", 20, "lookup"),
    ("s_len", "Skirting Length per Room (m)", "SKIRTING", 9, "calc"),
    ("w_ex", "Existing Wall Finish", "WALL FINISH", 16, "in"),
    ("w_cond", "Condition", "WALL FINISH", 10, "in"),
    ("w_act", "Action", "WALL FINISH", 13, "in"),
    ("w1_code", "NEW Wall Finish 1 Code (main)", "WALL FINISH", 8, "in"),
    ("w1_desc", "Wall Finish 1 Description (auto)", "WALL FINISH", 26, "lookup"),
    ("w2_code", "Wall Finish 2 Code (feature / wet zone)", "WALL FINISH", 9, "in"),
    ("w2_desc", "Wall Finish 2 Description (auto)", "WALL FINISH", 22, "lookup"),
    ("w2_area", "Wall Finish 2 Area per Room (m2)", "WALL FINISH", 9, "in"),
    ("w1_area", "Wall Finish 1 Net Area per Room (m2)", "WALL FINISH", 9, "calc"),
    ("w_rem", "Wall Remarks (cracks, damp, tile height)", "WALL FINISH", 22, "in"),
    ("c_ex", "Existing Ceiling", "CEILING FINISH", 16, "in"),
    ("c_cond", "Condition", "CEILING FINISH", 10, "in"),
    ("c_act", "Action", "CEILING FINISH", 13, "in"),
    ("c_code", "NEW Ceiling Code", "CEILING FINISH", 8, "in"),
    ("c_desc", "New Ceiling Description (auto)", "CEILING FINISH", 28, "lookup"),
    ("c_ht", "New Ceiling Height AFFL (m)", "CEILING FINISH", 8, "in"),
    ("c_area", "Ceiling Area per Room (m2)", "CEILING FINISH", 9, "calc"),
    ("c_rem", "Ceiling Remarks (access panels, lights, AC, bulkheads)", "CEILING FINISH", 24, "in"),
    ("dwg", "Drawing Ref.", "COORDINATION & APPROVAL", 10, "in"),
    ("photo", "Site Photo Ref.", "COORDINATION & APPROVAL", 9, "in"),
    ("sample", "Sample / Mock-up Status", "COORDINATION & APPROVAL", 12, "in"),
    ("gen", "General Remarks / Supervision Notes", "COORDINATION & APPROVAL", 26, "in"),
]
C = {k: L(i) for i, (k, *_ ) in enumerate(cols, start=1)}
NC = len(cols)
LASTCOL = L(NC)

ws.merge_cells(f"A1:{LASTCOL}1")
ws["A1"] = "ROOM-BY-ROOM FINISH SCHEDULE  -  FLOOR / WALL / CEILING  (Hotel Renovation)"
ws["A1"].font = f(True, 14, "FFFFFF"); ws["A1"].fill = fill(NAVY); ws["A1"].alignment = Alignment(vertical="center")
ws.row_dimensions[1].height = 24
info = [("Project:", "='Cover'!C5"), ("Client:", "='Cover'!C6"), ("Design Consultant:", "='Cover'!C7"),
        ("Revision:", "='Cover'!C10"), ("Date:", "='Cover'!C11")]
col = 1
for lab, ref in info:
    ws.cell(row=2, column=col, value=lab).font = f(True)
    c = ws.cell(row=2, column=col + 2, value=ref); c.font = f(color="008000")
    if lab == "Date:":
        c.number_format = "dd-mmm-yyyy"
    col += 6
ws.merge_cells(f"A3:{LASTCOL}3")
ws["A3"] = ("LEGEND:  White cells = input (survey / design).   Grey cells = formulas - do not overwrite.   "
            "Blue text = EXAMPLE data, replace with measured site survey.   'NEW ... Code' cells pick from the Finish Spec Library drop-down; "
            "descriptions fill automatically.   Quantities on Qty Summary = per-room qty x No. of Identical Rooms.")
ws["A3"].font = f(italic=True, size=8); ws["A3"].alignment = WRAP
ws.row_dimensions[3].height = 24

# group header row 5, column header row 6
groups = []
for i, (k, h, g, w, kind) in enumerate(cols, start=1):
    if not groups or groups[-1][0] != g:
        groups.append([g, i, i])
    else:
        groups[-1][2] = i
for g, a, b in groups:
    if b > a:
        ws.merge_cells(start_row=5, start_column=a, end_row=5, end_column=b)
    c = ws.cell(row=5, column=a, value=g)
    c.font = f(True, 10); c.fill = fill(GROUP_COLORS[g]); c.alignment = CENTER
    for ci in range(a, b + 1):
        ws.cell(row=5, column=ci).border = BORDER
        ws.cell(row=5, column=ci).fill = fill(GROUP_COLORS[g])
for i, (k, h, g, w, kind) in enumerate(cols, start=1):
    c = ws.cell(row=6, column=i, value=h)
    c.font = f(True, 8); c.fill = fill(GROUP_COLORS[g]); c.alignment = CENTER; c.border = BORDER
    ws.column_dimensions[L(i)].width = w
ws.row_dimensions[6].height = 54

def lookup(code_col, r):
    return (f'=IF({code_col}{r}="","",IFERROR(INDEX({Q_SPEC}!$D$5:$D${SPEC_LAST},'
            f'MATCH({code_col}{r},{Q_SPEC}!$A$5:$A${SPEC_LAST},0)),"Code not in library"))')

for r in range(FIRST, LAST + 1):
    formulas = {
        "item": f'=IF({C["rname"]}{r}="","",COUNTA(${C["rname"]}${FIRST}:{C["rname"]}{r}))',
        "area": f'={C["len"]}{r}*{C["wid"]}{r}',
        "perim": f'=IF({C["area"]}{r}=0,0,2*({C["len"]}{r}+{C["wid"]}{r}))',
        "gwall": f'={C["perim"]}{r}*{C["ht"]}{r}',
        "s_len": f'=IF({C["s_code"]}{r}="",0,MAX(0,{C["perim"]}{r}-{C["door"]}{r}))',
        "w1_area": f'=IF({C["w1_code"]}{r}="",0,MAX(0,{C["gwall"]}{r}-{C["open"]}{r}-{C["w2_area"]}{r}))',
        "c_area": f'=IF({C["c_code"]}{r}="",0,{C["area"]}{r})',
        "f_desc": lookup(C["f_code"], r),
        "s_desc": lookup(C["s_code"], r),
        "w1_desc": lookup(C["w1_code"], r),
        "w2_desc": lookup(C["w2_code"], r),
        "c_desc": lookup(C["c_code"], r),
    }
    for i, (k, h, g, w, kind) in enumerate(cols, start=1):
        c = ws.cell(row=r, column=i)
        c.border = BORDER
        c.alignment = Alignment(vertical="top", wrap_text=True,
                                horizontal="center" if kind == "calc" or k in ("qty", "len", "wid", "ht", "open", "door", "w2_area", "c_ht", "f_code", "s_code", "w1_code", "w2_code", "c_code") else None)
        c.font = f()
        if k in formulas:
            c.value = formulas[k]; c.fill = CALC_FILL
        if k in ("area", "perim", "gwall", "s_len", "w1_area", "c_area", "len", "wid", "ht", "open", "door", "w2_area", "c_ht"):
            c.number_format = AREA_FMT

# ---- example rows (illustrative) ----
E = [
    # level, zone, rno, name, type, qty, L, W, H, open, door,
    # f_ex, f_cond, f_act, f_code, f_rem, s_code,
    # w_ex, w_cond, w_act, w1, w2, w2area, w_rem,
    # c_ex, c_cond, c_act, c_code, c_ht, c_rem, dwg, photo, sample, gen
    ("Ground Floor", "A", "G01", "Entrance Lobby & Reception", "Public / Front of House", 1, 8.0, 6.0, 3.2, 8.0, 2.4,
     "Terrazzo, worn & cracked", "Poor", "Remove & replace", "FL-01", "Matwell FL-07 at entrance; check screed level to street threshold", "SK-01",
     "Emulsion paint, hairline cracks", "Fair", "Repair & refinish", "WL-02", "WL-06", 9.0, "Feature wallcovering behind reception desk",
     "Gypsum board, water stains", "Poor", "Remove & replace", "CL-01", 3.0, "Cove CL-06 perimeter with LED strip; 2 nos access panels", "ID-101", "P-001", "Not started", "Investigate source of ceiling leak before closing ceiling"),
    ("Ground Floor", "A", "G02", "Ground Floor Corridor", "Circulation", 1, 15.0, 1.8, 3.0, 12.0, 6.0,
     "Vinyl sheet, lifting", "Poor", "Remove & replace", "FL-01", "", "SK-01",
     "Emulsion paint, scuffed", "Fair", "Repair & refinish", "WL-02", "WL-07", 0, "WL-07 wall protection rail - measured in lin m on summary",
     "Mineral fibre tiles, sagging", "Poor", "Remove & replace", "CL-03", 2.7, "Re-use grid if level & sound", "ID-101", "P-002", "Not started", ""),
    ("Ground Floor", "A", "G03", "Public WC - Male", "Wet Area - Public", 1, 3.0, 2.5, 3.0, 2.0, 0,
     "Ceramic tile, cracked", "Poor", "Remove & replace", "FL-02", "Waterproofing + 150 mm upstand; falls to floor drain", "",
     "Ceramic tile to 1.5 m, paint above", "Poor", "Remove & replace", "WL-03", "", 0, "Tile full height to ceiling",
     "Gypsum board, mould", "Poor", "Remove & replace", "CL-02", 2.6, "Access panel to exhaust fan", "ID-102", "P-003", "Not started", ""),
    ("Ground Floor", "A", "G04", "Public WC - Female", "Wet Area - Public", 1, 3.0, 2.5, 3.0, 2.0, 0,
     "Ceramic tile, cracked", "Poor", "Remove & replace", "FL-02", "As G03", "",
     "Ceramic tile to 1.5 m, paint above", "Poor", "Remove & replace", "WL-03", "", 0, "Tile full height to ceiling",
     "Gypsum board, mould", "Poor", "Remove & replace", "CL-02", 2.6, "As G03", "ID-102", "P-004", "Not started", ""),
    ("Ground Floor", "B", "G05", "Breakfast Room / Restaurant", "Public / Front of House", 1, 10.0, 7.0, 3.2, 14.0, 3.6,
     "Ceramic tile, sound", "Fair", "Remove & replace", "FL-01", "", "SK-01",
     "Emulsion paint", "Fair", "Repair & refinish", "WL-01", "WL-06", 15.0, "Feature wall opposite entrance",
     "Gypsum board", "Fair", "Repair & refinish", "CL-01", 3.0, "Coordinate new light layout", "ID-103", "P-005", "Not started", ""),
    ("Ground Floor", "B", "G06", "Kitchen", "BOH - Kitchen / F&B", 1, 6.0, 5.0, 3.0, 4.0, 1.8,
     "Quarry tile, broken", "Damaged / Unsafe", "Remove & replace", "FL-04", "Falls to channel drain; grease trap by MEP", "SK-03",
     "Ceramic tile, loose", "Poor", "Remove & replace", "WL-04", "", 0, "Stainless corner guards",
     "Painted soffit, grease", "Poor", "Remove & replace", "CL-05", 2.7, "Coordinate hood & fire suppression", "ID-104", "P-006", "Not started", "Food-safety authority approval of finishes"),
    ("Ground Floor", "B", "G07", "Dry Store", "BOH - Store", 1, 3.0, 2.5, 3.0, 1.9, 0.9,
     "Cement screed", "Fair", "Overlay", "FL-05", "", "",
     "Paint", "Fair", "Repair & refinish", "WL-05", "", 0, "",
     "Concrete soffit", "Fair", "Clean & make good", "CL-04", 3.0, "", "ID-104", "P-007", "Not started", ""),
    ("Ground Floor", "B", "G08", "Staff Changing & WC", "BOH - Staff", 1, 3.5, 3.0, 3.0, 2.5, 0,
     "Ceramic tile", "Poor", "Remove & replace", "FL-02", "Waterproofing to shower area", "",
     "Paint, damp patches", "Poor", "Remove & replace", "WL-03", "", 0, "Treat rising damp before tiling",
     "Gypsum board", "Fair", "Remove & replace", "CL-02", 2.6, "", "ID-104", "P-008", "Not started", ""),
    ("Typical Floor", "A", "x01-x12", "Standard Double Guest Room (Typ.)", "Guest Room", 36, 4.0, 3.6, 2.9, 5.5, 1.7,
     "Carpet, stained", "Poor", "Remove & replace", "FL-03", "Check slab level; SLC as needed", "SK-02",
     "Emulsion paint", "Fair", "Repair & refinish", "WL-01", "WL-06", 7.5, "Headboard feature wall 3.6 x 2.1 m",
     "Plaster ceiling, cracks", "Fair", "Remove & replace", "CL-01", 2.7, "Bulkhead at entry for AC FCU; access panel", "ID-201", "P-101", "Not started", "Mock-up room required before roll-out (one room per floor)"),
    ("Typical Floor", "A", "x01B-x12B", "Guest Bathroom (Typ.)", "Guest Bathroom", 36, 2.2, 1.6, 2.6, 1.6, 0,
     "Ceramic tile, cracked", "Poor", "Remove & replace", "FL-02", "Waterproofing + flood test; shower tray / level-access to design", "",
     "Ceramic tile, dated", "Poor", "Remove & replace", "WL-03", "", 0, "Full height; niche in shower",
     "Plaster ceiling, mould", "Poor", "Remove & replace", "CL-02", 2.4, "Access panel to exhaust fan & valves", "ID-202", "P-102", "Not started", "Included in mock-up room"),
    ("Typical Floor", "A", "C1", "Typical Floor Corridor", "Circulation", 3, 22.0, 1.5, 2.8, 26.0, 12.0,
     "Carpet, worn", "Poor", "Remove & replace", "FL-03", "", "SK-02",
     "Emulsion paint, scuffed", "Fair", "Repair & refinish", "WL-02", "", 0, "",
     "Mineral fibre tiles", "Fair", "Retain as is", "CL-03", 2.6, "Replace damaged tiles only - qty TBC on site", "ID-201", "P-103", "Not started", ""),
    ("Ground Floor", "C", "ST-01", "Main Staircase (GF-3F)", "Stair / Lift Core", 1, 6.0, 2.4, 3.0, 0, 0,
     "Terrazzo treads, chipped nosings", "Poor", "Remove & replace", "FL-06", "Area shown = landings; measure treads/risers in lin m", "SK-01",
     "Paint", "Fair", "Repair & refinish", "WL-02", "", 0, "",
     "Concrete soffit", "Fair", "Clean & make good", "CL-04", 3.0, "", "ID-105", "P-009", "Not started", "Check handrail height & nosing contrast"),
]
in_keys = ["level", "zone", "rno", "rname", "rtype", "qty", "len", "wid", "ht", "open", "door",
           "f_ex", "f_cond", "f_act", "f_code", "f_rem", "s_code",
           "w_ex", "w_cond", "w_act", "w1_code", "w2_code", "w2_area", "w_rem",
           "c_ex", "c_cond", "c_act", "c_code", "c_ht", "c_rem", "dwg", "photo", "sample", "gen"]
for i, rowvals in enumerate(E):
    r = FIRST + i
    for k, v in zip(in_keys, rowvals):
        if v == "" or v is None:
            continue
        if k == "w2_area" and v == 0:
            continue
        c = ws[f"{C[k]}{r}"]; c.value = v; c.font = EX_FONT
ws[f"{C['rname']}{FIRST}"].comment = Comment(
    "Rows 7-18 are EXAMPLES with illustrative dimensions only. Overwrite with the measured site survey; "
    "delete unused example rows' input cells (keep the grey formula cells).", "Schedule")

# totals row
TR = LAST + 1
ws.cell(row=TR, column=1, value="TOTAL (x No. of Identical Rooms)").font = f(True)
ws.merge_cells(start_row=TR, start_column=1, end_row=TR, end_column=6)
for k in ("area", "gwall", "s_len", "w2_area", "w1_area", "c_area"):
    col_ = C[k]
    c = ws[f"{col_}{TR}"]
    c.value = f"=SUMPRODUCT({col_}{FIRST}:{col_}{LAST},${C['qty']}${FIRST}:${C['qty']}${LAST})"
    c.font = f(True); c.number_format = "#,##0.00"; c.fill = CALC_FILL; c.alignment = CENTER
c = ws[f"{C['qty']}{TR}"]; c.value = f"=SUM({C['qty']}{FIRST}:{C['qty']}{LAST})"; c.font = f(True); c.alignment = CENTER
for ci in range(1, NC + 1):
    ws.cell(row=TR, column=ci).border = Border(top=Side(style="medium"), bottom=Side(style="double"))

# data validation
def dv(formula, cols_, prompt=None):
    d = DataValidation(type="list", formula1=formula, allow_blank=True)
    d.error = "Pick from the list (edit the list on the Lists / Spec Library sheet)."
    d.errorTitle = "Invalid entry"
    if prompt:
        d.prompt = prompt; d.showInputMessage = True
    ws.add_data_validation(d)
    for k in cols_:
        d.add(f"{C[k]}{FIRST}:{C[k]}{LAST}")
dv(list_ref["Level"], ["level"])
dv(list_ref["Room Type"], ["rtype"])
dv(list_ref["Condition"], ["f_cond", "w_cond", "c_cond"])
dv(list_ref["Action"], ["f_act", "w_act", "c_act"])
dv(list_ref["Sample Status"], ["sample"])
dv(code_list("FL"), ["f_code"], "Floor code from Finish Spec Library")
dv(code_list("SK"), ["s_code"], "Skirting code (leave blank for tiled walls)")
dv(code_list("WL"), ["w1_code", "w2_code"], "Wall code from Finish Spec Library")
dv(code_list("CL"), ["c_code"], "Ceiling code from Finish Spec Library")
num = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
ws.add_data_validation(num)
for k in ("qty", "len", "wid", "ht", "open", "door", "w2_area", "c_ht"):
    num.add(f"{C[k]}{FIRST}:{C[k]}{LAST}")

ws.freeze_panes = f"{C['qty']}{FIRST}"
ws.auto_filter.ref = f"A6:{LASTCOL}{LAST}"
ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A3
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_title_rows = "5:6"
ws.oddFooter.left.text = "&F / &A"; ws.oddFooter.right.text = "Page &P of &N"

# =====================================================================
# QTY SUMMARY
# =====================================================================
qs = wb.create_sheet("Qty Summary")
qs.merge_cells("A1:L1")
qs["A1"] = "QUANTITY SUMMARY BY FINISH CODE  (feeds BOQ / cost estimate)"
qs["A1"].font = f(True, 13, "FFFFFF"); qs["A1"].fill = fill(NAVY)
qs.merge_cells("A2:L2")
qs["A2"] = ("Net Qty = per-room quantity x No. of Identical Rooms, from the Room Finish Schedule. Wastage % comes from the "
            "Spec Library. Enter Rates (local currency) in the yellow column for a budget estimate. Skirting = perimeter less door widths.")
qs["A2"].font = f(italic=True, size=8); qs["A2"].alignment = WRAP; qs.row_dimensions[2].height = 24
qh = [("Code", 9), ("Element", 10), ("Material Type", 22), ("Description", 44), ("Unit", 7),
      ("No. of Schedule Lines", 10), ("Net Qty", 11), ("Wastage %", 9), ("Gross Qty (incl. wastage)", 12),
      ("Rate", 11), ("Amount", 13), ("Remarks", 24)]
for ci, (h, w) in enumerate(qh, start=1):
    c = qs.cell(row=4, column=ci, value=h)
    c.font = f(True, 9, "FFFFFF"); c.fill = fill("2F5597"); c.alignment = CENTER; c.border = BORDER
    qs.column_dimensions[L(ci)].width = w
qs.row_dimensions[4].height = 30

def rng(k):
    return f"{Q_SCH}!${C[k]}${FIRST}:${C[k]}${LAST}"
QTY = rng("qty")
r = 5
amount_cells = []
for name, items, pfx, n in blocks:
    a, b = code_ranges[pfx]
    qs.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    c = qs.cell(row=r, column=1, value=f"{name} FINISHES")
    c.font = f(True, 10); c.fill = fill({"FLOOR": "E2EFDA", "SKIRTING": "EDEDED", "WALL": "FFF2CC", "CEILING": "FCE4D6"}[name])
    r += 1
    blk_start = r
    for sr in range(a, b + 1):
        code = f"A{r}"
        qs[f"A{r}"] = f"={Q_SPEC}!A{sr}"
        qs[f"B{r}"] = f"={Q_SPEC}!B{sr}"
        qs[f"C{r}"] = f'=IF({Q_SPEC}!C{sr}="","",{Q_SPEC}!C{sr})'
        qs[f"D{r}"] = f'=IF({Q_SPEC}!D{sr}="","",{Q_SPEC}!D{sr})'
        qs[f"E{r}"] = f'=IF({Q_SPEC}!J{sr}="","",{Q_SPEC}!J{sr})'
        if pfx == "FL":
            cnt = f"=COUNTIF({rng('f_code')},{code})"
            net = f"=SUMPRODUCT(({rng('f_code')}={code})*{rng('area')}*{QTY})"
        elif pfx == "SK":
            cnt = f"=COUNTIF({rng('s_code')},{code})"
            net = f"=SUMPRODUCT(({rng('s_code')}={code})*{rng('s_len')}*{QTY})"
        elif pfx == "WL":
            cnt = f"=COUNTIF({rng('w1_code')},{code})+COUNTIF({rng('w2_code')},{code})"
            net = (f"=SUMPRODUCT(({rng('w1_code')}={code})*{rng('w1_area')}*{QTY})"
                   f"+SUMPRODUCT(({rng('w2_code')}={code})*{rng('w2_area')}*{QTY})")
        else:
            cnt = f"=COUNTIF({rng('c_code')},{code})"
            net = f"=SUMPRODUCT(({rng('c_code')}={code})*{rng('c_area')}*{QTY})"
        qs[f"F{r}"] = cnt
        qs[f"G{r}"] = net
        qs[f"H{r}"] = f"={Q_SPEC}!K{sr}"
        qs[f"I{r}"] = f"=G{r}*(1+H{r})"
        qs[f"K{r}"] = f"=I{r}*J{r}"
        for ci in range(1, 13):
            cc = qs.cell(row=r, column=ci); cc.border = BORDER; cc.font = f(color="008000" if ci in (1, 2, 3, 4, 5, 8) else "000000")
            cc.alignment = Alignment(vertical="top", wrap_text=(ci in (3, 4, 12)))
        qs[f"F{r}"].number_format = '0;-0;""'
        qs[f"G{r}"].number_format = AREA_FMT
        qs[f"H{r}"].number_format = "0%"
        qs[f"I{r}"].number_format = AREA_FMT
        qs[f"J{r}"].fill = fill("FFFF00"); qs[f"J{r}"].font = f(color="0000FF"); qs[f"J{r}"].number_format = '#,##0.00;-#,##0.00;""'
        qs[f"K{r}"].number_format = '#,##0.00;-#,##0.00;""'
        r += 1
    qs.cell(row=r, column=10, value=f"Subtotal {name.title()}").font = f(True)
    qs[f"K{r}"] = f"=SUM(K{blk_start}:K{r-1})"; qs[f"K{r}"].font = f(True); qs[f"K{r}"].number_format = "#,##0.00"
    qs[f"K{r}"].border = Border(top=thin, bottom=thin)
    amount_cells.append(f"K{r}")
    r += 2
qs.cell(row=r, column=10, value="TOTAL FINISHES").font = f(True, 10)
qs[f"K{r}"] = "=" + "+".join(amount_cells); qs[f"K{r}"].font = f(True, 10); qs[f"K{r}"].number_format = "#,##0.00"
qs[f"K{r}"].border = Border(top=Side(style="medium"), bottom=Side(style="double"))
qs.cell(row=r + 1, column=10, value="Note: WL-07 and CL-06 are lin m items - measure separately and enter in Remarks / BOQ; their area-based Net Qty here is not meaningful.").font = f(italic=True, size=8)
r += 4

# by-level check
qs.cell(row=r, column=1, value="CHECK - AREAS BY LEVEL (m2)").font = f(True, 10)
r += 1
for ci, h in enumerate(["Level", "", "", "", "", "Lines", "Floor", "", "Walls (net)", "", "Ceiling"], start=1):
    if h:
        c = qs.cell(row=r, column=ci, value=h); c.font = f(True, 9, "FFFFFF"); c.fill = fill("2F5597"); c.border = BORDER; c.alignment = CENTER
r += 1
lv_start = r
for i in range(len(lists["Level"])):
    qs[f"A{r}"] = f"={LST}!A{i+2}"
    lvl = f"$A{r}"
    qs[f"F{r}"] = f"=COUNTIF({rng('level')},{lvl})"
    qs[f"G{r}"] = f"=SUMPRODUCT(({rng('level')}={lvl})*{rng('area')}*{QTY})"
    qs[f"I{r}"] = (f"=SUMPRODUCT(({rng('level')}={lvl})*{rng('w1_area')}*{QTY})"
                   f"+SUMPRODUCT(({rng('level')}={lvl})*{rng('w2_area')}*{QTY})")
    qs[f"K{r}"] = f"=SUMPRODUCT(({rng('level')}={lvl})*{rng('c_area')}*{QTY})"
    for cl in "AFGIK":
        qs[f"{cl}{r}"].border = BORDER; qs[f"{cl}{r}"].font = f()
    qs[f"F{r}"].number_format = '0;-0;""'
    for cl in "GIK":
        qs[f"{cl}{r}"].number_format = AREA_FMT
    r += 1
qs[f"A{r}"] = "Total"; qs[f"A{r}"].font = f(True)
for cl in "GIK":
    qs[f"{cl}{r}"] = f"=SUM({cl}{lv_start}:{cl}{r-1})"; qs[f"{cl}{r}"].font = f(True); qs[f"{cl}{r}"].number_format = "#,##0.00"
qs.freeze_panes = "A5"
qs.page_setup.orientation = "landscape"; qs.page_setup.paperSize = qs.PAPERSIZE_A4
qs.page_setup.fitToWidth = 1; qs.page_setup.fitToHeight = 0; qs.sheet_properties.pageSetUpPr.fitToPage = True

# =====================================================================
# ROOM DATA SHEET (single-room print for site)
# =====================================================================
rd = wb.create_sheet("Room Data Sheet")
for colL, w in zip("ABCDEF", (24, 30, 4, 24, 30, 4)):
    rd.column_dimensions[colL].width = w
rd.merge_cells("A1:E1")
rd["A1"] = "ROOM DATA SHEET  -  FINISHES (site supervision / handover)"
rd["A1"].font = f(True, 13, "FFFFFF"); rd["A1"].fill = fill(NAVY)
rd["A3"] = "Select Room No.  >"; rd["A3"].font = f(True, 10)
rd["B3"] = "G01"; rd["B3"].fill = fill("FFFF00"); rd["B3"].font = f(True, 11, "0000FF"); rd["B3"].border = BORDER
rd["D3"] = "Schedule row (helper):"; rd["D3"].font = f(italic=True, size=8)
rd["E3"] = f'=IFERROR(MATCH(B3,{rng("rno")},0),"Room not found")'; rd["E3"].font = f(italic=True, size=8)
d = DataValidation(type="list", formula1=f"{rng('rno')}", allow_blank=False)
rd.add_data_validation(d); d.add("B3")

def get(k, numfmt=None):
    return f'=IF(ISNUMBER($E$3),IF(INDEX({rng(k)},$E$3)="","-",INDEX({rng(k)},$E$3)),"")'

def section(r0, title, color, items):
    rd.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=5)
    c = rd.cell(row=r0, column=1, value=title); c.font = f(True, 10); c.fill = fill(color)
    r_ = r0 + 1
    for i in range(0, len(items), 2):
        for j, (lab, k, fmt) in enumerate(items[i:i + 2]):
            lc = rd.cell(row=r_, column=1 + 3 * j, value=lab); lc.font = f(True); lc.border = BORDER; lc.alignment = WRAP
            vc = rd.cell(row=r_, column=2 + 3 * j, value=get(k)); vc.font = f(); vc.border = BORDER; vc.alignment = WRAP
            if fmt:
                vc.number_format = fmt
        rd.row_dimensions[r_].height = 28
        r_ += 1
    return r_ + 1

r = 5
r = section(r, "ROOM", "D9D9D9", [("Room Name", "rname", None), ("Level / Zone", "level", None),
                                   ("Room Type", "rtype", None), ("No. of Identical Rooms", "qty", None)])
r = section(r, "DIMENSIONS (per room)", "DDEBF7", [("Length (m)", "len", "0.00"), ("Width (m)", "wid", None),
                                                   ("Floor Area (m2)", "area", "0.00"), ("Existing Clear Height (m)", "ht", "0.00"),
                                                   ("Net Wall Area - Finish 1 (m2)", "w1_area", "0.00"), ("Wall Finish 2 Area (m2)", "w2_area", "0.00")])
r = section(r, "FLOOR", "E2EFDA", [("Existing Finish", "f_ex", None), ("Condition", "f_cond", None),
                                    ("NEW Floor Code", "f_code", None), ("Action", "f_act", None),
                                    ("Description", "f_desc", None), ("Skirting", "s_desc", None),
                                    ("Remarks", "f_rem", None), ("Skirting Code", "s_code", None)])
r = section(r, "WALLS", "FFF2CC", [("Existing Finish", "w_ex", None), ("Condition", "w_cond", None),
                                    ("NEW Wall Code 1", "w1_code", None), ("Action", "w_act", None),
                                    ("Description 1", "w1_desc", None), ("Description 2 (feature / wet)", "w2_desc", None),
                                    ("Remarks", "w_rem", None), ("Wall Code 2", "w2_code", None)])
r = section(r, "CEILING", "FCE4D6", [("Existing Ceiling", "c_ex", None), ("Condition", "c_cond", None),
                                      ("NEW Ceiling Code", "c_code", None), ("Action", "c_act", None),
                                      ("Description", "c_desc", None), ("New Height AFFL (m)", "c_ht", "0.00"),
                                      ("Remarks", "c_rem", None), ("Ceiling Area (m2)", "c_area", "0.00")])
r = section(r, "COORDINATION", "E4DFEC", [("Drawing Ref.", "dwg", None), ("Site Photo Ref.", "photo", None),
                                           ("Sample / Mock-up", "sample", None), ("Supervision Notes", "gen", None)])
rd.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
c = rd.cell(row=r, column=1, value="SITE INSPECTION SIGN-OFF"); c.font = f(True, 10); c.fill = fill("D9D9D9")
r += 1
for ci, h in enumerate(["Party", "Name", "", "Signature", "Date"], start=1):
    if h:
        cc = rd.cell(row=r, column=ci, value=h); cc.font = f(True); cc.border = BORDER
r += 1
for p in ["Contractor", "Supervision Consultant", "Design Consultant", "Client / Operator"]:
    rd.cell(row=r, column=1, value=p).font = f()
    for ci in (1, 2, 4, 5):
        rd.cell(row=r, column=ci).border = BORDER
    rd.row_dimensions[r].height = 26
    r += 1
rd.page_setup.orientation = "portrait"; rd.page_setup.paperSize = rd.PAPERSIZE_A4
rd.page_setup.fitToWidth = 1; rd.page_setup.fitToHeight = 1; rd.sheet_properties.pageSetUpPr.fitToPage = True

# =====================================================================
# COVER
# =====================================================================
cv = wb.create_sheet("Cover", 0)
cv.column_dimensions["A"].width = 3; cv.column_dimensions["B"].width = 26
cv.column_dimensions["C"].width = 60; cv.column_dimensions["D"].width = 16; cv.column_dimensions["E"].width = 30
cv.merge_cells("B2:E2")
cv["B2"] = "HOTEL RENOVATION  -  ROOM FINISH SCHEDULE (FLOOR / WALL / CEILING)"
cv["B2"].font = f(True, 15, "FFFFFF"); cv["B2"].fill = fill(NAVY)
cv["B3"] = "Fill in the yellow cells; they carry through to every sheet."; cv["B3"].font = f(italic=True)
fields = [("Project", "Renovation of Existing 1-Star Hotel"), ("Client / Owner", "[Client name]"),
          ("Design Consultant", "[Consultant name]"), ("Supervision Consultant", "[Supervision name]"),
          ("Contractor", "[Contractor name]"), ("Revision", "Rev 00 - Draft for review"), ("Date", None),
          ("Prepared by", "[Name]"), ("Checked by", "[Name]")]
from datetime import date
for i, (k, v) in enumerate(fields):
    rr = 5 + i
    cv[f"B{rr}"] = k; cv[f"B{rr}"].font = f(True, 10); cv[f"B{rr}"].border = BORDER
    c = cv[f"C{rr}"]; c.value = v if v is not None else date(2026, 12, 13)
    c.fill = fill("FFFF00"); c.font = f(size=10, color="0000FF"); c.border = BORDER
    if v is None:
        c.number_format = "dd-mmm-yyyy"
# NOTE: schedule header references C5 (project), C6 (client), C7 (consultant), C10 (revision), C11 (date)

r = 16
cv[f"B{r}"] = "WORKBOOK CONTENTS"; cv[f"B{r}"].font = f(True, 11)
contents = [
    ("Room Finish Schedule", "Main register - one line per room (or per group of identical rooms). Existing condition, action, NEW floor / skirting / wall / ceiling codes, auto descriptions and quantities."),
    ("Finish Spec Library", "Material code sheet (FL / SK / WL / CL). Define each finish once here; the schedule and summary pick it up by code."),
    ("Qty Summary", "Quantities by finish code incl. wastage, optional rates for a budget estimate, and an area check by level."),
    ("Room Data Sheet", "Printable one-page sheet for any room - pick Room No. in the yellow cell. Use for site inspection & sign-off."),
    ("Lists", "Drop-down values (levels, room types, condition, action, sample status). Edit to suit."),
]
for i, (s_, d_) in enumerate(contents):
    rr = r + 1 + i
    cv[f"B{rr}"] = s_; cv[f"B{rr}"].font = f(True)
    cv.merge_cells(f"C{rr}:E{rr}")
    cv[f"C{rr}"] = d_; cv[f"C{rr}"].font = f(); cv[f"C{rr}"].alignment = WRAP
    cv.row_dimensions[rr].height = 26
r = r + len(contents) + 2
cv[f"B{r}"] = "HOW TO USE"; cv[f"B{r}"].font = f(True, 11)
steps = [
    "1. Site survey: walk every room, record Room No., dimensions, existing finish, condition and photo ref. on the schedule.",
    "2. Decide the Action per element (Retain / Repair / Overlay / Remove & replace).",
    "3. Confirm or amend finish codes in the Finish Spec Library (material, size, colour, performance, supplier).",
    "4. Pick the NEW codes per room from the drop-downs - descriptions and quantities calculate automatically.",
    "5. Typical rooms: enter ONE line and set 'No. of Identical Rooms' - quantities are multiplied on the summary.",
    "6. Feature walls / wet-zone tiling: use Wall Finish 2 code + its area; Wall Finish 1 net area deducts it automatically.",
    "7. Issue the Qty Summary to the QS for BOQ / cost check; use Room Data Sheets for mock-up approval & handover inspections.",
    "8. Update the Revision & Date above at every issue and log changes in the revision table below.",
]
for i, s_ in enumerate(steps):
    rr = r + 1 + i
    cv.merge_cells(f"B{rr}:E{rr}")
    cv[f"B{rr}"] = s_; cv[f"B{rr}"].font = f(); cv[f"B{rr}"].alignment = WRAP
r = r + len(steps) + 2
cv[f"B{r}"] = "CELL COLOUR KEY"; cv[f"B{r}"].font = f(True, 11)
keys = [("FFFFFF", "0000FF", "Blue text", "Example / input data - replace with project data"),
        ("F2F2F2", "000000", "Grey fill", "Formula - do not overwrite"),
        ("FFFF00", "0000FF", "Yellow fill", "Key input (project info, rates, room selector)"),
        ("FFFFFF", "008000", "Green text", "Linked from another sheet")]
for i, (bg, fc, lab, d_) in enumerate(keys):
    rr = r + 1 + i
    c = cv[f"B{rr}"]; c.value = lab; c.fill = fill(bg); c.font = f(True, color=fc); c.border = BORDER
    cv[f"C{rr}"] = d_; cv[f"C{rr}"].font = f()
r = r + len(keys) + 2
cv[f"B{r}"] = "REVISION LOG"; cv[f"B{r}"].font = f(True, 11)
for ci, h in zip("BCDE", ["Rev", "Description of change", "Date", "By"]):
    c = cv[f"{ci}{r+1}"]; c.value = h; c.font = f(True, 9, "FFFFFF"); c.fill = fill("2F5597"); c.border = BORDER
for i in range(6):
    for ci in "BCDE":
        cv[f"{ci}{r+2+i}"].border = BORDER
cv[f"B{r+2}"] = "Rev 00"; cv[f"C{r+2}"] = "First issue - format for review"; cv[f"D{r+2}"] = date(2026, 12, 13)
cv[f"D{r+2}"].number_format = "dd-mmm-yyyy"
for ci in "BCD":
    cv[f"{ci}{r+2}"].font = f(color="0000FF")
cv.sheet_view.showGridLines = False
cv.page_setup.orientation = "portrait"; cv.page_setup.paperSize = cv.PAPERSIZE_A4
cv.page_setup.fitToWidth = 1; cv.page_setup.fitToHeight = 1; cv.sheet_properties.pageSetUpPr.fitToPage = True

# order: Cover, Schedule, Spec, Summary, RDS, Lists
order = ["Cover", SCH, SPEC, "Qty Summary", "Room Data Sheet", LST]
wb._sheets = [wb[n] for n in order]
wb.active = 1
wb[SCH].sheet_properties.tabColor = "1F3864"
wb[SPEC].sheet_properties.tabColor = "548235"
wb["Qty Summary"].sheet_properties.tabColor = "C65911"
wb.save(OUT)
print("saved", OUT)
