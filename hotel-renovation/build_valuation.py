from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from datetime import date
import sys

OUT = sys.argv[1]
FN = "Arial"
def f(b=False, s=9, c="000000", i=False): return Font(name=FN, bold=b, size=s, color=c, italic=i)
def fill(h): return PatternFill("solid", start_color=h, end_color=h)
thin = Side(style="thin", color="808080")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
NAVY, HDR = "1F3864", "2F5597"
INPUT = fill("FFF2CC")       # site / consultant input
CALC = fill("F2F2F2")
RO = '#,##0.000;(#,##0.000);"-"'
PCT = '0.0%;-0.0%;"-"'
AR = Alignment(horizontal="right", vertical="top", wrap_text=True, readingOrder=2)
WR = Alignment(vertical="top", wrap_text=True)
CT = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = Workbook()

def title(ws, text, sub, lastcol):
    ws.merge_cells(f"A1:{lastcol}1"); ws["A1"] = text
    ws["A1"].font = f(True, 13, "FFFFFF"); ws["A1"].fill = fill(NAVY)
    ws.merge_cells(f"A2:{lastcol}2"); ws["A2"] = sub
    ws["A2"].font = f(i=True, s=8); ws["A2"].alignment = WR; ws.row_dimensions[2].height = 36

def headers(ws, row, hdrs):
    for i, (h, w) in enumerate(hdrs, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = f(True, 8, "FFFFFF"); c.fill = fill(HDR); c.alignment = CT; c.border = BD
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[row].height = 44

def setup(ws, orient="landscape"):
    ws.page_setup.orientation = orient; ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.left.text = "&A"; ws.oddFooter.right.text = "Page &P of &N"

VD = "Summary!$C$8"   # valuation date cell

BDN = "Floor-Room Breakdown"; QBD = f"'{BDN}'"
CATS = ["C01 Preliminaries, Demolition & Removal", "C02 Facade & External Cladding",
        "C03 Floor Finishes (porcelain, ceramic, marble)", "C04 Wall Finishes, Interior Cladding & Painting",
        "C05 False Ceilings", "C06 Doors & Windows", "C07 Stairs", "C08 Mechanical - AC & Plumbing",
        "C09 Electrical & ELV (wiring, cameras, internet)", "C10 Fire & Civil Defence",
        "C11 FF&E & Bathroom Materials", "C12 Mock-up Rooms", "C13 Fees & Reimbursables",
        "C14 Owner Alterations / Relocations"]
FLOORS = ["GF", "1F", "2F", "3F", "4F", "5F", "6F", "7F", "Above 7F / Roof", "Whole Building", "Separate Location", "Floor TBC"]
AREAS = ["Guest Rooms", "Guest Bathrooms", "Corridor", "Whole Floor (rooms + corridor)", "Lobby & Reception",
         "Restaurant", "Kitchen", "Spa", "Gym", "Cafeteria", "Stairs & Lifts", "Facade / External", "BOH / Plant",
         "Whole Building"]
WF = "Whole Floor (rooms + corridor)"
F16 = ["1F", "2F", "3F", "4F", "5F", "6F"]; G6 = ["GF"] + F16
def split(fl, area): return [(x, area, 1 / len(fl)) for x in fl]
WB = [("Whole Building", "Whole Building", 1)]
# ref: (category index, [(floor, area, weight)], basis of split)
ALLOC = {
    "A-1": (1, [("Whole Building", "Facade / External", 1)], "Floors not stated"),
    "A-2": (0, WB, "Floors not stated"),
    "A-3": (2, split(F16, WF), "Stated 1st-6th floor; equal split"),
    "A-4": (2, [("GF", "Kitchen", 1)], "GF per Agreement scope cl.5 (restaurant & main kitchen listed under ground floor, confirmed by owner's QS). Includes plumbing & electrical - split to C08/C09 if priced separately"),
    "A-5": (8, split(G6, WF), "Stated all rooms, corridors & GF; equal split GF-6F"),
    "A-6": (2, [("GF", WF, 1)], "Stated ground floor"),
    "A-7": (4, split(G6, WF), "Stated GF-6F; equal split"),
    "A-8": (3, WB, "Floors not stated"),
    "A-9": (10, [("Whole Building", "Guest Bathrooms", 1)], "Floors not stated"),
    "A-10": (11, [("Floor TBC", "Guest Rooms", 1)], "4 mock-up rooms - enter floor & room nos."),
    "A-11": (5, WB, "40 fire doors - split by floor once locations known"),
    "A-12": (5, [("Whole Building", "Guest Bathrooms", 1)], "60 WPC doors - split by floor once locations known"),
    "A-13": (10, [("Floor TBC", "Guest Rooms", 1)], "Beds for 'three floors' - floors not named"),
    "A-14": (7, split(F16, WF), "Stated 1st-6th floor; equal split"),
    "A-15": (13, [("Separate Location", "Spa", 1)], "Pool -> room -> spa. Spa relocated by owner (EOT D-4) - no floor in contract documents; held as a separate location"),
    "A-16": (2, [("GF", "Restaurant", 1)], "GF per Agreement scope cl.5 (restaurant & main kitchen listed under ground floor, confirmed by owner's QS)"),
    "A-17": (2, [("GF", "Lobby & Reception", 1)], "Entrance & corridor to lifts - assumed GF"),
    "A-18": (8, WB, "Floors not stated"),
    "B-1": (3, split(F16, "Corridor"), "Stated 6 floors - assumed 1F-6F; equal split (1,590 per floor)"),
    "B-2": (9, WB, "Floors not stated"),
    "B-3": (8, WB, "Floors not stated"),
    "B-4": (7, [("7F", WF, 1)], "Stated 7th floor"),
    "B-5": (12, WB, "Fees - not floor related"),
    "B-6": (1, [("Above 7F / Roof", "Facade / External", 1)], "Stated floor above 7th"),
    "B-7": (5, [("Whole Building", "Facade / External", 1)], "Floors not stated"),
    "B-8": (2, WB, "Contractor-borne - nil to owner"),
    "B-9a": (8, WB, "Contractor-borne - nil to owner"),
    "B-9b": (8, [("Whole Building", "Guest Rooms", 1)], "Modems for all rooms"),
    "B-10a": (6, [("Whole Building", "Stairs & Lifts", 1)], "Main staircase 71 m2"),
    "B-10b": (5, [("GF", "Lobby & Reception", 1)], "External door - assumed GF entrance"),
}
BD_ROWS = [(ref, CATS[ci], fl, ar, w, basis) for ref, (ci, lines, basis) in ALLOC.items() for (fl, ar, w) in lines]
BD_FIRST = 6
BD_SPARE = 60
BD_LAST = BD_FIRST + len(BD_ROWS) + BD_SPARE - 1
def bd(col): return f"{QBD}!${col}${BD_FIRST}:${col}${BD_LAST}"

# =====================================================================
# PART A - Works executed GF-6F (contractor statement 06/12/2026)
# =====================================================================
A = wb.active; A.title = "A-Works Executed"
title(A, "PART A  -  WORKS EXECUTED, GROUND TO 6TH FLOOR  (itemised: previous / current / cumulative)",
      "Source: contractor's statement 'بيان المبالغ المدفوعة للأعمال المنفذة - الطابق الأرضي الى الطابق السادس' dated 06/12/2026 (file 20261210181959.pdf), total 118,000 RO. "
      "The statement gives AMOUNTS ONLY - no contract / BOQ value per item. Enter the contract value (col D) here. Site progress (current %) is entered per FLOOR / AREA on the 'Floor-Room Breakdown' sheet and rolls up into col G. "
      "Yellow = consultant input.  Grey = formula.", "O")
hA = [("No.", 5), ("Description (Arabic, as submitted)", 34), ("Description (English)", 34),
      ("Contract / BOQ Value (RO)", 13), ("Previous - Paid to Date per Contractor (RO)", 14), ("Previous %", 9),
      ("Current % (weighted, from Floor-Room Breakdown)", 11), ("Current Amount (RO)", 13), ("Cumulative % to Date", 10),
      ("Cumulative Amount to Date (RO)", 14), ("Balance to Complete (RO)", 13),
      ("Notes from submission / QS flags", 36), ("Consultant Comments", 26), ("Category", 26), ("Floor/Area Allocation Check (must be 100%)", 11)]
headers(A, 4, hA)
itemsA = [
    ("تغليف الواجهات", "Facade cladding", 31000, 24000, "Contractor note: paid 24,000 out of total 31,000 per the previous contractor. Contract value 31,000 taken from that note. Check against variation B-6 (additional cladding above 7th floor)."),
    ("رفع الأنقاض من المبنى والمخلفات", "Removal of debris and waste from the building", None, 2300, ""),
    ("عمل وتجهيز بورسلين من الطابق الأول إلى السادس للأعمال المتبقية سابقاً", "Supply & install porcelain, 1st-6th floor (previously outstanding works)", None, 3500, ""),
    ("عمل وتجهيز سيراميك المطبخ (أرضيات وجدران) مع أعمال السباكة والكهرباء الجديدة", "Kitchen ceramic tiling (floors & walls) incl. new plumbing & electrical", None, 2800, ""),
    ("أعمال تمديد الوايرات لجميع الغرف والممرات والطابق الأرضي", "Wiring to all rooms, corridors and ground floor", None, 2000, ""),
    ("عمل وتجهيز بورسلين للطابق الأرضي", "Supply & install porcelain, ground floor", None, 1400, ""),
    ("السقوف الثانوية من الطابق الأرضي إلى السادس، مع الغرف والممرات والمطبخ", "False ceilings GF-6F incl. rooms, corridors and kitchen", None, 16800, ""),
    ("أصباغ أولية", "Primer / first-coat painting", None, 3000, ""),
    ("مواد للحمامات", "Bathroom materials", None, 7000, "Materials only - verify delivered to site & stored (materials on site)."),
    ("عمل وتجهيز أربع غرف نموذجية", "Construction & fit-out of four mock-up rooms", None, 7000, "Linked to EOT event D-1 (mock-up rejections). Confirm which mock-ups were contractor's scope vs owner-instructed."),
    ("تجهيز أربعين باباً ضد الحريق", "Supply 40 fire-rated doors", None, 8000, "Supply only - check installation status & fire certificates."),
    ("تجهيز 60 باب WPC للحمامات", "Supply 60 WPC bathroom doors", None, 4700, "Supply only - check installation status."),
    ("تجهيز أسرّة وملحقاتها لثلاثة طوابق", "Supply beds & accessories for three floors", None, 16000, "FF&E - confirm whether in contractor's scope."),
    ("إعادة تنظيم أنابيب المياه من الطابق الأول إلى السادس", "Re-routing of water pipes, 1st-6th floor", None, 2000, ""),
    ("أعمال تغيير المسبح وتحويله إلى غرفة ثم إلى سبا", "Swimming pool converted to a room, then to a spa", None, 1500, "Owner change - linked to EOT event D-4 (spa relocation)."),
    ("أعمال رخام للمطعم", "Marble works, restaurant", None, 3000, "Check no overlap with variation B-8 (waterjet marble, contractor-borne)."),
    ("أعمال رخام للمدخل والممر المؤدي إلى المصاعد", "Marble works, entrance & corridor to lifts", None, 10000, "Check no overlap with variation B-8."),
    ("اعمال و تجهيز الكاميرات و الانترنيت للفندق", "Cameras & internet installation for the hotel", None, 3000, "POSSIBLE DUPLICATION with variation B-9 (internet & cameras 1,800 + modems 1,200 = 3,000)."),
]
r0 = 5
for i, (ar, en, val, prev, note) in enumerate(itemsA):
    r = r0 + i
    vals = {1: f"A-{i+1}", 2: ar, 3: en, 4: val, 5: prev, 12: note}
    for c, v in vals.items():
        A.cell(row=r, column=c, value=v)
    A[f"F{r}"] = f'=IF(D{r}>0,E{r}/D{r},"")'
    A[f"G{r}"] = f'=IF(D{r}>0,SUMIFS({bd("M")},{bd("B")},A{r})/D{r},"")'
    A[f"N{r}"] = CATS[ALLOC[f"A-{i+1}"][0]]
    A[f"O{r}"] = f'=SUMIFS({bd("H")},{bd("B")},A{r})'
    A[f"H{r}"] = f'=IF(D{r}>0,N(G{r})*D{r},0)'
    A[f"I{r}"] = f'=IF(D{r}>0,F{r}+N(G{r}),"")'
    A[f"J{r}"] = f"=E{r}+H{r}"
    A[f"K{r}"] = f'=IF(D{r}>0,D{r}-J{r},"")'
    for c in range(1, 16):
        cell = A.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    A[f"O{r}"].number_format = PCT; A[f"O{r}"].fill = CALC
    A[f"B{r}"].alignment = AR
    A[f"A{r}"].alignment = CT
    for c in "DEHJK": A[f"{c}{r}"].number_format = RO
    for c in "FGI": A[f"{c}{r}"].number_format = PCT
    for c in "DM": A[f"{c}{r}"].fill = INPUT
    for c in "FGHIJK": A[f"{c}{r}"].fill = CALC
    A[f"E{r}"].font = f(c="0000FF")
    if val: A[f"D{r}"].font = f(c="0000FF")
    A.row_dimensions[r].height = 30
lastA = r0 + len(itemsA) - 1
tA = lastA + 1
A[f"A{tA}"] = "TOTAL PART A"; A.merge_cells(f"A{tA}:C{tA}")
for c in "DEHJ": A[f"{c}{tA}"] = f"=SUM({c}{r0}:{c}{lastA})"
A[f"K{tA}"] = f"=SUM(K{r0}:K{lastA})"
A[f"F{tA}"] = f'=IF(D{tA}>0,SUMIFS(E{r0}:E{lastA},D{r0}:D{lastA},">0")/D{tA},"")'
A[f"I{tA}"] = f'=IF(D{tA}>0,SUMIFS(J{r0}:J{lastA},D{r0}:D{lastA},">0")/D{tA},"")'
for c in range(1, 14):
    cell = A.cell(row=tA, column=c); cell.font = f(True); cell.border = Border(top=Side(style="medium"), bottom=Side(style="double"))
for c in "DEHJK": A[f"{c}{tA}"].number_format = RO
for c in "FI": A[f"{c}{tA}"].number_format = PCT
A[f"L{tA}"] = "Check: contractor's total = 118,000 RO"
A[f"L{tA}"].font = f(i=True, s=8)
A[f"M{tA}"] = f'=IF(E{tA}=118000,"OK - agrees","Differs from 118,000")'
A[f"M{tA}"].font = f(i=True, s=8)
A[f"L{tA+1}"] = "Values-entered check: items with no contract value"
A[f"L{tA+1}"].font = f(i=True, s=8)
A[f"M{tA+1}"] = f'=COUNTBLANK(D{r0}:D{lastA})&" of {len(itemsA)} items still need a contract value"'
A[f"M{tA+1}"].font = f(i=True, s=8, c="C00000")
A.conditional_formatting.add(f"O{r0}:O{lastA}", FormulaRule(formula=[f'ROUND(O{r0},4)<>1'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
A.conditional_formatting.add(f"I{r0}:I{lastA}", FormulaRule(formula=[f'AND(ISNUMBER(I{r0}),I{r0}>1)'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
dvp.error = "Enter a percentage between 0% and 100%"; A.add_data_validation(dvp); pass
A.freeze_panes = "D5"; setup(A)

# =====================================================================
# PART B - Variations (contractor statement 21/11/2026)
# =====================================================================
B = wb.create_sheet("B-Variations")
title(B, "PART B  -  VARIATIONS & PRICE CHANGES  (itemised: previous / current / cumulative)",
      "Source: 'بيان الأعمال الإضافية والتغييرات السعرية - فندق مسقط سيتي' dated 21/11/2026, addressed to Mr Ali bin Sulaiman Al Shibli (file 20261210182019.pdf). "
      "Contractor's request this period = 27,820 RO. Handwritten review figures on the scan are shown in col P for reference only. "
      "Previously paid = claimed value - 'remaining' (المتبقي). Enter the assessed value (col G, pre-filled with the claimed owner share). Site progress is entered per FLOOR / AREA on the 'Floor-Room Breakdown' sheet and rolls up into col J.", "T")
hB = [("No.", 5), ("Description (Arabic, as submitted)", 32), ("Description (English)", 36),
      ("Claimed Value (RO)", 11), ("Cost Borne By (per submission)", 13), ("Owner-Payable Value Claimed (RO)", 12),
      ("Consultant Assessed Value (RO)", 12), ("Previously Paid (RO)", 11), ("Previous %", 8),
      ("Current % (weighted, from Floor-Room Breakdown)", 10), ("Current Amount (RO)", 11), ("Cumulative % to Date", 9),
      ("Cumulative Amount to Date (RO)", 12), ("Balance to Complete (RO)", 11),
      ("Contractor's Request this Period (RO)", 12), ("Handwritten Review Figure on Scan (RO)", 12),
      ("Variance: Certified - Requested (RO)", 12), ("Remarks / QS flags", 40), ("Category", 26), ("Floor/Area Allocation Check (must be 100%)", 11)]
headers(B, 4, hB)
# no, ar, en, claimed, borne, owner_claimed, prev_paid, request, handwritten, remark
itemsB = [
    ("B-1", "أعمال الممرات: تغيير أعمال الديكور للممرات من الشيت الصيني حسب العقد إلى خشب فينير (Oak Wood). كانت تكلفة المتر المربع 4 ريالات وأصبحت 30 ريالاً، وفرق التكلفة للطابق الواحد 1,590 ريالاً لعدد 6 طوابق.",
     "Corridors: decor changed from Chinese sheet (contract) to Oak Wood veneer. Rate 4 -> 30 RO/m2; difference 1,590 RO per floor x 6 floors.", 9540, "Owner", 9540, 0, 9540, 8500,
     "Request: 'pay full amount to complete the work'. Handwritten: 9,540 struck, 8,500 written - appears to be a negotiated full & final figure (confirm). Request m2 measurement: 1,590/26 = 61.15 m2 per floor."),
    ("B-2", "أعمال الدفاع المدني: أعمال ومتطلبات خاصة بالدفاع المدني.",
     "Civil defence works & requirements.", 3750, "Owner", 3750, 1600, 1000, 500,
     "Remaining 2,150. Contractor asked 1,000 now, balance on completion. Handwritten: 1,000 struck -> 500 now, 1,650 on completion. Item number also struck on scan - confirm status."),
    ("B-3", "كهرباء التبريد: أعمال الكهرباء الخاصة بنظام التبريد، وقد تم دفع جزء من المبلغ سابقاً.",
     "AC electrical works; part of the amount already paid.", 3904, "Owner", 3904, 3234, 670, None,
     "Remaining 670 - to be paid on submission of invoices. Ask for invoices before certifying."),
    ("B-4", "أعمال المكيفات: تنفيذ أعمال مكيفات الطابق السابع عمل فقط، وتشمل تجهيز وتركيب أنابيب النحاس وملحقاتها. أجور العمل 360 ريالاً، وأعمال التثبيت والمواد 720 ريالاً.",
     "AC works 7th floor (labour) incl. supply & install copper pipes & accessories: labour 360 + fixing & materials 720.", 1080, "Owner", 1080, 0, 1080, None,
     "Central AC is the owner's scope (see EOT D-2) - confirm this was instructed."),
    ("B-5", "أتعاب المهندس الاستشاري والدفاع المدني: تم تسليمكم إيصالات الدفع، بإجمالي 490 ريالاً: 400 ريال أجور الاستشاري، و80 ريالاً للدفاع المدني، و10 ريالات رسوم.",
     "Consultant & civil defence fees (receipts submitted): consultant 400 + civil defence 80 + fees 10.", 490, "Owner", 490, 0, 490, None,
     "Reimbursable - certify against receipts."),
    ("B-6", "أعمال التغليف: تنفيذ أعمال تغليف إضافية للطابق الواقع فوق الطابق السابع، بمساحة إجمالية 240 متراً مربعاً، وبسعر 19 ريالاً للمتر المربع.",
     "Additional cladding to the floor above the 7th floor: 240 m2 x 19 RO/m2.", 4560, "Owner", 4560, 0, 4560, None,
     "Re-measure 240 m2 on site. Rate 19 RO/m2 vs facade cladding rate in A-1."),
    ("B-7", "أعمال النوافذ (الشبابيك): قيمة العقد الأصلي 11,200 ريال، وتم استلام 7,500 ريال. كما تمت إضافة شبابيك بقيمة 1080 ريال، وشبابيك الحمامات بقيمة 600 ريالاً.",
     "Windows: original contract 11,200 (7,500 received) + additional windows 1,080 + bathroom windows 600.", 12880, "Owner", 12880, 7500, 5380, None,
     "Remaining 5,380 requested in full. Verify installation complete before releasing 100%."),
    ("B-8", "أعمال الرخام (وتر جيت): أعمال الرخام الإضافية الخاصة بالمشروع.",
     "Marble (waterjet) - additional special marble works.", 11500, "Contractor", 0, 0, 0, None,
     "Highlighted on scan: 'paid by the contractor per agreement' - no cost to owner. Kept for record."),
    ("B-9a", "نظام الإنترنت والكاميرات: تغيير نظام الإنترنت إلى النظام الحديث، وإضافة مقويات لأجهزة الراوتر، بالإضافة إلى تركيب كاميرات إضافية، بقيمة 1,500 ريال لنظام الإنترنت و300 ريال للكاميرات.",
     "Internet & cameras: upgrade internet system, router boosters, extra cameras (internet 1,500 + cameras 300).", 1800, "Contractor", 0, 0, 0, None,
     "Highlighted: paid by contractor. Compare with A-18 (cameras & internet 3,000)."),
    ("B-9b", "إضافة مودم لجميع الغرف للهواتف بنظام جديد",
     "Modems for all rooms for the new telephone system.", 1200, "Owner", 1200, 0, 1200, None,
     "Compare with A-18 to avoid double payment."),
    ("B-10a", "تبديل الدرج الرئيسي 71 متر مربع",
     "Replacement of main staircase finishes, 71 m2.", 4500, "Shared 50/50", 2250, 0, 2250, None,
     "'Pay the amount and the balance is on the contractor' - owner share 2,250 (50%). Rate = 63.38 RO/m2."),
    ("B-10b", "باب خارجي مع الماكنة",
     "External door with operator (automatic).", 1650, "Owner", 1650, 0, 1650, 1470,
     "Boxed 'pay full amount'. Handwritten '1470 X' beside it - reviewer's counter-figure? Confirm."),
]
r0B = 5
for i, (no, ar, en, cl, borne, own, prev, req, hw, rem) in enumerate(itemsB):
    r = r0B + i
    for c, v in {1: no, 2: ar, 3: en, 4: cl, 5: borne, 6: own, 7: own, 8: prev, 15: req, 16: hw, 18: rem}.items():
        B.cell(row=r, column=c, value=v)
    B[f"I{r}"] = f'=IF(G{r}>0,H{r}/G{r},"")'
    B[f"J{r}"] = f'=IF(G{r}>0,SUMIFS({bd("M")},{bd("B")},A{r})/G{r},"")'
    B[f"S{r}"] = CATS[ALLOC[no][0]]
    B[f"T{r}"] = f'=SUMIFS({bd("H")},{bd("B")},A{r})'
    B[f"K{r}"] = f'=IF(G{r}>0,N(J{r})*G{r},0)'
    B[f"L{r}"] = f'=IF(G{r}>0,I{r}+N(J{r}),"")'
    B[f"M{r}"] = f"=H{r}+K{r}"
    B[f"N{r}"] = f"=G{r}-M{r}"
    B[f"Q{r}"] = f"=K{r}-O{r}"
    for c in range(1, 21):
        cell = B.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    B[f"T{r}"].number_format = PCT; B[f"T{r}"].fill = CALC
    B[f"B{r}"].alignment = AR; B[f"A{r}"].alignment = CT; B[f"E{r}"].alignment = CT
    for c in "DFGHKMNOPQ": B[f"{c}{r}"].number_format = RO
    for c in "IJL": B[f"{c}{r}"].number_format = PCT
    for c in "G": B[f"{c}{r}"].fill = INPUT
    for c in "IJKLMNQ": B[f"{c}{r}"].fill = CALC
    for c in "DFGHOP": B[f"{c}{r}"].font = f(c="0000FF")
    if borne == "Contractor":
        for c in range(1, 19): B.cell(row=r, column=c).font = f(c="7F7F7F", i=True)
    B.row_dimensions[r].height = 62
lastB = r0B + len(itemsB) - 1
tB = lastB + 1
B[f"A{tB}"] = "TOTAL PART B"; B.merge_cells(f"A{tB}:C{tB}")
for c in "DFGHKMNOPQ":
    B[f"{c}{tB}"] = f"=SUM({c}{r0B}:{c}{lastB})"; B[f"{c}{tB}"].number_format = RO
B[f"I{tB}"] = f'=IF(G{tB}>0,H{tB}/G{tB},"")'
B[f"L{tB}"] = f'=IF(G{tB}>0,M{tB}/G{tB},"")'
for c in "IL": B[f"{c}{tB}"].number_format = PCT
for c in range(1, 19):
    cell = B.cell(row=tB, column=c); cell.font = f(True); cell.border = Border(top=Side(style="medium"), bottom=Side(style="double"))
B[f"R{tB}"] = f'=IF(O{tB}=27820,"Check: request total agrees with contractor (27,820)","Request total differs from 27,820")'
B[f"R{tB}"].font = f(i=True, s=8)
B[f"P{tB}"].value = None
B[f"R{tB+1}"] = "Col P is NOT summed: handwritten figures are partial and unconfirmed."
B[f"R{tB+1}"].font = f(i=True, s=8)
B.conditional_formatting.add(f"T{r0B}:T{lastB}", FormulaRule(formula=[f'ROUND(T{r0B},4)<>1'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
B.conditional_formatting.add(f"L{r0B}:L{lastB}", FormulaRule(formula=[f'AND(ISNUMBER(L{r0B}),L{r0B}>1)'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
dvp2 = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
dvp2.error = "Enter a percentage between 0% and 100%"; B.add_data_validation(dvp2); pass
B.freeze_panes = "D5"; setup(B)

# =====================================================================
# PART C - Completion programme & milestone payments (21/11/2026 p.2)
# =====================================================================
Cs = wb.create_sheet("C-Programme")
title(Cs, "PART C  -  CONTRACTOR'S COMPLETION PROGRAMME & MILESTONE PAYMENTS (from 15/11/2026)",
      "Source: page 2 of the 21/11/2026 submission - 'جدول تقدم العمل لانهاء فندق مسقط ستي بتاريخ 2026/11/15'. Enter % complete at the valuation date (col H); "
      "status and days late calculate against the valuation date on the Summary sheet.", "K")
hC = [("No.", 5), ("Works to be Completed (Arabic)", 30), ("Works to be Completed (English)", 34), ("Start", 11), ("Finish", 11),
      ("Payment Requested (RO)", 13), ("Payment Basis", 16), ("% Complete at Valuation Date", 11), ("Status", 16), ("Days Late", 8), ("Consultant Comments", 30)]
headers(Cs, 4, hC)
itemsC = [
    ("C-1", "الطابق الرابع تغليف الممر، الطابق الثالث غرف، الطابق الثاني غرف", "4th floor corridor cladding; 3rd floor rooms; 2nd floor rooms", date(2026, 11, 15), date(2026, 11, 25), 12000, "Milestone"),
    ("C-2", "الطابق الخامس تغليف الممر، الطابق الأول غرف", "5th floor corridor cladding; 1st floor rooms", date(2026, 11, 26), date(2026, 12, 5), 12000, "Milestone"),
    ("C-3", "الطابق السادس الممر، الطابق الرابع غرف، بدء الطابق السادس غرف", "6th floor corridor; 4th floor rooms; start 6th floor rooms", date(2026, 12, 6), date(2026, 12, 15), 12000, "Milestone"),
    ("C-4", "الانتهاء من الغرف للطابق السادس وأعمال الانهاءات لجميع الغرف", "Complete 6th floor rooms & finishing works to all rooms", date(2026, 12, 16), date(2026, 12, 29), 10000, "Milestone"),
    ("C-5", "انهاء اعمال الماء والكهرباء", "Complete water & electrical works", date(2026, 11, 15), date(2026, 12, 29), None, "No amount stated"),
    ("C-6", "تكملة تجهيز الغرف والاعمال المتبقية لافتتاح الفندق", "Complete room fit-out & remaining works for hotel opening", date(2026, 12, 29), date(2027, 1, 15), None, "Remaining contract balance"),
]
for i, (no, ar, en, s, e, pay, basis) in enumerate(itemsC):
    r = 5 + i
    for c, v in {1: no, 2: ar, 3: en, 4: s, 5: e, 6: pay, 7: basis}.items():
        Cs.cell(row=r, column=c, value=v)
    Cs[f"I{r}"] = f'=IF(H{r}="","Not assessed",IF(H{r}>=1,"Complete",IF({VD}>E{r},"Behind programme",IF({VD}<D{r},"Not started","In progress"))))'
    Cs[f"J{r}"] = f'=IF(AND(N(H{r})<1,{VD}>E{r}),{VD}-E{r},0)'
    for c in range(1, 12):
        cell = Cs.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    Cs[f"B{r}"].alignment = AR
    for c in "DE": Cs[f"{c}{r}"].number_format = "dd/mm/yyyy"
    Cs[f"F{r}"].number_format = RO; Cs[f"H{r}"].number_format = PCT; Cs[f"J{r}"].number_format = '0;-0;"-"'
    Cs[f"H{r}"].fill = INPUT; Cs[f"K{r}"].fill = INPUT
    for c in "IJ": Cs[f"{c}{r}"].fill = CALC
    for c in "DEF": Cs[f"{c}{r}"].font = f(c="0000FF")
    Cs.row_dimensions[r].height = 30
Cs["A11"] = "TOTAL MILESTONE PAYMENTS STATED"; Cs.merge_cells("A11:E11")
Cs["F11"] = "=SUM(F5:F10)"; Cs["F11"].number_format = RO
for c in range(1, 12):
    Cs.cell(row=11, column=c).font = f(True); Cs.cell(row=11, column=c).border = Border(top=Side(style="medium"), bottom=Side(style="double"))
Cs["A12"] = "Milestone payments are due on completion of the works listed - certify only milestones verified 100% complete on site."
Cs["A12"].font = f(i=True, s=8)
Cs["A13"] = "Contractor commits (letter) to complete the remaining works per this programme; hotel opening target 15/01/2027."
Cs["A13"].font = f(i=True, s=8)
Cs.conditional_formatting.add("I5:I10", FormulaRule(formula=['I5="Behind programme"'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
Cs.conditional_formatting.add("I5:I10", FormulaRule(formula=['I5="Complete"'], fill=fill("C6EFCE"), font=Font(color="006100")))
dvp3 = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
Cs.add_data_validation(dvp3); dvp3.add("H5:H10")
Cs.freeze_panes = "D5"; setup(Cs)

# =====================================================================
# PART D - EOT claim register (letter 06/12/2026)
# =====================================================================
D = wb.create_sheet("D-EOT Claim")
title(D, "PART D  -  EXTENSION OF TIME CLAIM REGISTER  (contractor's delay letter dated 06/12/2026)",
      "Source: 'توضيح أسباب التأخير في تنفيذ أعمال المشروع' (file 20261210181943.pdf). The contractor requests an extension 'equal to the delay period' but states NO number of days. "
      "Record the contemporaneous records needed and the consultant's assessment per event.", "J")
hD = [("No.", 5), ("Delay Event (Arabic summary)", 32), ("Delay Event (English)", 40), ("Period per Contractor", 16),
      ("Responsibility per Contractor", 13), ("Days Claimed", 9), ("Records Required to Substantiate", 34),
      ("Consultant Assessed Days (EOT)", 11), ("Concurrent with Contractor Delay? (Y/N)", 11), ("Consultant Assessment / Comments", 34)]
headers(D, 4, hD)
itemsD = [
    ("D-1", "التأخير الناتج عن اختيار واعتماد نموذج الغرف: نموذج يناير 2026 وافق عليه الاستشاري ورفضه المالك؛ نموذج المهندس فرهاد (فبراير-أبريل 2026) رُفض؛ نموذج الشركة المصرية رُفض؛ اعتماد النموذج النهائي يوليو 2026.",
     "Mock-up room selection & approval: Jan 2026 mock-up accepted by consultant but rejected by owner; Feb-Apr 2026 mock-up by Eng. Farhad rejected; mock-up by an Egyptian company rejected; final mock-up approved Jul 2026.",
     "Jan 2026 - Jul 2026", "Owner", "Not stated",
     "Mock-up instructions, consultant inspection/approval records, owner rejection letters with dates, programme showing room finishes on critical path."),
    ("D-2", "التأخير في أعمال التكييف المركزي (مسؤولية المالك) - بدأت منذ فبراير 2026 ولم تكتمل حتى تاريخ الخطاب، مما عطّل أعمال التشطيبات النهائية للغرف.",
     "Central AC works (owner's responsibility) started Feb 2026, still incomplete at letter date; room finishing works depend on AC installation & testing.",
     "Feb 2026 - ongoing", "Owner", "Not stated",
     "Owner's AC contractor programme & progress, site diaries showing rooms not released, correspondence notifying the dependency."),
    ("D-3", "الأعمال الإضافية والتغييرات المطلوبة من المالك: تغيير واستبدال الشبابيك، أعمال الخشب الإضافية، تعديل التغليف الخارجي، وأعمال أخرى.",
     "Additional works / changes instructed by owner: window replacement, additional joinery, external cladding modifications, others (see Part B).",
     "Not stated", "Owner", "Not stated",
     "Written variation instructions with dates, time impact of each variation (link to Part B items B-1, B-6, B-7)."),
    ("D-4", "تغيير مواقع بعض المرافق: الكافتيريا، السبا (SPA)، النادي الرياضي (GYM).",
     "Relocation of facilities: cafeteria, spa, gym - re-planning and rework.",
     "Not stated", "Owner", "Not stated",
     "Owner instructions & revised drawings with issue dates, rework records (link to item A-15 pool->spa)."),
]
for i, row in enumerate(itemsD):
    r = 5 + i
    for c, v in enumerate(row, 1):
        D.cell(row=r, column=c, value=v)
    for c in range(1, 11):
        cell = D.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    D[f"B{r}"].alignment = AR
    for c in "HIJ": D[f"{c}{r}"].fill = INPUT
    D.row_dimensions[r].height = 80
D["A9"] = "TOTAL ASSESSED EOT (days, before removing overlaps / concurrency)"; D.merge_cells("A9:G9")
D["H9"] = "=SUM(H5:H8)"; D["A9"].font = f(True); D["H9"].font = f(True)
D["A10"] = ("Note: events overlap in time (D-1 Jan-Jul 2026 and D-2 from Feb 2026). The net EOT is the critical-path delay, not the sum of events - "
            "the contractor should submit a time-impact analysis against the baseline programme.")
D.merge_cells("A10:J10"); D["A10"].font = f(i=True, s=8, c="C00000"); D["A10"].alignment = WR; D.row_dimensions[10].height = 26
yn = DataValidation(type="list", formula1='"Y,N,Partly"', allow_blank=True); D.add_data_validation(yn); yn.add("I5:I8")
D.freeze_panes = "C5"; setup(D)

# =====================================================================
# SUMMARY (valuation / payment recommendation)
# =====================================================================
S = wb.create_sheet("Summary", 0)
for col, w in zip("ABCDEFGH", (4, 40, 16, 16, 16, 16, 16, 30)):
    S.column_dimensions[col].width = w
S.merge_cells("A1:H1"); S["A1"] = "INTERIM VALUATION  -  MUSCAT CITY HOTEL RENOVATION  (مشروع صيانة فندق مسقط سيتي)"
S["A1"].font = f(True, 14, "FFFFFF"); S["A1"].fill = fill(NAVY)
info = [("Project", "Muscat City Hotel - maintenance / renovation works"),
        ("Contractor", "Mayadeen Engineering Trading & Contracting (ميادين الهندسية للتجارة والمقاولات) - CR 1381376"),
        ("Employer / addressee of variations", "Mr Ali bin Sulaiman Al Shibli"),
        ("Valuation No.", "IV-01"),
        ("Valuation date", date(2026, 12, 13)),
        ("Documents received", "By email 13/12/2026: works statement 06/12/2026; variations & programme 21/11/2026; delay letter 06/12/2026")]
for i, (k, v) in enumerate(info):
    r = 4 + i
    S[f"B{r}"] = k; S[f"B{r}"].font = f(True)
    S.merge_cells(f"C{r}:H{r}"); S[f"C{r}"] = v; S[f"C{r}"].font = f(c="0000FF"); S[f"C{r}"].fill = INPUT
    if isinstance(v, date): S[f"C{r}"].number_format = "dd/mm/yyyy"
# valuation date must be C8
assert S["B8"].value == "Valuation date"

r = 11
for c, h in zip("BCDEFGH", ["Section", "Value (RO)", "Previous (RO)", "Current this Period (RO)", "Cumulative to Date (RO)",
                             "% Complete to Date", "Balance to Complete (RO)"]):
    S[f"{c}{r}"] = h; S[f"{c}{r}"].font = f(True, 9, "FFFFFF"); S[f"{c}{r}"].fill = fill(HDR); S[f"{c}{r}"].alignment = CT; S[f"{c}{r}"].border = BD
S.row_dimensions[r].height = 30
qa, qb = "'A-Works Executed'", "'B-Variations'"
rows = [("Part A - Works executed GF-6F", f"={qa}!D{tA}", f"={qa}!E{tA}", f"={qa}!H{tA}", f"={qa}!J{tA}", f"={qa}!K{tA}"),
        ("Part B - Variations (owner-payable, assessed)", f"={qb}!G{tB}", f"={qb}!H{tB}", f"={qb}!K{tB}", f"={qb}!M{tB}", f"={qb}!N{tB}")]
for i, (lab, v, p, cu, cm, bal) in enumerate(rows):
    rr = 12 + i
    S[f"B{rr}"] = lab
    for c, val in zip("CDEFH", (v, p, cu, cm, bal)):
        S[f"{c}{rr}"] = val
S["G12"] = f"={qa}!I{tA}"
S["G13"] = f"={qb}!L{tB}"
S["B14"] = "TOTAL"
for c in "CDEFH": S[f"{c}14"] = f"=SUM({c}12:{c}13)"
S["G14"] = f'=IF(C14>0,(SUMIFS({qa}!J{r0}:J{lastA},{qa}!D{r0}:D{lastA},">0")+{qb}!M{tB})/C14,"")'
for rr in (12, 13, 14):
    for c in "BCDEFGH":
        S[f"{c}{rr}"].border = BD; S[f"{c}{rr}"].font = f(rr == 14)
        S[f"{c}{rr}"].number_format = PCT if c == "G" else RO
        if c != "B": S[f"{c}{rr}"].fill = CALC
S["B15"] = ("Part A value / % / balance cover only items with a contract value entered (currently A-1 only). "
            "Part A 'Previous' is the contractor's stated paid-to-date - verify against the owner's payment records.")
S.merge_cells("B15:H15"); S["B15"].font = f(i=True, s=8, c="C00000"); S["B15"].alignment = WR; S.row_dimensions[15].height = 24

S["B17"] = "PAYMENT RECOMMENDATION - THIS PERIOD"; S["B17"].font = f(True, 11)
pay = [("Gross value of work this period (Parts A + B)", "=E14", RO),
       ("Retention %", 0, PCT),
       ("Less retention on this period", "=-C18*C19", RO),
       ("Less advance payment recovery / other deductions", 0, RO),
       ("Add milestone payment certified (Part C, verified 100% only)", 0, RO),
       ("NET AMOUNT RECOMMENDED FOR PAYMENT (RO)", "=C18+C20+C21+C22", RO)]
for i, (lab, val, fmt) in enumerate(pay):
    rr = 18 + i
    S[f"B{rr}"] = lab; S[f"C{rr}"] = val; S[f"C{rr}"].number_format = fmt
    S[f"B{rr}"].border = BD; S[f"C{rr}"].border = BD; S[f"B{rr}"].font = f(rr == 23); S[f"C{rr}"].font = f(rr == 23)
    S[f"C{rr}"].fill = INPUT if not str(val).startswith("=") else CALC
S["D19"] = "Enter contract retention % (e.g. 10%)"; S["D19"].font = f(i=True, s=8)
S["D22"] = "Do not double count: milestones overlap the items in Parts A/B - use one method per item."; S["D22"].font = f(i=True, s=8)
S["C23"].border = Border(top=Side(style="medium"), bottom=Side(style="double"))

S["B25"] = "COMPARISON WITH CONTRACTOR'S REQUESTS"; S["B25"].font = f(True, 11)
cmp_ = [("Variations requested this period (21/11/2026)", f"={qb}!O{tB}"),
        ("Variations certified this period (Part B current)", f"={qb}!K{tB}"),
        ("Variance (certified - requested)", "=C27-C26"),
        ("Milestone payments stated in programme (Part C)", "='C-Programme'!F11"),
        ("Contractor's stated paid-to-date, Part A (06/12/2026)", f"={qa}!E{tA}")]
for i, (lab, val) in enumerate(cmp_):
    rr = 26 + i
    S[f"B{rr}"] = lab; S[f"C{rr}"] = val; S[f"C{rr}"].number_format = RO; S[f"C{rr}"].fill = CALC
    S[f"B{rr}"].border = BD; S[f"C{rr}"].border = BD; S[f"B{rr}"].font = f(); S[f"C{rr}"].font = f()

S["B32"] = "KEY QS FLAGS FOR REVIEW"; S["B32"].font = f(True, 11)
flags = [
    "1. Part A has no contract/BOQ values (except A-1 cladding 31,000) - % complete cannot be measured until the BOQ values are entered.",
    "2. Possible duplication: A-18 cameras & internet (3,000) vs B-9a + B-9b (1,800 + 1,200 = 3,000).",
    "3. Marble: A-16 / A-17 (13,000) vs B-8 waterjet marble 11,500 (contractor-borne) - confirm scope split.",
    "4. Handwritten review figures on the variations scan (B-1 8,500; B-2 500 now + 1,650 later; B-10b 1,470) need confirmation of who wrote them and whether agreed.",
    "5. Supply-only items (A-9, A-11, A-12, A-13) - pay for materials on site only if the contract allows; check installed status.",
    "6. Programme: milestones C-1 (due 25/11) and C-2 (due 05/12) are past due at the valuation date - record % complete on site.",
    "7. EOT letter states no days - request a time-impact analysis before any extension is assessed (Part D).",
    "8. Site progress is entered per floor / area / room on the Floor-Room Breakdown sheet. Lines marked 'Whole Building' or 'Floor TBC' need re-allocating to floors once measured.",
    "9. Guest rooms assumed 10 per floor on 1F-6F (101-110 ... 601-610) from the 60 WPC bathroom doors; corridors GF-6F, GF lobby, restaurant, kitchen, spa, gym, cafeteria and main staircase are tracked too - confirm on the Room Register.",
]
for i, t in enumerate(flags):
    rr = 33 + i
    S.merge_cells(f"B{rr}:H{rr}"); S[f"B{rr}"] = t; S[f"B{rr}"].font = f(); S[f"B{rr}"].alignment = WR
    S.row_dimensions[rr].height = 22
rr = 33 + len(flags) + 1
S[f"B{rr}"] = "KEY:  Yellow = consultant input (site %, assessed values).  Grey = formula.  Blue text = figures taken from the contractor's documents."
S.merge_cells(f"B{rr}:H{rr}"); S[f"B{rr}"].font = f(i=True, s=8)
rr += 2
S[f"B{rr}"] = "Prepared by (Supervision Consultant):"; S[f"E{rr}"] = "Approved by (Employer):"
S[f"B{rr}"].font = f(True); S[f"E{rr}"].font = f(True)
S[f"B{rr+2}"] = "Signature / Date: ____________________"; S[f"E{rr+2}"] = "Signature / Date: ____________________"
S.sheet_view.showGridLines = False
S.page_setup.orientation = "portrait"; S.page_setup.paperSize = S.PAPERSIZE_A4
S.page_setup.fitToWidth = 1; S.page_setup.fitToHeight = 1; S.sheet_properties.pageSetUpPr.fitToPage = True


# =====================================================================
# LISTS (floors, areas, categories)
# =====================================================================
LS = wb.create_sheet("Lists")
for ci, (hd, vals) in enumerate((("Floor", FLOORS), ("Area / Room Type", AREAS), ("Category", CATS)), 1):
    c = LS.cell(row=1, column=ci, value=hd); c.font = f(True, 9, "FFFFFF"); c.fill = fill(HDR)
    for ri, v in enumerate(vals, 2): LS.cell(row=ri, column=ci, value=v).font = f()
    LS.column_dimensions[L(ci)].width = 44
LS["A16"] = "Edit or extend these lists; drop-downs and summaries on other sheets read from here (summaries use the first rows listed)."
LS["A16"].font = f(i=True, s=8)
def lref(ci, n): return f"Lists!${L(ci)}$2:${L(ci)}${n+1}"

# =====================================================================
# FLOOR-ROOM BREAKDOWN  (site progress entered here)
# =====================================================================
# ---------- room register / tracker constants ----------
RRN, RTN = "Room Register", "Room Tracker"; QRR, QRT = f"'{RRN}'", f"'{RTN}'"
RFLOORS = ["1F", "2F", "3F", "4F", "5F", "6F", "7F"]
AFLOORS = ["GF"] + RFLOORS                      # floors in the averages table
RCOUNT = {"1F": 10, "2F": 10, "3F": 10, "4F": 10, "5F": 10, "6F": 10, "7F": 0}
SLOTS = 20
TRADES = ["Flooring / Tiling (porcelain, ceramic)", "False Ceiling", "Wiring", "Plumbing / Water Pipes", "Painting",
          "Wall Cladding / Veneer", "Marble", "Bathroom (tiling & fittings)", "Doors (WPC / fire / entrance)",
          "AC (owner scope)", "Beds & FF&E", "Modem / ELV / CCTV"]
NA = {"Room": {"Wall Cladding / Veneer", "Marble"},
      "Corridor": {"Marble", "Bathroom (tiling & fittings)", "Beds & FF&E"},
      "Lobby": {"Plumbing / Water Pipes", "Wall Cladding / Veneer", "Bathroom (tiling & fittings)"},
      "Restaurant": {"Plumbing / Water Pipes", "Wall Cladding / Veneer", "Bathroom (tiling & fittings)"},
      "Kitchen": {"Wall Cladding / Veneer", "Marble", "Bathroom (tiling & fittings)", "Beds & FF&E"},
      "Spa": {"Wall Cladding / Veneer"},
      "Gym": {"Wall Cladding / Veneer", "Marble"},
      "Cafeteria": {"Wall Cladding / Veneer", "Bathroom (tiling & fittings)"},
      "Stairs": {"False Ceiling", "Plumbing / Water Pipes", "Wall Cladding / Veneer", "Marble",
                 "Bathroom (tiling & fittings)", "AC (owner scope)", "Beds & FF&E"}}
# common areas: (space id, floor, type, description, include)
COMMON = [("GF-LOB", "GF", "Lobby", "Entrance lobby & reception, corridor to lifts", 1),
          ("GF-COR", "GF", "Corridor", "Ground floor corridor", 1)] + \
         [(f"{x}-COR", x, "Corridor", f"{x} guest corridor", 1) for x in ["1F", "2F", "3F", "4F", "5F", "6F"]] + \
         [("7F-COR", "7F", "Corridor", "7F corridor (include if in scope)", 0),
          ("RES", "GF", "Restaurant", "Restaurant / breakfast room - GF per Agreement scope cl.5 (confirmed)", 1),
          ("STR-01", "All floors", "Stairs", "Main staircase (71 m2 replacement, item B-10a)", 1),
          ("KIT", "GF", "Kitchen", "Main kitchen - GF per Agreement scope cl.5 (confirmed); item A-4: ceramic floors & walls, new plumbing & electrical", 1),
          ("SPA", "Separate Location", "Spa", "Spa (former swimming pool, item A-15) - relocated by owner (EOT D-4); no floor in contract documents", 1),
          ("GYM", "Separate Location", "Gym", "Gym - relocated by owner (EOT event D-4); no floor in contract documents; no priced item yet", 1),
          ("CAF", "Separate Location", "Cafeteria", "Cafeteria - relocated by owner (EOT event D-4); no floor in contract documents; no priced item yet", 1)] + [("", "", "", "Spare - define", 0)] * 3
RR_FIRST, RR_LAST = 5, 5 + len(RFLOORS) - 1            # room register rows 5-11, total row 12
CA_HDR = RR_LAST + 4                                    # common-area header row
CA_FIRST = CA_HDR + 1
CA_LAST = CA_FIRST + len(COMMON) - 1
GROUPS = ["Rooms", "Corridor", "Lobby", "Restaurant", "Stairs", "Kitchen", "Spa", "Gym", "Cafeteria", "Floor"]
GTYPE = {"Rooms": "Room", "Corridor": "Corridor", "Lobby": "Lobby", "Restaurant": "Restaurant", "Stairs": "Stairs", "Kitchen": "Kitchen", "Spa": "Spa", "Gym": "Gym", "Cafeteria": "Cafeteria"}
AV_HDR = CA_LAST + 4
AV_FIRST = AV_HDR + 1
AV_KEYS = [(fl, g) for fl in AFLOORS + ["Whole Building"] for g in GROUPS]
AV_LAST = AV_FIRST + len(AV_KEYS) - 1
RT_FIRST = 6
RT_ROOM_LAST = RT_FIRST + len(RFLOORS) * SLOTS - 1
RT_LAST = RT_ROOM_LAST + len(COMMON)
TC0 = 5                                                 # tracker: first trade column (E)
TCL = TC0 + len(TRADES) - 1                             # last trade column
def rr(col): return f"{QRR}!${col}${RR_FIRST}:${col}${RR_LAST}"
def rt(col): return f"{QRT}!${col}${RT_FIRST}:${col}${RT_LAST}"
AVG_TBL = f"{QRR}!$D${AV_FIRST}:${L(4+len(TRADES))}${AV_LAST}"
AVG_ROWS = f"{QRR}!$A${AV_FIRST}:$A${AV_LAST}"
AVG_COLS = f"{QRR}!$D${AV_HDR}:${L(4+len(TRADES))}${AV_HDR}"
# which breakdown lines take progress from the tracker
LINK = {"A-3": "Flooring / Tiling (porcelain, ceramic)", "A-5": "Wiring", "A-6": "Flooring / Tiling (porcelain, ceramic)", "A-7": "False Ceiling",
        "A-14": "Plumbing / Water Pipes", "A-8": "Painting", "A-9": "Bathroom (tiling & fittings)",
        "A-12": "Doors (WPC / fire / entrance)", "A-17": "Marble", "B-1": "Wall Cladding / Veneer",
        "B-9b": "Modem / ELV / CCTV", "A-16": "Marble", "B-10a": "Flooring / Tiling (porcelain, ceramic)",
        "A-4": "Flooring / Tiling (porcelain, ceramic)", "A-15": "All Trades"}
ROOM_AREAS = ("Guest Rooms", "Guest Bathrooms", WF)
LINKFILL = fill("E2EFDA")
def grp_formula(r):
    return (f'IF(OR(F{r}="Guest Rooms",F{r}="Guest Bathrooms"),"Rooms",IF(F{r}="Corridor","Corridor",'
            f'IF(F{r}="Lobby & Reception","Lobby",IF(F{r}="Restaurant","Restaurant",IF(F{r}="Stairs & Lifts","Stairs",'
            f'IF(F{r}="Kitchen","Kitchen",IF(F{r}="Spa","Spa",IF(F{r}="Gym","Gym",IF(F{r}="Cafeteria","Cafeteria",'
            f'IF(F{r}="{WF}","Floor",""))))))))))')
E = wb.create_sheet(BDN)
title(E, "FLOOR & ROOM BREAKDOWN  -  site progress entered per item / floor / area / room  (rolls up to Parts A & B)",
      "Each contract item is allocated to floors and areas (col H, must total 100% per item - checked on sheets A and B). Enter the site-verified CURRENT % per line in col L. "
      "Default allocations follow the floors named in the contractor's documents; where no floor is named the line is 'Whole Building' or 'Floor TBC' - re-allocate once measured. "
      "ROOM-WISE: to value room by room, copy a line into the spare rows, enter the room numbers (col G) and split the allocation % (e.g. 3F Guest Rooms 301-306 50% / 307-312 50%). "
      "Previous amounts are spread pro-rata to the allocation. GREEN current % = taken automatically from the Room Tracker (floor average of that trade minus previous %); type over it to override. "
      "Room No(s). on floor lines come from the Room Register.", "T")
E.row_dimensions[2].height = 48
hE = [("Line", 5), ("Item Ref", 7), ("Item Description (auto)", 34), ("Category", 26), ("Floor", 11),
      ("Area / Room Type", 18), ("Room No(s). (from Room Register)", 13), ("Allocation % of Item", 9), ("Allocated Value (RO)", 12),
      ("Allocated Previous (RO)", 12), ("Previous %", 8), ("CURRENT % this Period (yellow = enter; green = from Room Tracker)", 12), ("Current Amount (RO)", 12),
      ("Cumulative % to Date", 9), ("Cumulative Amount (RO)", 12), ("Balance to Complete (RO)", 12),
      ("Basis of Allocation", 30), ("Site Remarks", 26), ("Room Tracker Trade (link)", 18), ("Room Tracker % to Date (floor avg)", 11)]
headers(E, 5, hE)
qa_, qb_ = "'A-Works Executed'", "'B-Variations'"
aR = lambda c: f"{qa_}!${c}${r0}:${c}${lastA}"
bR = lambda c: f"{qb_}!${c}${r0B}:${c}${lastB}"
for i in range(len(BD_ROWS) + BD_SPARE):
    r = BD_FIRST + i
    if i < len(BD_ROWS):
        ref, cat, fl, ar_, w, basis = BD_ROWS[i]
        for c, v in {2: ref, 4: cat, 5: fl, 6: ar_, 8: w, 17: basis}.items():
            E.cell(row=r, column=c, value=v)
    E[f"A{r}"] = f'=IF(B{r}="","",ROW()-{BD_FIRST-1})'
    E[f"C{r}"] = (f'=IF(B{r}="","",IFERROR(IF(LEFT(B{r},1)="A",INDEX({aR("C")},MATCH(B{r},{aR("A")},0)),'
                  f'INDEX({bR("C")},MATCH(B{r},{bR("A")},0))),"Ref not found"))')
    val = f'IFERROR(IF(LEFT(B{r},1)="A",INDEX({aR("D")},MATCH(B{r},{aR("A")},0)),INDEX({bR("G")},MATCH(B{r},{bR("A")},0))),0)'
    prv = f'IFERROR(IF(LEFT(B{r},1)="A",INDEX({aR("E")},MATCH(B{r},{aR("A")},0)),INDEX({bR("H")},MATCH(B{r},{bR("A")},0))),0)'
    E[f"I{r}"] = f'=IF(B{r}="",0,N(H{r})*N({val}))'
    E[f"J{r}"] = f'=IF(B{r}="",0,N(H{r})*N({prv}))'
    E[f"K{r}"] = f'=IF(I{r}>0,J{r}/I{r},"")'
    E[f"M{r}"] = f'=IF(I{r}>0,N(L{r})*I{r},0)'
    E[f"N{r}"] = f'=IF(I{r}>0,K{r}+N(L{r}),"")'
    E[f"O{r}"] = f"=J{r}+M{r}"
    E[f"P{r}"] = f'=IF(I{r}>0,I{r}-O{r},"")'
    E[f"T{r}"] = (f'=IF(S{r}="","",IFERROR(INDEX({AVG_TBL},MATCH(IF(OR(F{r}="Restaurant",F{r}="Stairs & Lifts",F{r}="Kitchen",F{r}="Spa",F{r}="Gym",F{r}="Cafeteria"),"Whole Building",E{r})&"|"&{grp_formula(r)},{AVG_ROWS},0),MATCH(S{r},{AVG_COLS},0)),""))')
    linked = False
    if i < len(BD_ROWS):
        if ref in LINK and ((fl in AFLOORS or fl == "Whole Building") and ar_ in ROOM_AREAS + ("Corridor", "Lobby & Reception", "Whole Building")
                            or ar_ in ("Restaurant", "Stairs & Lifts", "Kitchen", "Spa", "Gym", "Cafeteria")):
            E[f"S{r}"] = LINK[ref]; linked = True
            E[f"L{r}"] = f'=IF(ISNUMBER(T{r}),MAX(0,T{r}-N(K{r})),0)'
        if fl in RFLOORS and ar_ in ROOM_AREAS:
            E[f"G{r}"] = (f'=IFERROR(IF(INDEX({rr("B")},MATCH(E{r},{rr("A")},0))=0,"no rooms",'
                          f'INDEX({rr("C")},MATCH(E{r},{rr("A")},0))&"-"&INDEX({rr("D")},MATCH(E{r},{rr("A")},0))),"")'
                          + (f'&" + {fl}-COR"' if ar_ == WF else ""))
        elif fl == "GF" and ar_ == WF:
            E[f"G{r}"] = "GF-LOB + GF-COR"
        elif fl in AFLOORS and ar_ == "Corridor":
            E[f"G{r}"] = f"{fl}-COR"
        elif fl == "GF" and ar_ == "Lobby & Reception":
            E[f"G{r}"] = "GF-LOB"
        elif ar_ == "Restaurant":
            E[f"G{r}"] = "RES"
        elif ar_ == "Stairs & Lifts":
            E[f"G{r}"] = "STR-01"
        elif ar_ == "Kitchen":
            E[f"G{r}"] = "KIT"
        elif ar_ == "Spa":
            E[f"G{r}"] = "SPA"
        elif ar_ == "Gym":
            E[f"G{r}"] = "GYM"
        elif ar_ == "Cafeteria":
            E[f"G{r}"] = "CAF"
        elif fl == "Whole Building" and ar_ in ("Guest Rooms", "Guest Bathrooms"):
            E[f"G{r}"] = f'="All "&{QRR}!$B${RR_LAST+1}&" rooms"'
    for c in range(1, 21):
        cell = E.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    for c in "IJMOP": E[f"{c}{r}"].number_format = RO
    for c in "HKLNT": E[f"{c}{r}"].number_format = PCT
    for c in "BDEFGHLRS": E[f"{c}{r}"].fill = INPUT
    for c in "ACIJKMNOPT": E[f"{c}{r}"].fill = CALC
    if linked: E[f"L{r}"].fill = LINKFILL
    if i < len(BD_ROWS):
        for c in "BDEFH": E[f"{c}{r}"].font = f(c="0000FF")
    E[f"A{r}"].alignment = CT
tE = BD_LAST + 1
E[f"A{tE}"] = "TOTAL"; E.merge_cells(f"A{tE}:G{tE}")
for c in "IJMOP": E[f"{c}{tE}"] = f"=SUM({c}{BD_FIRST}:{c}{BD_LAST})"; E[f"{c}{tE}"].number_format = RO
for c in range(1, 21):
    E.cell(row=tE, column=c).font = f(True); E.cell(row=tE, column=c).border = Border(top=Side(style="medium"), bottom=Side(style="double"))
for k, (ci, n, cols_) in {"fl": (1, len(FLOORS), "E"), "ar": (2, len(AREAS), "F"), "ct": (3, len(CATS), "D")}.items():
    d_ = DataValidation(type="list", formula1=lref(ci, n), allow_blank=True); E.add_data_validation(d_)
    d_.add(f"{cols_}{BD_FIRST}:{cols_}{BD_LAST}")
pc = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
pc.error = "Enter a percentage between 0% and 100%"; E.add_data_validation(pc)
pc.add(f"L{BD_FIRST}:L{BD_LAST}"); pc.add(f"H{BD_FIRST}:H{BD_LAST}")
E.conditional_formatting.add(f"N{BD_FIRST}:N{BD_LAST}", FormulaRule(formula=[f'AND(ISNUMBER(N{BD_FIRST}),N{BD_FIRST}>1)'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
E.freeze_panes = f"H{BD_FIRST}"
E.auto_filter.ref = f"A5:T{BD_LAST}"
dvt = DataValidation(type="list", formula1=AVG_COLS, allow_blank=True)
E.add_data_validation(dvt); dvt.add(f"S{BD_FIRST}:S{BD_LAST}")

# =====================================================================
# ROOM REGISTER (rooms per floor, common areas, averages per trade)
# =====================================================================
RRs = wb.create_sheet(RRN)
title(RRs, "ROOM & COMMON AREA REGISTER  -  spaces tracked, and average progress by floor / space group / trade",
      "Default: 10 guest rooms per floor on 1F-6F (101-110 ... 601-610 = 60 rooms), from the 60 WPC bathroom doors in item A-12 - CONFIRM ON SITE. "
      "Common areas: GF lobby, GF corridor, one corridor per floor 1F-6F (7F corridor off), restaurant and kitchen (GF), spa, gym and cafeteria (Separate Location - relocated by owner, no floor in contract) and main staircase. Change counts / include flags here; the tracker and breakdown update automatically.",
      L(4 + len(TRADES)))
for ci, (h, w) in enumerate([("Floor", 16), ("No. of Guest Rooms (input)", 12), ("First Room No. (input)", 14),
                             ("Last Room No.", 30), ("Remarks", 12)], 1):
    c = RRs.cell(row=4, column=ci, value=h); c.font = f(True, 8, "FFFFFF"); c.fill = fill(HDR); c.alignment = CT; c.border = BD
    RRs.column_dimensions[L(ci)].width = w
RRs.row_dimensions[4].height = 30
for i, fl in enumerate(RFLOORS):
    r = RR_FIRST + i
    RRs[f"A{r}"] = fl; RRs[f"B{r}"] = RCOUNT[fl]; RRs[f"C{r}"] = int(fl[0]) * 100 + 1
    RRs[f"D{r}"] = f'=IF(B{r}>0,C{r}+B{r}-1,"")'
    RRs[f"E{r}"] = "Assumed - confirm" if RCOUNT[fl] else "None assumed"
    for c in "ABCDE":
        RRs[f"{c}{r}"].border = BD; RRs[f"{c}{r}"].font = f()
    for c in "BC": RRs[f"{c}{r}"].fill = INPUT; RRs[f"{c}{r}"].font = f(c="0000FF")
    RRs[f"D{r}"].fill = CALC
RRs[f"A{RR_LAST+1}"] = "TOTAL ROOMS"; RRs[f"B{RR_LAST+1}"] = f"=SUM(B{RR_FIRST}:B{RR_LAST})"
RRs[f"A{RR_LAST+1}"].font = f(True); RRs[f"B{RR_LAST+1}"].font = f(True)
cnt = DataValidation(type="whole", operator="between", formula1="0", formula2=str(SLOTS), allow_blank=False)
cnt.error = f"0 to {SLOTS} rooms per floor (tracker has {SLOTS} slots per floor)"; RRs.add_data_validation(cnt)
cnt.add(f"B{RR_FIRST}:B{RR_LAST}")
# common areas register
RRs[f"A{CA_HDR-1}"] = "COMMON AREAS TRACKED (corridors, lobby, restaurant, stairs, kitchen, spa, gym, cafeteria)"; RRs[f"A{CA_HDR-1}"].font = f(True, 10)
for ci, h in enumerate(["Space ID", "Floor", "Type", "Description", "Include (1 = yes)"], 1):
    c = RRs.cell(row=CA_HDR, column=ci, value=h); c.font = f(True, 8, "FFFFFF"); c.fill = fill(HDR); c.alignment = CT; c.border = BD
for i, (sid, fl, ty, desc, inc) in enumerate(COMMON):
    r = CA_FIRST + i
    for c, v in zip("ABCDE", (sid or None, fl or None, ty or None, desc, inc)):
        RRs[f"{c}{r}"] = v; RRs[f"{c}{r}"].border = BD; RRs[f"{c}{r}"].fill = INPUT
        RRs[f"{c}{r}"].font = f(c="0000FF" if sid else "000000")
ty_dv = DataValidation(type="list", formula1='"Corridor,Lobby,Restaurant,Stairs,Kitchen,Spa,Gym,Cafeteria"', allow_blank=True); RRs.add_data_validation(ty_dv)
ty_dv.add(f"C{CA_FIRST}:C{CA_LAST}")
fl_dv = DataValidation(type="list", formula1='"' + ",".join(AFLOORS + ["All floors", "Separate Location", "TBC"]) + '"', allow_blank=True); RRs.add_data_validation(fl_dv)
fl_dv.add(f"B{CA_FIRST}:B{CA_LAST}")
inc_dv = DataValidation(type="list", formula1='"1,0"', allow_blank=False); RRs.add_data_validation(inc_dv)
inc_dv.add(f"E{CA_FIRST}:E{CA_LAST}")
# averages table: key | floor | group | trades... | all trades
RRs[f"A{AV_HDR-1}"] = "AVERAGE % COMPLETE BY FLOOR / SPACE GROUP / TRADE  (blank = 0%; 'n/a' cells excluded).  Floor = rooms + corridor + lobby on that floor"
RRs[f"A{AV_HDR-1}"].font = f(True, 10)
for ci, h in enumerate(["Key", "Floor", "Group"] + TRADES + ["All Trades"], 1):
    c = RRs.cell(row=AV_HDR, column=ci, value=h); c.font = f(True, 8, "FFFFFF"); c.fill = fill(HDR); c.alignment = CT; c.border = BD
    if ci > 5: RRs.column_dimensions[L(ci)].width = 12
RRs.row_dimensions[AV_HDR].height = 44
for i, (fl, g) in enumerate(AV_KEYS):
    r = AV_FIRST + i
    RRs[f"A{r}"] = f"{fl}|{g}"; RRs[f"B{r}"] = fl; RRs[f"C{r}"] = g
    for c in "ABC": RRs[f"{c}{r}"].border = BD; RRs[f"{c}{r}"].font = f(s=8)
    crit = [f'{rt("C")},1']
    if fl != "Whole Building": crit.append(f'{rt("A")},"{fl}"')
    # "Floor" = rooms + corridor + lobby only (restaurant / kitchen etc. on that floor are tracked in their own groups)
    if g != "Floor": crit.append(f'{rt("B")},"{GTYPE[g]}"')
    elif fl != "Whole Building": crit.append(f'{rt("B")},{{"Room","Corridor","Lobby"}}')
    cr = ",".join(crit)
    for j in range(len(TRADES)):
        tc = L(TC0 + j)
        den = f'SUM(COUNTIFS({cr},{rt(tc)},"<>n/a"))'
        fm = f'=IF({den}>0,SUM(SUMIFS({rt(tc)},{cr}))/{den},"")'
        c = RRs.cell(row=r, column=4 + j, value=fm); c.number_format = PCT; c.border = BD; c.fill = CALC; c.font = f(s=8)
    c = RRs.cell(row=r, column=4 + len(TRADES))
    c.value = f'=IF(COUNT(D{r}:{L(3+len(TRADES))}{r})>0,AVERAGE(D{r}:{L(3+len(TRADES))}{r}),"")'
    c.number_format = PCT; c.border = BD; c.fill = CALC; c.font = f(True, 8)
RRs.conditional_formatting.add(f"D{AV_FIRST}:{L(4+len(TRADES))}{AV_LAST}",
    FormulaRule(formula=[f'AND(ISNUMBER(D{AV_FIRST}),D{AV_FIRST}>=1)'], fill=fill("C6EFCE"), font=Font(color="006100")))
RRs.freeze_panes = "A5"
setup(RRs)

# =====================================================================
# ROOM TRACKER (one row per room / common area, cumulative % per trade)
# =====================================================================
RTs = wb.create_sheet(RTN)
title(RTs, "ROOM & COMMON AREA PROGRESS TRACKER  -  cumulative % complete per space and trade (site inspection)",
      "Enter the CUMULATIVE % complete to date per space & trade (yellow). Guest rooms first (by floor), then corridors and lobby at the bottom. "
      "Grey rows = unused slots (ignored). 'n/a' = trade does not apply to that space (excluded from averages) - type 'n/a' to exclude, or a % to include. "
      "Averages feed the green current % on the Floor-Room Breakdown (AC is owner's scope - information only).", L(TCL + 4))
hT = [("Floor", 7), ("Type", 9), ("Active (1 = in use)", 7), ("Room No. / Space ID", 10)] + [(t, 10) for t in TRADES] + \
     [("Overall % (applicable trades)", 10), ("Status", 13), ("Inspected by / Date", 15), ("Snags / Remarks", 28)]
headers(RTs, 5, hT)
OC, SC = L(TCL + 1), L(TCL + 2)
FT, LT = L(TC0), L(TCL)
def tracker_row(r, kind):
    RTs[f"{OC}{r}"] = f'=IF(C{r}=1,SUM({FT}{r}:{LT}{r})/MAX(1,{len(TRADES)}-COUNTIF({FT}{r}:{LT}{r},"n/a")),"")'
    RTs[f"{SC}{r}"] = (f'=IF(C{r}<>1,"",IF(COUNT({FT}{r}:{LT}{r})=0,"Not inspected",'
                       f'IF({OC}{r}>=1,"Complete",IF({OC}{r}>0,"In progress","Not started"))))')
    for c in range(1, TCL + 5):
        cell = RTs.cell(row=r, column=c); cell.border = BD; cell.font = f()
    for j, t in enumerate(TRADES):
        cc = RTs.cell(row=r, column=TC0 + j); cc.number_format = PCT; cc.alignment = CT
        if kind and t in NA.get(kind, ()):
            cc.value = "n/a"; cc.font = f(c="808080", i=True)
        else:
            cc.fill = INPUT
    for c in ("A", "B", "C", "D", OC, SC):
        RTs[f"{c}{r}"].fill = CALC
    RTs[f"{OC}{r}"].number_format = PCT
    RTs[f"D{r}"].font = f(True); RTs[f"D{r}"].alignment = CT; RTs[f"C{r}"].alignment = CT
r = RT_FIRST
for fl in RFLOORS:
    for slot in range(1, SLOTS + 1):
        RTs[f"A{r}"] = fl; RTs[f"B{r}"] = "Room"
        RTs[f"C{r}"] = f'=IF({slot}<=INDEX({rr("B")},MATCH(A{r},{rr("A")},0)),1,0)'
        RTs[f"D{r}"] = f'=IF(C{r}=1,INDEX({rr("C")},MATCH(A{r},{rr("A")},0))+{slot - 1},"")'
        tracker_row(r, "Room")
        r += 1
for i, (sid, fl, ty, desc, inc) in enumerate(COMMON):
    reg = CA_FIRST + i
    RTs[f"A{r}"] = f'=IF({QRR}!B{reg}="","",{QRR}!B{reg})'
    RTs[f"B{r}"] = f'=IF({QRR}!C{reg}="","",{QRR}!C{reg})'
    RTs[f"C{r}"] = f'=IF(AND({QRR}!A{reg}<>"",N({QRR}!E{reg})=1),1,0)'
    RTs[f"D{r}"] = f'=IF(C{r}=1,{QRR}!A{reg},"")'
    tracker_row(r, ty if sid else None)
    RTs[f"{L(TCL+4)}{r}"] = desc if sid else None
    r += 1
for c in range(1, TCL + 5):   # separator line above common areas
    RTs.cell(row=RT_ROOM_LAST + 1, column=c).border = Border(left=thin, right=thin, bottom=thin, top=Side(style="thick", color="1F3864"))
lastcolT = L(TCL + 4)
RTs.conditional_formatting.add(f"A{RT_FIRST}:{lastcolT}{RT_LAST}",
    FormulaRule(formula=[f"$C{RT_FIRST}=0"], fill=fill("BFBFBF"), font=Font(color="808080")))
RTs.conditional_formatting.add(f"{SC}{RT_FIRST}:{SC}{RT_LAST}",
    FormulaRule(formula=[f'{SC}{RT_FIRST}="Complete"'], fill=fill("C6EFCE"), font=Font(color="006100")))
RTs.conditional_formatting.add(f"{FT}{RT_FIRST}:{LT}{RT_LAST}",
    FormulaRule(formula=[f'{FT}{RT_FIRST}="n/a"'], fill=fill("EDEDED"), font=Font(color="808080")))
pt = DataValidation(type="custom", allow_blank=True,
                    formula1=f'OR({FT}{RT_FIRST}="n/a",AND(ISNUMBER({FT}{RT_FIRST}),{FT}{RT_FIRST}>=0,{FT}{RT_FIRST}<=1))')
pt.error = "Enter cumulative % complete (0%-100%) or n/a"; RTs.add_data_validation(pt)
pt.add(f"{FT}{RT_FIRST}:{LT}{RT_LAST}")
RTs.freeze_panes = f"{FT}{RT_FIRST}"
RTs.auto_filter.ref = f"A5:{lastcolT}{RT_LAST}"
setup(RTs)
RRs.sheet_properties.tabColor = "00B050"; RTs.sheet_properties.tabColor = "00B050"
setup(E)

# =====================================================================
# FLOOR SUMMARY  &  CATEGORY SUMMARY
# =====================================================================
def summary_sheet(name, ttl, key_col, keys, keyhdr):
    W = wb.create_sheet(name)
    title(W, ttl, "All figures roll up from the Floor-Room Breakdown sheet. % complete uses only lines with a value "
          "(Part A items need a contract value). 'Previous on un-valued items' = contractor's stated paid amounts where no contract value is entered yet.", "J")
    hh = [(keyhdr, 40), ("No. of Lines", 8), ("Value (RO)", 13), ("Previous (RO)", 13), ("Current this Period (RO)", 13),
          ("Cumulative to Date (RO)", 13), ("% Complete to Date", 10), ("Balance to Complete (RO)", 13),
          ("Previous on Un-valued Items (RO)", 13), ("Share of Total Value", 9)]
    headers(W, 4, hh)
    for i, k in enumerate(keys):
        r = 5 + i
        W[f"A{r}"] = k
        crit = f"{bd(key_col)},$A{r}"
        W[f"B{r}"] = f"=COUNTIFS({crit})"
        W[f"C{r}"] = f"=SUMIFS({bd('I')},{crit})"
        W[f"D{r}"] = f"=SUMIFS({bd('J')},{crit})"
        W[f"E{r}"] = f"=SUMIFS({bd('M')},{crit})"
        W[f"F{r}"] = f"=SUMIFS({bd('O')},{crit})"
        W[f"G{r}"] = f'=IF(C{r}>0,SUMIFS({bd("O")},{crit},{bd("I")},">0")/C{r},"")'
        W[f"H{r}"] = f"=SUMIFS({bd('P')},{crit})"
        W[f"I{r}"] = f'=SUMIFS({bd("J")},{crit},{bd("I")},0)'
        W[f"J{r}"] = f'=IF($C${5+len(keys)}>0,C{r}/$C${5+len(keys)},"")'
        for c in "ABCDEFGHIJ":
            W[f"{c}{r}"].border = BD; W[f"{c}{r}"].font = f()
            W[f"{c}{r}"].number_format = PCT if c in "GJ" else ('0;-0;"-"' if c == "B" else RO)
            if c != "A": W[f"{c}{r}"].fill = CALC
    t = 5 + len(keys)
    W[f"A{t}"] = "TOTAL"
    for c in "BCDEFHI": W[f"{c}{t}"] = f"=SUM({c}5:{c}{t-1})"
    W[f"G{t}"] = f'=IF(C{t}>0,SUMIFS({bd("O")},{bd("I")},">0")/C{t},"")'
    W[f"J{t}"] = f'=IF(C{t}>0,1,"")'
    for c in "ABCDEFGHIJ":
        W[f"{c}{t}"].font = f(True); W[f"{c}{t}"].border = Border(top=Side(style="medium"), bottom=Side(style="double"))
        W[f"{c}{t}"].number_format = PCT if c in "GJ" else ('0' if c == "B" else RO)
    W.conditional_formatting.add(f"G5:G{t-1}", FormulaRule(formula=['AND(ISNUMBER(G5),G5>=1)'], fill=fill("C6EFCE"), font=Font(color="006100")))
    return W, t

FSM, tF = summary_sheet("Floor Summary", "FLOOR-WISE VALUATION SUMMARY", "E", FLOORS, "Floor")
# Floor x Category matrix and Floor x Area matrix (cumulative amount + % complete)
def matrix(W, start, rowkeys, rowcol, colkeys, colcol, ttl):
    W[f"A{start}"] = ttl; W[f"A{start}"].font = f(True, 10)
    hr = start + 1
    W.cell(row=hr, column=1, value="Floor \\ " + ("Category" if colcol == "D" else "Area")).font = f(True, 8, "FFFFFF")
    W.cell(row=hr, column=1).fill = fill(HDR)
    for j, ck in enumerate(colkeys):
        c = W.cell(row=hr, column=2 + j, value=ck); c.font = f(True, 7, "FFFFFF"); c.fill = fill(HDR); c.alignment = CT; c.border = BD
    c = W.cell(row=hr, column=2 + len(colkeys), value="Total"); c.font = f(True, 8, "FFFFFF"); c.fill = fill(HDR); c.border = BD
    W.row_dimensions[hr].height = 60
    for i, rk in enumerate(rowkeys):
        r = hr + 1 + i
        W.cell(row=r, column=1, value=rk).font = f(True); W.cell(row=r, column=1).border = BD
        for j, ck in enumerate(colkeys):
            cc = W.cell(row=r, column=2 + j)
            cc.value = f'=SUMIFS({bd("O")},{bd(rowcol)},$A{r},{bd(colcol)},{L(2+j)}${hr})'
            cc.number_format = RO; cc.font = f(s=8); cc.border = BD; cc.fill = CALC
        tc = W.cell(row=r, column=2 + len(colkeys)); tc.value = f"=SUM(B{r}:{L(1+len(colkeys))}{r})"
        tc.number_format = RO; tc.font = f(True, 8); tc.border = BD
    tr = hr + 1 + len(rowkeys)
    W.cell(row=tr, column=1, value="Total").font = f(True)
    for j in range(len(colkeys) + 1):
        cl = L(2 + j); cc = W.cell(row=tr, column=2 + j); cc.value = f"=SUM({cl}{hr+1}:{cl}{tr-1})"
        cc.number_format = RO; cc.font = f(True, 8); cc.border = Border(top=Side(style="medium"), bottom=Side(style="double"))
    return tr
m1 = matrix(FSM, tF + 3, FLOORS, "E", CATS, "D", "CUMULATIVE AMOUNT TO DATE (RO) - FLOOR x CATEGORY")
m2 = matrix(FSM, m1 + 3, FLOORS, "E", AREAS, "F", "CUMULATIVE AMOUNT TO DATE (RO) - FLOOR x AREA / ROOM TYPE")
for j in range(2, 2 + max(len(CATS), len(AREAS)) + 1):
    if FSM.column_dimensions[L(j)].width is None or FSM.column_dimensions[L(j)].width < 12:
        FSM.column_dimensions[L(j)].width = 12
FSM.freeze_panes = "B5"; setup(FSM)

CSM, tC = summary_sheet("Category Summary", "CATEGORY-WISE (TRADE) VALUATION SUMMARY", "D", CATS, "Category")
setup(CSM)
ASM, tAr = summary_sheet("Area Summary", "AREA / ROOM-TYPE VALUATION SUMMARY", "F", AREAS, "Area / Room Type")
setup(ASM)

# reconciliation on Summary
S["B31"] = "Check: Floor-Room Breakdown cumulative = Parts A + B cumulative"
S["C31"] = f"={QBD}!O{tE}"; S["D31"] = '=IF(ROUND(C31-F14,3)=0,"OK - reconciles","DIFFERENCE - check allocations = 100%")'
S["C31"].number_format = RO; S["B31"].font = f(i=True, s=8); S["D31"].font = f(i=True, s=8, c="C00000")

for ws, col in ((S, NAVY), (A, "548235"), (B, "C65911"), (Cs, "7030A0"), (D, "C00000")):
    ws.sheet_properties.tabColor = col
FSM.sheet_properties.tabColor = "0070C0"; CSM.sheet_properties.tabColor = "0070C0"; ASM.sheet_properties.tabColor = "0070C0"
E.sheet_properties.tabColor = "FFC000"
order = ["Summary", "Floor Summary", "Category Summary", "Area Summary", BDN, RTN, RRN, "A-Works Executed", "B-Variations", "C-Programme", "D-EOT Claim", "Lists"]
wb._sheets = [wb[n] for n in order]
wb.save(OUT); print("saved", OUT)
