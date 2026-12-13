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

# =====================================================================
# PART A - Works executed GF-6F (contractor statement 06/12/2026)
# =====================================================================
A = wb.active; A.title = "A-Works Executed"
title(A, "PART A  -  WORKS EXECUTED, GROUND TO 6TH FLOOR  (itemised: previous / current / cumulative)",
      "Source: contractor's statement 'بيان المبالغ المدفوعة للأعمال المنفذة - الطابق الأرضي الى الطابق السادس' dated 06/12/2026 (file 20261210181959.pdf), total 118,000 RO. "
      "The statement gives AMOUNTS ONLY - no contract / BOQ value per item. Enter the contract value (col D) and the site-verified current % (col G); the % columns then calculate. "
      "Yellow = consultant input.  Grey = formula.", "M")
hA = [("No.", 5), ("Description (Arabic, as submitted)", 34), ("Description (English)", 34),
      ("Contract / BOQ Value (RO)", 13), ("Previous - Paid to Date per Contractor (RO)", 14), ("Previous %", 9),
      ("Current % (this period, site-verified)", 11), ("Current Amount (RO)", 13), ("Cumulative % to Date", 10),
      ("Cumulative Amount to Date (RO)", 14), ("Balance to Complete (RO)", 13),
      ("Notes from submission / QS flags", 36), ("Consultant Comments", 26)]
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
    A[f"H{r}"] = f'=IF(D{r}>0,N(G{r})*D{r},0)'
    A[f"I{r}"] = f'=IF(D{r}>0,F{r}+N(G{r}),"")'
    A[f"J{r}"] = f"=E{r}+H{r}"
    A[f"K{r}"] = f'=IF(D{r}>0,D{r}-J{r},"")'
    for c in range(1, 14):
        cell = A.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    A[f"B{r}"].alignment = AR
    A[f"A{r}"].alignment = CT
    for c in "DEHJK": A[f"{c}{r}"].number_format = RO
    for c in "FGI": A[f"{c}{r}"].number_format = PCT
    for c in "DGM": A[f"{c}{r}"].fill = INPUT
    for c in "FHIJK": A[f"{c}{r}"].fill = CALC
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
A.conditional_formatting.add(f"I{r0}:I{lastA}", FormulaRule(formula=[f'AND(ISNUMBER(I{r0}),I{r0}>1)'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
dvp.error = "Enter a percentage between 0% and 100%"; A.add_data_validation(dvp); dvp.add(f"G{r0}:G{lastA}")
A.freeze_panes = "D5"; setup(A)

# =====================================================================
# PART B - Variations (contractor statement 21/11/2026)
# =====================================================================
B = wb.create_sheet("B-Variations")
title(B, "PART B  -  VARIATIONS & PRICE CHANGES  (itemised: previous / current / cumulative)",
      "Source: 'بيان الأعمال الإضافية والتغييرات السعرية - فندق مسقط سيتي' dated 21/11/2026, addressed to Mr Ali bin Sulaiman Al Shibli (file 20261210182019.pdf). "
      "Contractor's request this period = 27,820 RO. Handwritten review figures on the scan are shown in col P for reference only. "
      "Previously paid = claimed value - 'remaining' (المتبقي). Enter the assessed value (col G, pre-filled with the claimed owner share) and the site-verified current % (col J).", "R")
hB = [("No.", 5), ("Description (Arabic, as submitted)", 32), ("Description (English)", 36),
      ("Claimed Value (RO)", 11), ("Cost Borne By (per submission)", 13), ("Owner-Payable Value Claimed (RO)", 12),
      ("Consultant Assessed Value (RO)", 12), ("Previously Paid (RO)", 11), ("Previous %", 8),
      ("Current % (this period, site-verified)", 10), ("Current Amount (RO)", 11), ("Cumulative % to Date", 9),
      ("Cumulative Amount to Date (RO)", 12), ("Balance to Complete (RO)", 11),
      ("Contractor's Request this Period (RO)", 12), ("Handwritten Review Figure on Scan (RO)", 12),
      ("Variance: Certified - Requested (RO)", 12), ("Remarks / QS flags", 40)]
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
    B[f"K{r}"] = f'=IF(G{r}>0,N(J{r})*G{r},0)'
    B[f"L{r}"] = f'=IF(G{r}>0,I{r}+N(J{r}),"")'
    B[f"M{r}"] = f"=H{r}+K{r}"
    B[f"N{r}"] = f"=G{r}-M{r}"
    B[f"Q{r}"] = f"=K{r}-O{r}"
    for c in range(1, 19):
        cell = B.cell(row=r, column=c); cell.border = BD; cell.font = f(); cell.alignment = WR
    B[f"B{r}"].alignment = AR; B[f"A{r}"].alignment = CT; B[f"E{r}"].alignment = CT
    for c in "DFGHKMNOPQ": B[f"{c}{r}"].number_format = RO
    for c in "IJL": B[f"{c}{r}"].number_format = PCT
    for c in "GJ": B[f"{c}{r}"].fill = INPUT
    for c in "IKLMNQ": B[f"{c}{r}"].fill = CALC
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
B.conditional_formatting.add(f"L{r0B}:L{lastB}", FormulaRule(formula=[f'AND(ISNUMBER(L{r0B}),L{r0B}>1)'], fill=fill("FFC7CE"), font=Font(color="9C0006")))
dvp2 = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
dvp2.error = "Enter a percentage between 0% and 100%"; B.add_data_validation(dvp2); dvp2.add(f"J{r0B}:J{lastB}")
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

for ws, col in ((S, NAVY), (A, "548235"), (B, "C65911"), (Cs, "7030A0"), (D, "C00000")):
    ws.sheet_properties.tabColor = col
wb.save(OUT); print("saved", OUT)
