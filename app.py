from flask import Flask, request, jsonify, send_file, render_template
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
import io

app = Flask(__name__)

CLASSES = ["LKG","UKG","1st","2nd","3rd","4th","5th",
           "6th","7th","8th","9th","10th","11th","12th"]

def fl(h): return PatternFill("solid", start_color=h, end_color=h)
def aln(h="center", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def generate_excel(data):
    teachers    = data["teachers"]
    school_name = data.get("schoolName", "School")
    start_time  = data.get("startTime", "08:00 AM")
    periods     = int(data.get("periods", 8))
    period_min  = int(data.get("periodMin", 45))
    lunch_after = int(data.get("lunchAfter", 4))
    lunch_min   = int(data.get("lunchMin", 15))
    max_subj    = int(data.get("maxSubjects", 5))

    MAX_T      = max(30, len(teachers) + 10)
    TOTAL_COLS = 2 + len(CLASSES)
    lc         = get_column_letter(TOTAL_COLS)
    allowed_col     = max_subj + 2
    class_col_start = max_subj + 3

    wb   = Workbook()
    thin = Side(style="thin", color="BFBFBF")
    brd  = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── SHEET 1: Teachers_Data ──────────────────────────────────────────
    td = wb.active
    td.title = "Teachers_Data"

    headers = (["Teacher Name"] +
               [f"Subject {i}" for i in range(1, max_subj+1)] +
               ["Allowed Classes (auto)"] + CLASSES)

    for ci, h in enumerate(headers, 1):
        c = td.cell(row=1, column=ci, value=h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = fl("1F4E79"); c.alignment = aln(wrap=True); c.border = brd

    instr = (["← Teacher naam"] +
             [f"← Subject {i}" for i in range(1, max_subj+1)] +
             ["← Auto banta hai"] + ["Y/N"] * len(CLASSES))
    for ci, msg in enumerate(instr, 1):
        c = td.cell(row=2, column=ci, value=msg)
        c.font = Font(name="Arial", italic=True, size=8, color="595959")
        c.fill = fl("FFF2CC"); c.alignment = aln("left", wrap=True); c.border = brd
    td.row_dimensions[2].height = 24

    def allowed_formula(row):
        parts = []
        for ci2, cls in enumerate(CLASSES, class_col_start):
            col_l = get_column_letter(ci2)
            parts.append(f'IF({col_l}{row}="Y","{cls}","")')
        return '=IFERROR(TEXTJOIN(", ",TRUE,' + ','.join(parts) + '),"—")'

    for i, t in enumerate(teachers, 3):
        bg = fl("EBF3FB") if i % 2 == 1 else fl("FFFFFF")
        c = td.cell(row=i, column=1, value=t["name"])
        c.font = Font(name="Arial", bold=True, size=10)
        c.fill = bg; c.alignment = aln("left"); c.border = brd

        subjs = t.get("subjects", [])
        for si in range(max_subj):
            c = td.cell(row=i, column=2+si, value=subjs[si] if si < len(subjs) else "")
            c.font = Font(name="Arial", size=10, color="375623")
            c.fill = bg; c.alignment = aln("left"); c.border = brd

        c = td.cell(row=i, column=allowed_col, value=allowed_formula(i))
        c.font = Font(name="Arial", size=9, italic=True, color="1F4E79")
        c.fill = fl("E8F4FD"); c.alignment = aln("left", wrap=True); c.border = brd

        allowed_cls = t.get("classes", [])
        for ci2, cls in enumerate(CLASSES, class_col_start):
            val = "Y" if cls in allowed_cls else ""
            c = td.cell(row=i, column=ci2, value=val)
            c.font = Font(name="Arial", bold=True, size=11,
                          color="375623" if val == "Y" else "BFBFBF")
            c.fill = fl("E2EFDA") if val == "Y" else bg
            c.alignment = aln(); c.border = brd
        td.row_dimensions[i].height = 22

    for i in range(len(teachers)+3, MAX_T+3):
        for ci2 in range(1, len(headers)+1):
            c = td.cell(row=i, column=ci2, value="")
            c.fill = fl("F5F5F5"); c.border = brd
        td.cell(row=i, column=allowed_col, value=allowed_formula(i))
        td.cell(row=i, column=allowed_col).font = Font(name="Arial",size=9,italic=True,color="1F4E79")
        td.cell(row=i, column=allowed_col).fill = fl("E8F4FD")
        td.cell(row=i, column=allowed_col).alignment = aln("left", wrap=True)
        td.cell(row=i, column=allowed_col).border = brd
        td.row_dimensions[i].height = 22

    td.column_dimensions["A"].width = 22
    for ci2 in range(2, max_subj+2):
        td.column_dimensions[get_column_letter(ci2)].width = 20
    td.column_dimensions[get_column_letter(allowed_col)].width = 38
    for ci2 in range(class_col_start, class_col_start+len(CLASSES)):
        td.column_dimensions[get_column_letter(ci2)].width = 6
    td.row_dimensions[1].height = 28
    td.freeze_panes = "A3"

    for i in range(3, MAX_T+3):
        b_col = "B"
        e_col = get_column_letter(max_subj+1)
        ref   = f"Teachers_Data!${b_col}${i}:${e_col}${i}"
        wb.defined_names[f"T_{i}"] = DefinedName(name=f"T_{i}", attr_text=ref)

    # ── SHEET 2: ClassLists (hidden) ────────────────────────────────────
    cl = wb.create_sheet("ClassLists")
    cl.sheet_state = "hidden"
    for ci, cls in enumerate(CLASSES, 1):
        col_l = get_column_letter(ci)
        cls_col_letter = get_column_letter(class_col_start + ci - 1)
        c = cl.cell(row=1, column=ci, value=cls)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = fl("2E75B6"); c.alignment = aln(); c.border = brd
        for ri in range(3, MAX_T+3):
            list_row = ri - 1
            formula  = (f'=IF(Teachers_Data!${cls_col_letter}${ri}="Y",'
                        f'Teachers_Data!$A${ri},"")')
            c2 = cl.cell(row=list_row, column=ci, value=formula)
            c2.font = Font(name="Arial", size=9); c2.border = brd
        safe = cls.replace(" ","_").replace("&","and")
        ref  = f"ClassLists!${col_l}$2:${col_l}${MAX_T+1}"
        wb.defined_names[f"Class_{safe}"] = DefinedName(name=f"Class_{safe}", attr_text=ref)

    # ── SHEET 3: Master_Timetable ────────────────────────────────────────
    mt = wb.create_sheet("Master_Timetable")
    PERIOD_COLORS = [
        ("D6E4F0","DDEEFF"),("E2EFDA","ECF6E4"),("FFF2CC","FFF8DC"),("F4E6F7","F9EEFF"),
        ("FCE4D6","FEF0E7"),("D6E4F0","DDEEFF"),("E2EFDA","ECF6E4"),("FFF2CC","FFF8DC"),
        ("F4E6F7","F9EEFF"),("FCE4D6","FEF0E7"),("D6E4F0","DDEEFF"),("E2EFDA","ECF6E4"),
    ]
    PERIOD_FC = ["1F4E79","375623","7F6000","5B2C6F","8B3A0C","1F4E79","375623","7F6000","5B2C6F","8B3A0C","1F4E79","375623"]

    mt.merge_cells(f"A1:{lc}1")
    mt["A1"].value     = f"🏫  {school_name}  🏫"
    mt["A1"].font      = Font(name="Arial", bold=True, size=20, color="FFFFFF")
    mt["A1"].fill      = fl("1A3A5C")
    mt["A1"].alignment = aln()
    mt.row_dimensions[1].height = 44

    mt["A2"].value = "School Start Time →"
    mt["A2"].font  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    mt["A2"].fill  = fl("2E75B6"); mt["A2"].alignment = aln(); mt["A2"].border = brd
    mt["B2"].value        = start_time
    mt["B2"].font         = Font(name="Arial", bold=True, color="7F6000", size=11)
    mt["B2"].fill         = fl("FFF2CC"); mt["B2"].alignment = aln()
    mt["B2"].number_format = "HH:MM AM/PM"; mt["B2"].border = brd
    for ci in range(3, TOTAL_COLS+1):
        c = mt.cell(row=2, column=ci); c.fill = fl("EBF3FB"); c.border = brd
    mt.row_dimensions[2].height = 24

    for ci, h in enumerate(["Time From","Period"]+CLASSES, 1):
        c = mt.cell(row=3, column=ci, value=h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        c.fill = fl("1F4E79") if ci <= 2 else fl("2E75B6")
        c.alignment = aln(); c.border = brd
    mt.row_dimensions[3].height = 30

    current_row = 4
    period_info = []

    for p in range(1, periods+1):
        tr  = current_row
        sr  = current_row + 1
        tc1, tc2 = PERIOD_COLORS[(p-1) % len(PERIOD_COLORS)]
        fc  = PERIOD_FC[(p-1) % len(PERIOD_FC)]

        if p == 1:
            st_f = "=B2"
        elif p == lunch_after + 1:
            st_f = f"=A{period_info[-1][2]}+TIME(0,{lunch_min},0)"
        else:
            st_f = f"=A{period_info[-1][2]}"
        et_f = f"=A{tr}+TIME(0,{period_min},0)"

        a1 = mt.cell(row=tr, column=1, value=st_f)
        a1.number_format="HH:MM AM/PM"; a1.font=Font(name="Arial",bold=True,size=10,color=fc)
        a1.fill=fl(tc1); a1.alignment=aln(); a1.border=brd

        a2 = mt.cell(row=sr, column=1, value=et_f)
        a2.number_format="HH:MM AM/PM"; a2.font=Font(name="Arial",size=9,color="888888")
        a2.fill=fl(tc2); a2.alignment=aln(); a2.border=brd

        b1 = mt.cell(row=tr, column=2, value=f"P{p}  👤 Teacher")
        b1.font=Font(name="Arial",bold=True,size=9,color=fc)
        b1.fill=fl(tc1); b1.alignment=aln(); b1.border=brd

        b2 = mt.cell(row=sr, column=2, value=f"P{p}  📚 Subject")
        b2.font=Font(name="Arial",bold=True,size=8,color="375623")
        b2.fill=fl(tc2); b2.alignment=aln(); b2.border=brd

        mt.row_dimensions[tr].height = 22
        mt.row_dimensions[sr].height = 20

        for ci in range(3, 3+len(CLASSES)):
            tc_c = mt.cell(row=tr, column=ci)
            tc_c.fill=fl("FFFFFF"); tc_c.border=brd
            tc_c.font=Font(name="Arial",bold=True,size=10,color="1F4E79")
            tc_c.alignment=aln()
            sc_c = mt.cell(row=sr, column=ci)
            sc_c.fill=fl("E2EFDA"); sc_c.border=brd
            sc_c.font=Font(name="Arial",bold=True,size=10,color="375623")
            sc_c.alignment=aln()

        period_info.append((p, tr, sr))
        current_row = sr + 1

        if p == lunch_after:
            lr2 = current_row
            la  = mt.cell(row=lr2, column=1, value=f"=A{sr}")
            la.number_format="HH:MM AM/PM"
            la.font=Font(name="Arial",bold=True,size=10,color="7F3F00")
            la.fill=fl("FF9900"); la.alignment=aln(); la.border=brd
            lb  = mt.cell(row=lr2, column=2, value=f"=A{sr}+TIME(0,{lunch_min},0)")
            lb.number_format="HH:MM AM/PM"
            lb.font=Font(name="Arial",bold=True,size=10,color="7F3F00")
            lb.fill=fl("FF9900"); lb.alignment=aln(); lb.border=brd
            mt.merge_cells(f"C{lr2}:{lc}{lr2}")
            lc_c = mt.cell(row=lr2, column=3)
            lc_c.value     = f"🍽️   LUNCH BREAK  —  {lunch_min} Minutes   🍽️"
            lc_c.font      = Font(name="Arial",bold=True,size=13,color="7F3F00")
            lc_c.fill      = fl("FF9900"); lc_c.alignment=aln(); lc_c.border=brd
            mt.row_dimensions[lr2].height = 26
            current_row += 1

    teacher_rows = [tr for _,tr,_ in period_info]
    subject_rows = [sr for _,_,sr in period_info]

    for ci, cls in enumerate(CLASSES, 3):
        col_l = get_column_letter(ci)
        safe  = cls.replace(" ","_").replace("&","and")
        sqref = " ".join([f"{col_l}{tr}" for tr in teacher_rows])
        dv = DataValidation(
            type="list", formula1=f"Class_{safe}",
            allow_blank=True, showErrorMessage=True,
            errorStyle="stop", errorTitle="❌ Not Allowed",
            error=f"Yeh teacher is class ke liye allowed nahi hai!",
            showInputMessage=True,
            promptTitle=f"✅ {cls} — Allowed Teachers",
            prompt=f"Sirf {cls} ke liye allowed teachers dikhengen.",
            showDropDown=False,
        )
        dv.sqref = sqref
        mt.add_data_validation(dv)

    for ci in range(3, 3+len(CLASSES)):
        col_l = get_column_letter(ci)
        for p_idx, (p, tr, sr) in enumerate(period_info):
            indirect_f = (f'=INDIRECT("T_"&(MATCH({col_l}{tr},'
                          f'Teachers_Data!$A$3:$A${MAX_T+2},0)+2))')
            dv_s = DataValidation(
                type="list", formula1=indirect_f,
                allow_blank=True, showErrorMessage=True,
                errorStyle="warning", errorTitle="⚠️ Subject Check",
                error="Yeh subject is teacher ka nahi hai.",
                showInputMessage=True,
                promptTitle="📚 Subject Chunein",
                prompt="Upar select teacher ke subjects yahan dikhenge.",
                showDropDown=False,
            )
            dv_s.sqref = f"{col_l}{sr}"
            mt.add_data_validation(dv_s)

    for _, tr, _ in period_info:
        mt.conditional_formatting.add(
            f"C{tr}:{lc}{tr}",
            FormulaRule(
                formula=[f'=AND(C{tr}<>"",COUNTIF($C{tr}:${lc}{tr},C{tr})>1)'],
                fill=fl("FF9999"),
                font=Font(name="Arial", bold=True, color="9C0006", size=10),
            )
        )

    mt.column_dimensions["A"].width = 13
    mt.column_dimensions["B"].width = 14
    for ci in range(3, TOTAL_COLS+1):
        mt.column_dimensions[get_column_letter(ci)].width = 15
    mt.freeze_panes = "C4"

    # ── SHEET 4: Teacher_Summary ─────────────────────────────────────────
    ts = wb.create_sheet("Teacher_Summary")
    for ci,h in enumerate(["#","Teacher Name","Subjects","Allowed Classes","Periods Assigned","Free Periods","Status"],1):
        c=ts.cell(row=1,column=ci,value=h)
        c.font=Font(name="Arial",bold=True,color="FFFFFF",size=11)
        c.fill=fl("1F4E79"); c.alignment=aln(wrap=True); c.border=brd
    for ci,w in enumerate([5,22,40,42,16,14,18],1):
        ts.column_dimensions[get_column_letter(ci)].width=w
    ts.row_dimensions[1].height=36

    def count_f(nc):
        parts=[f"COUNTIF(Master_Timetable!C{tr}:{lc}{tr},{nc})" for _,tr,_ in period_info]
        return "=("+"+".join(parts)+")"
    def free_f(nc):
        parts=[f"(COUNTIF(Master_Timetable!C{tr}:{lc}{tr},{nc})=0)" for _,tr,_ in period_info]
        return "=SUMPRODUCT(1*("+"+".join(parts)+"))"

    for i in range(3, MAX_T+3):
        nc     = f"Teachers_Data!$A${i}"
        ts_row = i - 1
        bg     = fl("EBF3FB") if ts_row%2==0 else fl("FFFFFF")
        ts.cell(row=ts_row,column=1,value=ts_row-1).font=Font(name="Arial",size=10,bold=True,color="BFBFBF")
        c2=ts.cell(row=ts_row,column=2,value=f"=Teachers_Data!A{i}")
        c2.font=Font(name="Arial",bold=True,size=10)
        subj_parts=[f'IF(Teachers_Data!{get_column_letter(2+si)}{i}<>"",Teachers_Data!{get_column_letter(2+si)}{i},"")' for si in range(max_subj)]
        c3=ts.cell(row=ts_row,column=3,value=f'=IFERROR(TEXTJOIN(", ",TRUE,{",".join(subj_parts)}),"")')
        c3.font=Font(name="Arial",size=10,color="375623")
        c4=ts.cell(row=ts_row,column=4,value=f"=Teachers_Data!{get_column_letter(allowed_col)}{i}")
        c4.font=Font(name="Arial",size=9,color="595959")
        c5=ts.cell(row=ts_row,column=5,value=count_f(nc))
        c5.font=Font(name="Arial",bold=True,size=11,color="1F4E79"); c5.alignment=aln()
        c6=ts.cell(row=ts_row,column=6,value=free_f(nc))
        c6.font=Font(name="Arial",size=10,color="375623"); c6.alignment=aln()
        c7=ts.cell(row=ts_row,column=7,
            value=f'=IF(Teachers_Data!A{i}="","",IF(E{ts_row}=0,"🟢 Fully Free",IF(E{ts_row}>={periods}*0.75,"🔴 Very Busy",IF(E{ts_row}>={periods}*0.5,"🟡 Moderate","🟢 Light Load"))))')
        c7.font=Font(name="Arial",size=10); c7.alignment=aln()
        for col in range(1,8):
            ts.cell(row=ts_row,column=col).fill=bg
            ts.cell(row=ts_row,column=col).border=brd
        ts.row_dimensions[ts_row].height=22

    tot_row=MAX_T+2
    ts.cell(row=tot_row,column=2,value="TOTAL ASSIGNED PERIODS").font=Font(name="Arial",bold=True)
    ts.cell(row=tot_row,column=5,value=f"=SUM(E2:E{MAX_T+1})").font=Font(name="Arial",bold=True,size=12,color="C00000")
    ts.cell(row=tot_row,column=5).alignment=aln()
    for col in range(1,8):
        ts.cell(row=tot_row,column=col).fill=fl("FFF2CC")
        ts.cell(row=tot_row,column=col).border=brd
    ts.freeze_panes="A2"

    # ── SHEET 5: Free_Teachers (FIXED) ───────────────────────────────────
    ft = wb.create_sheet("Free_Teachers")
    for ci,h in enumerate(["Period","Start Time","End Time","Free Teachers","Busy Teachers","Free Teachers List"],1):
        c=ft.cell(row=1,column=ci,value=h)
        c.font=Font(name="Arial",bold=True,color="FFFFFF",size=11)
        c.fill=fl("1F4E79"); c.alignment=aln(wrap=True); c.border=brd
    for ci,w in enumerate([10,14,14,16,16,95],1):
        ft.column_dimensions[get_column_letter(ci)].width=w
    ft.row_dimensions[1].height=36

    t_range = f"Teachers_Data!$A$3:$A${MAX_T+2}"

    for p, tr, sr in period_info:
        row        = p + 1
        grid_range = f"Master_Timetable!C{tr}:{lc}{tr}"

        ft.cell(row=row,column=1,value=f"Period {p}").font=Font(name="Arial",bold=True,size=10)

        c2=ft.cell(row=row,column=2,value=f"=Master_Timetable!A{tr}")
        c2.number_format="HH:MM AM/PM"
        c2.font=Font(name="Arial",bold=True,size=10,color="1F4E79")

        c3=ft.cell(row=row,column=3,value=f"=Master_Timetable!A{sr}")
        c3.number_format="HH:MM AM/PM"
        c3.font=Font(name="Arial",size=10,color="888888")

        # Busy count — SUMPRODUCT (no array entry needed)
        busy_f = f"=SUMPRODUCT((COUNTIF({grid_range},{t_range})>0)*({t_range}<>\"\")*1)"
        c5=ft.cell(row=row,column=5,value=busy_f)
        c5.font=Font(name="Arial",bold=True,size=11,color="C00000")
        c5.alignment=aln()

        # Free count = total teachers - busy
        c4=ft.cell(row=row,column=4,value=f"=COUNTA({t_range})-E{row}")
        c4.font=Font(name="Arial",bold=True,size=11,color="375623")
        c4.alignment=aln()

        # Free teachers list — individual IF per teacher row (always works, no array entry needed)
        name_checks = []
        for ti in range(3, MAX_T+3):
            name_checks.append(
                f'IF(AND(Teachers_Data!$A${ti}<>"",'
                f'COUNTIF({grid_range},Teachers_Data!$A${ti})=0),'
                f'Teachers_Data!$A${ti},"")'
            )
        free_list_f = '=IFERROR(TEXTJOIN(", ",TRUE,' + ','.join(name_checks) + '),"—")'
        c6=ft.cell(row=row,column=6,value=free_list_f)
        c6.font=Font(name="Arial",size=10,color="375623")
        c6.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)

        bg=fl("EBF3FB") if row%2==0 else fl("FFFFFF")
        for col in range(1,7):
            ft.cell(row=row,column=col).fill=bg
            ft.cell(row=row,column=col).border=brd
        ft.row_dimensions[row].height=30

    ft.conditional_formatting.add(f"A2:F{periods+1}",
        FormulaRule(formula=["=$E2=0"],fill=fl("E2EFDA"),
                    font=Font(name="Arial",bold=True,color="375623",size=10)))
    ft.conditional_formatting.add(f"A2:F{periods+1}",
        FormulaRule(formula=["=$D2<=2"],fill=fl("FFE0E0"),
                    font=Font(name="Arial",color="9C0006",size=10)))
    ft.freeze_panes="A2"

    wb._sheets = [td, mt, ts, ft, cl]

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

@app.route("/")
@app.route("")
def index():
    return render_template("index.html")

@app.route("/generate", methods=["POST"])
def generate():
    data   = request.get_json()
    buf    = generate_excel(data)
    school = data.get("schoolName","Timetable").replace(" ","_")
    return send_file(buf, as_attachment=True,
                     download_name=f"{school}_Timetable.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
