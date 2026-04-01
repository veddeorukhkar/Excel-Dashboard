"""
Habit Tracker Excel Generator
Recreates Habit_Tracker.xlsx with all three sheets:
  - MOCK DATA
  - HABIT TRACKER I
  - HABIT TRACKER II

Usage:
    python habit_tracker.py
    Outputs: Habit_Tracker.xlsx
"""

from openpyxl import Workbook
from openpyxl.utils import get_column_letter


# ── helpers ──────────────────────────────────────────────────────────────────

def col(n: int) -> str:
    """Return Excel column letter for 1-based column index."""
    return get_column_letter(n)


def set_cell(ws, coord: str, value):
    ws[coord] = value


# ── sheet builder ─────────────────────────────────────────────────────────────

def build_tracker_sheet(ws, year: int = 2024):
    """
    Populate a Habit Tracker sheet (HABIT TRACKER I or II layout).

    Layout overview (all in the same sheet):
      B2   : 'HABIT TRACKER'
      AP2  : 'OVERALL DAILY PROGRESS'
      AP4  : overall progress formula
      B5   : month label (concatenate)
      B9   : 'CALENDAR SETTINGS'
      B10  : 'Year'   D10: year
      B11  : 'Month'  D11: starting month name
      Month lookup table  BR9:BS20
      B14  : 'WEEKLY OVERVIEW'  weekly labels J14,Q14,X14,AE14,AL14
      AP14 : 'TOP 10 DAILY HABITS'
      B18  : 'GLOBAL PROGRESS'
      B21  : global completed formula
      B22  : global progress % formula
      B26  : 'COMPLETED'  row 26 daily COUNTIF formulas
      B27  : 'GOAL'       row 27 daily goal formulas
      B28  : 'LEFT'       row 28 left formulas
      B29  : 'WEEKLY PROGRESS'  weekly progress labels/formulas
      B33  : 'DAILY HABITS' header row
      Row 36: date sequence (J36..AN36)
      Rows 37-66: one row per habit (up to 30 habits)
      Row 67: daily totals (completed)
      Row 68: daily goals
      B69  : 'WEEKLY HABITS' section header
      Rows 73-87: weekly habits (up to 15)
    """

    # ── Title / header ────────────────────────────────────────────────────────
    ws["B2"] = "HABIT TRACKER"
    ws["AP2"] = "OVERALL DAILY PROGRESS"
    ws["AP4"] = '=IFERROR(BR33,"")'
    ws["B5"] = '=CONCATENATE("- ",D11," -")'

    # ── Calendar settings ─────────────────────────────────────────────────────
    ws["B9"] = "CALENDAR SETTINGS"
    ws["B10"] = "Year"
    ws["D10"] = year
    ws["B11"] = "Month"
    ws["D11"] = "November"   # default starting month (user can change)

    # Month lookup table  BR9:BS20
    months = [
        ("January", 1), ("February", 2), ("March", 3), ("April", 4),
        ("May", 5), ("June", 6), ("July", 7), ("August", 8),
        ("September", 9), ("October", 10), ("November", 11), ("December", 12),
    ]
    for i, (name, num) in enumerate(months):
        ws.cell(row=9 + i, column=70, value=name)   # col BR = 70
        ws.cell(row=9 + i, column=71, value=num)    # col BS = 71

    # Month number helper (BS26)
    ws["BS26"] = (
        '=IFS(D11="January",1,D11="February",2,D11="March",3,'
        'D11="April",4,D11="May",5,D11="June",6,D11="July",7,'
        'D11="August",8,D11="September",9,D11="October",10,'
        'D11="November",11,D11="December",12)'
    )

    # ── Weekly overview labels ────────────────────────────────────────────────
    ws["B14"] = "WEEKLY OVERVIEW"
    ws["J14"] = "WEEK 1"
    ws["Q14"] = "WEEK 2"
    ws["X14"] = "WEEK 3"
    ws["AE14"] = "WEEK 4"
    ws["AL14"] = "WEEK 5"
    ws["AP14"] = "TOP 10 DAILY HABITS"

    # ── Global progress ───────────────────────────────────────────────────────
    ws["B18"] = "GLOBAL PROGRESS"
    ws["B21"] = '=CONCATENATE(SUM(J26:AN26),"/",SUM(J27:AN27))'
    ws["B22"] = "=IFERROR(SUM(J26:AN26)/SUM(J27:AN27),0)"

    # Top 10 daily habits list (AP20:AQ29)
    for rank in range(1, 11):
        row = 19 + rank   # rows 20..29
        ws.cell(row=row, column=42, value=rank)   # AP
        r = 112 + rank    # CL113..CL122
        ws.cell(
            row=row, column=43,
            value=(
                f'=IF(CL{r}="","",CONCATENATE(CL{r}," - ",TEXT(CM{r},"##0%")))'
            )
        )

    # ── Daily habits section header row 33 ───────────────────────────────────
    ws["B33"] = "DAILY HABITS"
    ws["I33"] = "GOALS"
    ws["J33"] = "WEEK 1"
    ws["Q33"] = "WEEK 2"
    ws["X33"] = "WEEK 3"
    ws["AE33"] = "WEEK 4"
    ws["AL33"] = "WEEK 5"
    ws["AP33"] = "COMPLETED"
    ws["AQ33"] = "LEFT"
    ws["AR33"] = "PROGRESS"
    ws["AX33"] = "CURRENT STREAK"
    ws["AY33"] = "LONGEST STREAK"

    # Overall progress bar helper
    ws["BR33"] = "=BR34/BR36"
    ws["AR34"] = "=IFERROR(BR33,0)"
    ws["BQ34"] = "COMPLETED"
    ws["BR34"] = "=SUM(AP37:AP66)"
    ws["BQ35"] = "LEFT"
    ws["BR35"] = "=BR36-BR34"
    ws["BQ36"] = "Target"
    ws["BR36"] = "=SUM(I37:I66)"
    ws["AO35"] = "✔"

    # ── Progress bar data row 29 (50 steps from 0.02 to 1.00) ────────────────
    for step in range(1, 51):
        col_idx = 79 + step   # CD=82 → adjusted: CD=82; let's use col 82
        # CD=82, CE=83 … EA=131
        col_idx = 81 + step   # CD starts at col 82
        ws.cell(row=29, column=col_idx, value=round(step * 0.02, 2))

    for step in range(1, 51):
        col_idx = 81 + step
        ws.cell(
            row=30, column=col_idx,
            value=f"=IF($AR$34>={col(col_idx)}29,1,0)"
        )

    # ── Row 35: date display (mirrors row 36) ─────────────────────────────────
    for c in range(10, 40):  # J=10 .. AN=40
        letter = col(c)
        ws.cell(row=35, column=c, value=f"={letter}36")
        ws.cell(row=16, column=c, value=f"={letter}35")
        ws.cell(row=17, column=c, value=f"={letter}36")

    # ── Row 36: date sequence ─────────────────────────────────────────────────
    ws["J36"] = "=DATE($D$10,VLOOKUP($D$11,$BR$9:$BS$20,2,FALSE),1)"
    for c in range(11, 40):  # K=11 .. AN=40
        prev = col(c - 1)
        curr = col(c)
        ws.cell(
            row=36, column=c,
            value=(
                f'=IF({prev}36="","",IF(MONTH({prev}36+1)=MONTH($J$36),{prev}36+1,""))'
            )
        )

    # ── Rows 26-28: completed / goal / left per day ───────────────────────────
    ws["B26"] = "COMPLETED"
    ws["B27"] = "GOAL"
    ws["B28"] = "LEFT"

    # Columns J(10)..AK(37) — standard days
    for c in range(10, 38):
        letter = col(c)
        # EW for day-1 starts at col 153; each day is +1
        ew_col = col(152 + (c - 10))   # EW=153, EX=154 …
        ws[f"{letter}26"] = f"=COUNTIF({ew_col}37:{ew_col}66,TRUE)"
        ws[f"{letter}27"] = '=COUNTIF($B$37:$H$66,"*")'
        ws[f"{letter}28"] = f"={letter}27-{letter}26"

    # AL(38), AM(39), AN(40) — possible extra days
    for c, letter in [(38, "AL"), (39, "AM"), (40, "AN")]:
        ew_col = col(152 + (c - 10))
        ws[f"{letter}26"] = f'=IF({letter}36="","", COUNTIF({ew_col}37:{ew_col}66,TRUE))'
        ws[f"{letter}27"] = f'=IF({letter}26="","", COUNTIF($B$37:$H$66,"*"))'
        ws[f"{letter}28"] = f'=IF({letter}27="","",{letter}27-{letter}26)'

    # Progress % row 12
    for c in range(10, 40):
        letter = col(c)
        ws[f"{letter}12"] = f"=IFERROR({letter}26/{letter}27,0)"

    # Weekly progress rows 29-30
    ws["J29"] = '=CONCATENATE(SUM(J26:P26),"/",SUM(J27:P27))'
    ws["Q29"] = '=CONCATENATE(SUM(Q26:W26),"/",SUM(Q27:W27))'
    ws["X29"] = '=CONCATENATE(SUM(X26:AD26),"/",SUM(X27:AD27))'
    ws["AE29"] = '=CONCATENATE(SUM(AE26:AK26),"/",SUM(AE27:AK27))'
    ws["AL29"] = '=IF(AL27="","",CONCATENATE(SUM(AL26:AN26),"/",SUM(AL27:AN27)))'

    ws["J30"] = "=IFERROR(SUM(J26:P26)/SUM(J27:P27),0)"
    ws["Q30"] = "=IFERROR(SUM(Q26:W26)/SUM(Q27:W27),0)"
    ws["X30"] = "=IFERROR(SUM(X26:AD26)/SUM(X27:AD27),0)"
    ws["AE30"] = "=IFERROR(SUM(AE26:AK26)/SUM(AE27:AK27),0)"
    ws["AL30"] = '=IF(AL26="","",IFERROR(SUM(AL26:AN26)/SUM(AL27:AN27),0))'

    # ── Rows 37-66: daily habit rows ──────────────────────────────────────────
    for r in range(37, 67):
        # AP: completed count
        ws[f"AP{r}"] = f'=IF(I{r}="","", IF(B{r}="","", COUNTIF(EW{r}:GA{r},TRUE)))'
        # AQ: left
        ws[f"AQ{r}"] = f'=IF(I{r}="","", IF(B{r}="","",I{r}-AP{r}))'
        # AR: progress %
        ws[f"AR{r}"] = f'=IFERROR(IF(B{r}="","",AP{r}/I{r}),"")'
        # AX: current streak
        ws[f"AX{r}"] = f'=IF(I{r}="","", IF(B{r}="","", EQ{r - 1 if r > 37 else 36}))'
        # AY: longest streak
        ws[f"AY{r}"] = f'=IF(I{r}="","", IF(B{r}="","", MAX(CC{r}:DG{r})))'

        # EW..GA: checkbox-to-boolean (columns J..AN = cols 10..40)
        for day, c in enumerate(range(10, 40)):
            src_letter = col(c)
            bool_col = col(153 + day)   # EW=153
            ws.cell(
                row=r, column=153 + day,
                value=f"=IF({src_letter}{r}=$AO$35,TRUE,FALSE)"
            )

        # CC..DG: streak counters
        ws[f"CC{r}"] = f"=IF(EW{r}=TRUE,1,0)"
        streak_src = [
            ("EX", "CD"), ("EY", "CE"), ("EZ", "CF"), ("FA", "CG"),
            ("FB", "CH"), ("FC", "CI"), ("FD", "CJ"), ("FE", "CK"),
            ("FF", "CL"), ("FG", "CM"), ("FH", "CN"), ("FI", "CO"),
            ("FJ", "CP"), ("FK", "CQ"), ("FL", "CR"), ("FM", "CS"),
            ("FN", "CT"), ("FO", "CU"), ("FP", "CV"), ("FQ", "CW"),
            ("FR", "CX"), ("FS", "CY"), ("FT", "CZ"), ("FU", "DA"),
            ("FV", "DB"), ("FW", "DC"), ("FX", "DD"), ("FY", "DE"),
            ("FZ", "DF"), ("GA", "DG"),
        ]
        prev_streak_col = "CC"
        for checked_col, streak_col in streak_src:
            ws[f"{streak_col}{r}"] = (
                f"=IF({checked_col}{r}=TRUE,{prev_streak_col}{r}+1,0)"
            )
            prev_streak_col = streak_col

        # EQ: current streak lookup
        row_offset = r - 36   # row 37 → offset 1
        ws[f"EQ{r}"] = f"=IFERROR(HLOOKUP($DN$34,$DL$35:$EP$65,{row_offset + 1},FALSE),0)"
        ws[f"ER{r}"] = f"=SUM(DL{r}:EP{r})"

    # Row 35 special formulas (also needed for streak lookups)
    ws["DL34"] = "Date Today"
    ws["DN34"] = "=TODAY()"
    ws["CC34"] = "LONGEST STREAK"

    # ── Row 67-68: daily totals ───────────────────────────────────────────────
    for day, c in enumerate(range(10, 40)):
        letter = col(c)
        bool_col = col(153 + day)
        ws.cell(row=67, column=c, value=f"=COUNTIF({bool_col}37:{bool_col}66,TRUE)")
        ws.cell(row=68, column=c, value='=COUNTIF($B$37:$H$66,"*")')

    # ── Weekly habits section (rows 69, 73-87) ────────────────────────────────
    ws["B69"] = "WEEKLY HABITS"
    ws["I69"] = "GOALS"
    ws["J69"] = "WEEK 1"
    ws["Q69"] = "WEEK 2"
    ws["X69"] = "WEEK 3"
    ws["AE69"] = "WEEK 4"
    ws["AL69"] = "WEEK 5"
    ws["AP69"] = "COMPLETED"
    ws["AQ69"] = "LEFT"
    ws["AR69"] = "PROGRESS"

    ws["AR70"] = "=IFERROR(SUM(AP73:AP87)/SUM(AP73:AQ87),0)"

    # Progress bar scale row 70
    for step in range(1, 51):
        col_idx = 81 + step   # CD..EA
        ws.cell(row=70, column=col_idx, value=round(step * 0.02, 2))
    for step in range(1, 51):
        col_idx = 81 + step
        ws.cell(
            row=71, column=col_idx,
            value=f"=IF($AR$70>={col(col_idx)}70,1,0)"
        )

    ws["CC69"] = "Bar"
    ws["CD72"] = "TASK"
    ws["CF72"] = "%"

    for r in range(73, 88):
        num = r - 72
        ws.cell(row=r, column=1, value=num)   # col A: rank
        ws[f"AP{r}"] = f'=IF(I{r}="","", IF(B{r}="","", COUNTIF(EW{r}:GA{r},TRUE)))'
        ws[f"AQ{r}"] = f'=IF(I{r}="","", IF(B{r}="","",I{r}-AP{r}))'
        ws[f"AR{r}"] = f'=IFERROR(IF(B{r}="","",AP{r}/I{r}),"")'
        ws[f"AS{r}"] = (
            f'=IFERROR(IF(AR{r}="","",'
            f'SPARKLINE(AR{r},{{"charttype","bar";"max",1;"color1","#fad5be"}})),"")'
        )
        # Weekly: only check first day of each week
        ws[f"EW{r}"] = f"=IF(J{r}=$AO$35,TRUE,FALSE)"
        ws[f"FD{r}"] = f"=IF(Q{r}=$AO$35,TRUE,FALSE)"
        ws[f"FK{r}"] = f"=IF(X{r}=$AO$35,TRUE,FALSE)"
        ws[f"FR{r}"] = f"=IF(AE{r}=$AO$35,TRUE,FALSE)"
        ws[f"FY{r}"] = f"=IF(AL{r}=$AO$35,TRUE,FALSE)"

        # Ranking helpers CC..CL
        ws.cell(row=r, column=81, value=num)  # CC = col 81
        ws[f"CD{r}"] = f'=IF(B{r}="","",B{r})'
        ws[f"CF{r}"] = f"=AR{r}"
        ws[f"CG{r}"] = f'=IF(CD{r}="","", COUNTIF($CF$73:$CF$87,">="&CF{r}))'
        ws[f"CH{r}"] = f'=IF(CD{r}="","", COUNTIF($CG$73:CG{r},CG{r})-1)'
        ws[f"CI{r}"] = f'=IF(CG{r}="","",CG{r}-CH{r})'
        ws[f"CJ{r}"] = f"=CD{r}"
        ws[f"CK{r}"] = f"=IFERROR(VLOOKUP(CC{r},$CI$73:$CJ$87,2,FALSE),\"\")"
        ws[f"CL{r}"] = f"=IFERROR(VLOOKUP(CK{r},$CD$73:$CF$87,3,FALSE),\"\")"

    # ── Rows 32: safe-zero wrappers for chart data ────────────────────────────
    for c in range(10, 40):
        letter = col(c)
        ws[f"{letter}32"] = f'=IF({letter}26="",0,{letter}26)'


def build_mock_data_sheet(ws):
    """
    MOCK DATA sheet mirrors HABIT TRACKER I in structure
    but is used for sample/demo data. We replicate the same layout.
    """
    build_tracker_sheet(ws, year=2024)


# ── main ──────────────────────────────────────────────────────────────────────

def create_habit_tracker(output_path: str = "Habit_Tracker.xlsx"):
    wb = Workbook()

    # Remove default sheet
    default = wb.active
    wb.remove(default)

    # Create sheets in order
    ws_mock = wb.create_sheet("MOCK DATA")
    ws_t1 = wb.create_sheet("HABIT TRACKER I")
    ws_t2 = wb.create_sheet("HABIT TRACKER II")

    print("Building MOCK DATA sheet …")
    build_mock_data_sheet(ws_mock)

    print("Building HABIT TRACKER I sheet …")
    build_tracker_sheet(ws_t1, year=2024)

    print("Building HABIT TRACKER II sheet …")
    build_tracker_sheet(ws_t2, year=2026)

    wb.save(output_path)
    print(f"\n✅  Saved: {output_path}")


if __name__ == "__main__":
    create_habit_tracker("Habit_Tracker.xlsx")
