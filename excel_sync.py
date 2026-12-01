import calendar
import os
import tempfile
import threading
import openpyxl
import xlsxwriter

MONTHS = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
]
FONT_NAME = "Aptos Narrow"
_LOCK = threading.Lock()


def get_total_days(year: int, month_name: str) -> int:
    month_idx = MONTHS.index(month_name) + 1 if month_name in MONTHS else 12
    return calendar.monthrange(int(year), month_idx)[1]


def read_excel_state(xlsx_path: str) -> dict:
    """Read current habits, goals, year, month, and checkbox states from the Excel file."""
    with _LOCK:
        wb = openpyxl.load_workbook(xlsx_path, data_only=False)
        ws = wb["Dashboard"]

        year = ws["C4"].value
        year = int(year) if isinstance(year, (int, float)) else 2026
        month = ws["C5"].value
        month = str(month) if month in MONTHS else "December"

        habits = []
        calc_ws = wb["Calculations"] if "Calculations" in wb.sheetnames else None
        for idx in range(15):
            r = 18 + idx
            name = ws.cell(r, 2).value
            goal = ws.cell(r, 3).value
            time_val = calc_ws.cell(2 + idx, 6).value if calc_ws is not None else ""
            time_str = "" if time_val is None else str(time_val).strip()
            days = []
            for d in range(1, 32):
                val = ws.cell(r, 3 + d).value
                days.append(bool(val is True or str(val).upper() == "TRUE" or str(val).upper() == "X"))
            habits.append({
                "name": "" if name is None else str(name),
                "goal": int(goal) if isinstance(goal, (int, float)) else (30 if name else 0),
                "time": time_str,
                "days": days,
            })

        wb.close()
        return {
            "year": year,
            "month": month,
            "totalDays": get_total_days(year, month),
            "habits": habits,
        }


def _normalize_time(val) -> str:
    if not val:
        return ""
    s = str(val).strip()
    if len(s) == 5 and s[2] == ":":
        hh, mm = s[:2], s[3:]
        if hh.isdigit() and mm.isdigit() and 0 <= int(hh) <= 23 and 0 <= int(mm) <= 59:
            return s
    return ""


def write_excel_state(state: dict, xlsx_path: str) -> dict:
    """Write the complete minimalist Excel Habit Tracker with native checkboxes, formulas, and line chart."""
    year = int(state.get("year", 2026))
    month = state.get("month", "December")
    if month not in MONTHS:
        month = "December"
    total_days = get_total_days(year, month)
    habits = state.get("habits", [])
    while len(habits) < 15:
        habits.append({"name": "", "goal": 0, "time": "", "days": [False] * 31})
    habits = habits[:15]
    for h in habits:
        h["time"] = _normalize_time(h.get("time", ""))

    with _LOCK:
        dir_name = os.path.dirname(os.path.abspath(xlsx_path))
        fd, tmp_path = tempfile.mkstemp(suffix=".xlsx", dir=dir_name)
        os.close(fd)

        try:
            wb = xlsxwriter.Workbook(tmp_path)
            ws = wb.add_worksheet("Dashboard")
            calc = wb.add_worksheet("Calculations")

            ws.hide_gridlines(2)
            ws.set_tab_color("#1B5E7A")
            calc.set_tab_color("#808080")

            # Calculations sheet
            calc_hdr = wb.add_format({"bold": True, "bg_color": "#1B5E7A", "font_color": "#FFFFFF", "border": 1})
            calc_txt = wb.add_format({"border": 1})
            calc_num = wb.add_format({"border": 1, "num_format": "0"})

            calc.write("A1", "Month", calc_hdr)
            for i, m in enumerate(MONTHS, start=2):
                calc.write(f"A{i}", m, calc_txt)

            calc.write("C1", "Day", calc_hdr)
            calc.write("D1", "Daily Ticks", calc_hdr)
            calc.write("F1", "Reminder Time", calc_hdr)
            for idx, h in enumerate(habits):
                calc.write(f"F{2 + idx}", h.get("time", ""), calc_txt)
            for d in range(1, 32):
                r = d + 1
                col_ltr = xlsxwriter.utility.xl_col_to_name(2 + d)
                calc.write(f"C{r}", f"=Dashboard!{col_ltr}16", calc_num)
                calc.write(f"D{r}", f"=IF(Dashboard!{col_ltr}16=\"\",0,Dashboard!{col_ltr}33)", calc_num)

            calc.set_column("A:A", 14)
            calc.set_column("C:D", 14)
            calc.set_column("F:F", 15)

            # Formats
            title_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 16, "bold": True, "font_color": "#000000", "align": "left", "valign": "vcenter"})
            info_lbl_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#444444", "align": "left", "valign": "vcenter"})
            info_input_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#000000", "bg_color": "#F3F4F6", "border": 1, "border_color": "#CCCCCC", "align": "center", "valign": "vcenter"})
            info_date_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 10.5, "font_color": "#000000", "align": "center", "valign": "vcenter", "num_format": "mmm d, yyyy"})
            info_val_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#000000", "align": "center", "valign": "vcenter", "num_format": "0"})
            info_pct_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#1B5E7A", "align": "center", "valign": "vcenter", "num_format": "0%"})

            hdr_habit_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#000000", "align": "left", "valign": "vcenter", "indent": 1, "top": 2, "top_color": "#000000", "left": 2, "left_color": "#000000", "bottom": 1, "bottom_color": "#CCCCCC"})
            hdr_goal_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#000000", "align": "center", "valign": "vcenter", "top": 2, "top_color": "#000000", "right": 1, "right_color": "#CCCCCC", "bottom": 1, "bottom_color": "#CCCCCC"})
            sub_habit_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 9.5, "italic": True, "font_color": "#666666", "align": "left", "valign": "vcenter", "indent": 1, "left": 2, "left_color": "#000000", "bottom": 1, "bottom_color": "#000000"})
            sub_goal_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 9.5, "italic": True, "font_color": "#666666", "align": "center", "valign": "vcenter", "right": 1, "right_color": "#CCCCCC", "bottom": 1, "bottom_color": "#000000"})

            day_num_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 10.5, "bold": True, "font_color": "#000000", "align": "center", "valign": "vcenter", "top": 2, "top_color": "#000000"})
            day_num_right_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 10.5, "bold": True, "font_color": "#000000", "align": "center", "valign": "vcenter", "top": 2, "top_color": "#000000", "right": 2, "right_color": "#000000"})
            day_ltr_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 9, "font_color": "#666666", "align": "center", "valign": "vcenter", "bottom": 1, "bottom_color": "#000000"})
            day_ltr_right_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 9, "font_color": "#666666", "align": "center", "valign": "vcenter", "bottom": 1, "bottom_color": "#000000", "right": 2, "right_color": "#000000"})

            habit_cell_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "font_color": "#000000", "align": "left", "valign": "vcenter", "indent": 1, "left": 2, "left_color": "#000000"})
            habit_cell_bottom_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "font_color": "#000000", "align": "left", "valign": "vcenter", "indent": 1, "left": 2, "left_color": "#000000", "bottom": 2, "bottom_color": "#000000"})
            goal_cell_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "font_color": "#000000", "align": "center", "valign": "vcenter", "right": 1, "right_color": "#E0E0E0"})
            goal_cell_bottom_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "font_color": "#000000", "align": "center", "valign": "vcenter", "right": 1, "right_color": "#E0E0E0", "bottom": 2, "bottom_color": "#000000"})

            chk_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "align": "center", "valign": "vcenter"})
            chk_right_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "align": "center", "valign": "vcenter", "right": 2, "right_color": "#000000"})
            chk_bottom_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "align": "center", "valign": "vcenter", "bottom": 2, "bottom_color": "#000000"})
            chk_corner_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "align": "center", "valign": "vcenter", "right": 2, "right_color": "#000000", "bottom": 2, "bottom_color": "#000000"})

            sum_hdr_center_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#000000", "align": "center", "valign": "vcenter"})
            sum_hdr_left_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "bold": True, "font_color": "#000000", "align": "left", "valign": "vcenter"})
            tick_val_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "font_color": "#000000", "align": "center", "valign": "vcenter", "num_format": "0"})
            pct_val_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 11, "font_color": "#000000", "align": "center", "valign": "vcenter", "num_format": "0%"})
            prog_bar_fmt = wb.add_format({"font_name": "Arial", "font_size": 11, "font_color": "#000000", "align": "left", "valign": "vcenter"})

            footer_lbl_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 10.5, "bold": True, "font_color": "#444444", "align": "left", "valign": "vcenter", "indent": 1})
            footer_num_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 10, "bold": True, "font_color": "#444444", "align": "center", "valign": "vcenter", "num_format": "0"})
            footer_pct_fmt = wb.add_format({"font_name": FONT_NAME, "font_size": 10.5, "bold": True, "font_color": "#000000", "align": "center", "valign": "vcenter", "num_format": "0%"})

            ws.set_column("A:A", 2.5)
            ws.set_column("B:B", 22)
            ws.set_column("C:C", 9)
            ws.set_column("D:AH", 3.2)
            ws.set_column("AI:AI", 6.5)
            ws.set_column("AJ:AJ", 6.5)
            ws.set_column("AK:AK", 32)

            ws.set_row(0, 10)
            ws.set_row(1, 24)
            for r in range(2, 14):
                ws.set_row(r, 18)
            ws.set_row(14, 10)
            ws.set_row(15, 20)
            ws.set_row(16, 18)
            for r in range(17, 32):
                ws.set_row(r, 20)
            ws.set_row(32, 20)

            ws.merge_range("B2:C2", "HABIT TRACKER", title_fmt)
            ws.write("B4", "Year:", info_lbl_fmt)
            ws.write("C4", year, info_input_fmt)
            ws.data_validation("C4", {"validate": "list", "source": [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030]})

            ws.write("B5", "Month:", info_lbl_fmt)
            ws.write("C5", month, info_input_fmt)
            ws.data_validation("C5", {"validate": "list", "source": "=Calculations!$A$2:$A$13"})

            ws.write("B6", "Start Date:", info_lbl_fmt)
            ws.write("C6", "=DATE(C4,MATCH(C5,Calculations!$A$2:$A$13,0),1)", info_date_fmt)
            ws.write("B7", "End Date:", info_lbl_fmt)
            ws.write("C7", "=EOMONTH(C6,0)", info_date_fmt)
            ws.write("B8", "Total Days:", info_lbl_fmt)
            ws.write("C8", "=DAY(C7)", info_val_fmt)
            ws.write("B10", "Total Ticks:", info_lbl_fmt)
            ws.write("C10", "=AI33", info_val_fmt)
            ws.write("B11", "Total Goal:", info_lbl_fmt)
            ws.write("C11", "=C33", info_val_fmt)
            ws.write("B12", "Completion:", info_lbl_fmt)
            ws.write("C12", "=AJ33", info_pct_fmt)

            # Line chart
            line_chart = wb.add_chart({"type": "line"})
            line_chart.add_series({
                "name": "Daily Ticks",
                "categories": "=Calculations!$C$2:$C$32",
                "values": "=Calculations!$D$2:$D$32",
                "line": {"color": "#1B5E7A", "width": 2.25},
            })
            line_chart.set_legend({"none": True})
            line_chart.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"none": True}})
            line_chart.set_plotarea({"fill": {"color": "#FFFFFF"}, "border": {"none": True}})
            line_chart.set_x_axis({"num_font": {"name": FONT_NAME, "size": 9, "color": "#444444"}, "line": {"color": "#CCCCCC"}, "major_tick_mark": "none"})
            line_chart.set_y_axis({"min": 0, "num_font": {"name": FONT_NAME, "size": 9, "color": "#444444"}, "line": {"none": True}, "major_gridlines": {"visible": True, "line": {"color": "#EAEAEA", "width": 0.75}}})
            line_chart.set_size({"width": 755, "height": 225})
            ws.insert_chart("D2", line_chart, {"x_offset": 0, "y_offset": 0})

            # Grid Headers
            ws.write("B16", "Habit", hdr_habit_fmt)
            ws.write("C16", "Goal", hdr_goal_fmt)
            ws.write("B17", "Daily Habits", sub_habit_fmt)
            ws.write("C17", "Target", sub_goal_fmt)

            for d in range(1, 32):
                col = 2 + d
                col_ltr = xlsxwriter.utility.xl_col_to_name(col)
                is_last = (d == 31)
                ws.write_formula(15, col, f"=IF({d}<=$C$8,{d},\"\")", day_num_right_fmt if is_last else day_num_fmt)
                ws.write_formula(16, col, f"=IF({col_ltr}16=\"\",\"\",LEFT(TEXT(DATE($C$4,MATCH($C$5,Calculations!$A$2:$A$13,0),{col_ltr}16),\"dddd\"),1))", day_ltr_right_fmt if is_last else day_ltr_fmt)

            ws.write("AI17", "Tick", sum_hdr_center_fmt)
            ws.write("AJ17", "%", sum_hdr_center_fmt)
            ws.write("AK17", "Progress", sum_hdr_left_fmt)

            for i in range(15):
                r = 17 + i
                excel_r = r + 1
                is_bottom = (i == 14)
                h = habits[i]
                h_name = h.get("name", "")
                h_goal = int(h.get("goal", 0) or 0)
                h_days = h.get("days", [False] * 31)

                if h_name:
                    ws.write(r, 1, h_name, habit_cell_bottom_fmt if is_bottom else habit_cell_fmt)
                else:
                    ws.write_blank(r, 1, None, habit_cell_bottom_fmt if is_bottom else habit_cell_fmt)

                if h_goal > 0:
                    ws.write(r, 2, h_goal, goal_cell_bottom_fmt if is_bottom else goal_cell_fmt)
                else:
                    ws.write_blank(r, 2, None, goal_cell_bottom_fmt if is_bottom else goal_cell_fmt)

                for d in range(1, 32):
                    col = 2 + d
                    is_right = (d == 31)
                    if is_bottom and is_right:
                        cfmt = chk_corner_fmt
                    elif is_bottom:
                        cfmt = chk_bottom_fmt
                    elif is_right:
                        cfmt = chk_right_fmt
                    else:
                        cfmt = chk_fmt
                    checked = bool(h_days[d - 1]) if d - 1 < len(h_days) else False
                    ws.insert_checkbox(r, col, checked, cfmt)

                ws.write_formula(r, 34, f"=COUNTIF(D{excel_r}:AH{excel_r},TRUE)", tick_val_fmt)
                ws.write_formula(r, 35, f"=IFERROR(AI{excel_r}/IF(C{excel_r}>0,C{excel_r},$C$8),0)", pct_val_fmt)
                ws.write_formula(r, 36, f"=REPT(\"█\",ROUND(MIN(1,AJ{excel_r})*30,0))", prog_bar_fmt)

            inactive_fmt = wb.add_format({"bg_color": "#F0F0F0", "font_color": "#D0D0D0"})
            ws.conditional_format("D18:AH32", {"type": "formula", "criteria": "=D$16=\"\"", "format": inactive_fmt})

            ws.write("B33", "Daily Completed", footer_lbl_fmt)
            ws.write_formula("C33", "=SUM(C18:C32)", footer_num_fmt)
            for d in range(1, 32):
                col = 2 + d
                col_ltr = xlsxwriter.utility.xl_col_to_name(col)
                ws.write_formula(32, col, f"=IF({col_ltr}$16=\"\",\"\",COUNTIF({col_ltr}$18:{col_ltr}$32,TRUE))", footer_num_fmt)
            ws.write_formula("AI33", "=SUM(AI18:AI32)", footer_num_fmt)
            ws.write_formula("AJ33", "=IFERROR(AI33/C33,0)", footer_pct_fmt)
            ws.write_formula("AK33", "=REPT(\"█\",ROUND(MIN(1,AJ33)*30,0))", prog_bar_fmt)

            ws.set_landscape()
            ws.fit_to_pages(1, 1)
            wb.close()
            os.replace(tmp_path, xlsx_path)
        except Exception:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
            raise

    return {
        "year": year,
        "month": month,
        "totalDays": total_days,
        "habits": habits,
    }
