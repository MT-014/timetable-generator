
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import sys


def make_timetable(courses, out_path="timetable.xlsx"):
    times = [
        "09:00~10:00",
        "10:00~11:00",
        "11:00~12:00",
        "12:00~13:00",
        "13:00~14:00",
        "14:00~15:00",
        "15:00~16:00",
        "16:00~17:00",
    ]

    weekdays = ["週一", "週二", "週三", "週四", "週五"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # Header
    ws.cell(row=1, column=1, value="時間")
    for c, wd in enumerate(weekdays, start=2):
        ws.cell(row=1, column=c, value=wd)

    # Time rows
    start_row = 2
    for i, t in enumerate(times):
        ws.cell(row=start_row + i, column=1, value=t)

    # Column widths
    ws.column_dimensions[get_column_letter(1)].width = 14
    for c in range(2, 7):
        ws.column_dimensions[get_column_letter(c)].width = 24

    # Styles
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")

    # Apply header styles and borders
    for col in range(1, 7):
        cell = ws.cell(row=1, column=col)
        cell.alignment = align
        cell.border = border

    for r in range(start_row, start_row + len(times)):
        # time column style
        cell = ws.cell(row=r, column=1)
        cell.alignment = align
        cell.border = border

    # occupancy map: (weekday_index (0..4), slot_index (0..7)) -> info
    occupancy = {}

    def apply_region_style(col_idx, row_from, row_to, fill=None):
        for rr in range(row_from, row_to + 1):
            cell = ws.cell(row=rr, column=col_idx)
            cell.alignment = align
            cell.border = border
            if fill is not None:
                cell.fill = fill

    # helper: convert time string like '09:00~12:00' to start_index and length
    def time_range_to_indices(time_range):
        start_s, end_s = time_range.split("~")
        start_h = int(start_s.split(":")[0])
        end_h = int(end_s.split(":")[0])
        # times list starts at 9
        start_idx = start_h - 9
        length = end_h - start_h
        return start_idx, length

    # Place courses
    conflicts = []
    for course in courses:
        name = course["name"]
        teacher = course["teacher"] + "教授"
        day = course["day"]  # like '週二'
        time_range = course["time"]  # like '13:00~16:00'

        if day not in weekdays:
            print(f"跳過未知日：{day}")
            continue
        wd_idx = weekdays.index(day)
        col_idx = 2 + wd_idx

        start_idx, length = time_range_to_indices(time_range)
        if start_idx < 0 or start_idx + length > len(times):
            print(f"跳過超出時段的課程：{name} {day} {time_range}")
            continue

        # check occupancy
        overlap_slots = []
        for s in range(start_idx, start_idx + length):
            key = (wd_idx, s)
            if key in occupancy:
                overlap_slots.append((s, occupancy[key]))

        top_row = start_row + start_idx
        bottom_row = top_row + length - 1

        # write content (two lines)
        content = f"{name}\n{teacher}"
        ws.merge_cells(start_row=top_row, start_column=col_idx, end_row=bottom_row, end_column=col_idx)
        ws.cell(row=top_row, column=col_idx, value=content)

        if overlap_slots:
            # Report conflict and color involved cells red
            # Build message
            others = set([info["course"] for (_, info) in overlap_slots])
            others_list = ", ".join(others)
            timestr = f"{times[start_idx]}~{times[start_idx+length-1].split('~')[-1]}"
            print(f"衝突：{day} {timestr} -> {name} 與 {others_list} 衝突")
            conflicts.append((day, start_idx, length, name, list(others)))

            # color the existing overlapping regions red
            for s, info in overlap_slots:
                existing_start = info["start_idx"]
                existing_len = info["length"]
                er_top = start_row + existing_start
                er_bottom = er_top + existing_len - 1
                apply_region_style(col_idx, er_top, er_bottom, fill=red_fill)

            # color the new region red as well
            apply_region_style(col_idx, top_row, bottom_row, fill=red_fill)
        else:
            # normal styling
            apply_region_style(col_idx, top_row, bottom_row, fill=None)

        # mark occupancy entries for this course
        for s in range(start_idx, start_idx + length):
            occupancy[(wd_idx, s)] = {
                "course": name,
                "start_idx": start_idx,
                "length": length,
            }

    # Save
    wb.save(out_path)
    print(f"已輸出 {out_path}")


if __name__ == "__main__":
    try:
        import openpyxl  # noqa: F401
    except Exception:
        print("缺少套件：請先執行 `pip install -r requirements.txt` 然後再執行此腳本。")
        sys.exit(1)

    # Courses as provided
    courses = [
        {"name": "雲端化無線存取網路實務", "teacher": "劉恩成", "day": "週二", "time": "13:00~16:00"},
        {"name": "工程數學", "teacher": "郭慶祥", "day": "週二", "time": "09:00~12:00"},
        {"name": "電子學", "teacher": "吳長洲", "day": "週三", "time": "09:00~12:00"},
        {"name": "資料結構", "teacher": "邱機平", "day": "週四", "time": "13:00~16:00"},
    ]

    make_timetable(courses)
