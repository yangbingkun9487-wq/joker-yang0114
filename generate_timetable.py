#!/usr/bin/env python3
"""Generate timetable.xlsx from the provided schedule using openpyxl.

Spec:
- Leftmost column: `時間` (interval strings)
- Columns: `內容`, `演講者` (so header row is: 時間, 內容, 演講者)
- Cells: centered horizontally & vertically, wrapped, thin border
- Outputs `timetable.xlsx` in the same folder
"""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, Font
import sys


ENTRIES = [
    ("09:00~09:30", "報到", "無"),
    ("09:30~09:40", "開場致詞", "王教授"),
    ("09:40~10:05", "從 MWC 2026 到 6G：AI-RAN 標準、開源與互通測試的最新進展", "劉教授"),
    ("10:05~10:30", "基於 O-RAN 開放介面的 ISAC 無線感知技術", "陳教授"),
    ("10:30~10:50", "Break", "無"),
    ("10:50~11:20", "Federated Foundational Models in AI-RAN：Practical and Forward Looking Perspective", "教學團隊"),
    ("11:20~12:00", "O-RAN 環境與各模組化功能介紹", "教學團隊"),
    ("12:00~13:30", "Lunch", "無"),
    ("13:30~14:00", "O-RAN 開源軟體組織簡介", "教學團隊"),
    ("14:00~14:30", "O-RAN 實驗環境建置教學", "教學團隊"),
    ("14:30~14:50", "Break", "無"),
    ("14:50~15:50", "O-RAN xApps 實作建置教學", "教學團隊"),
    ("15:50~16:30", "現場討論時間", "教學團隊"),
]


def create_workbook(entries, out_filename="timetable.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # Header
    headers = ["時間", "內容", "演講者"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Styles
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Write data
    for idx, (time_range, content, speaker) in enumerate(entries, start=2):
        ws.cell(row=idx, column=1, value=time_range)
        ws.cell(row=idx, column=2, value=content)
        ws.cell(row=idx, column=3, value=speaker)

    # Apply alignment and border
    max_row = ws.max_row
    for r in range(1, max_row + 1):
        for c in range(1, 4):
            cell = ws.cell(row=r, column=c)
            cell.alignment = align
            cell.border = border

    # Column widths
    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 60
    ws.column_dimensions['C'].width = 20

    wb.save(out_filename)
    print(f"Saved {out_filename}")


def main():
    try:
        create_workbook(ENTRIES, out_filename="timetable.xlsx")
    except Exception as e:
        print("Error:", e)
        sys.exit(1)


if __name__ == '__main__':
    main()
from datetime import datetime
import math
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


def parse_time(t):
    return datetime.strptime(t, "%H:%M")


def minutes_between(a, b):
    return int((b - a).total_seconds() // 60)


def create_timetable(events, out_file="timetable.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # Headers
    headers = ["時間", "週一", "週二", "週三", "週四", "週五"]
    ws.append(headers)

    # Hour ranges from 09:00~10:00 ... 16:00~17:00 (8 rows)
    hour_ranges = []
    start_hour = 9
    for i in range(8):
        h1 = start_hour + i
        h2 = h1 + 1
        hour_ranges.append(f"{h1:02d}:00~{h2:02d}:00")

    # Fill left column with time ranges
    for r in hour_ranges:
        ws.append([r, "", "", "", "", ""])

    # Style defaults
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Column widths
    ws.column_dimensions[get_column_letter(1)].width = 14
    for c in range(2, 7):
        ws.column_dimensions[get_column_letter(c)].width = 32

    # Keep track of placed intervals per weekday (0=Mon..4=Fri)
    placed = {d: [] for d in range(5)}
    conflicts = []

    # Helper to find row index for hour slot start
    def hour_index(dt):
        return dt.hour - 9

    for ev in events:
        day = ev.get("day", 0)
        s = parse_time(ev["start"])
        e = parse_time(ev["end"])
        duration = minutes_between(s, e)

        # conflict check with existing intervals on same day (overlap if intersection > 0)
        for other in placed[day]:
            os, oe = other[0], other[1]
            latest_start = max(s, os)
            earliest_end = min(e, oe)
            overlap = minutes_between(latest_start, earliest_end)
            if overlap > 0:
                conflicts.append((day, s.strftime("%H:%M"), e.strftime("%H:%M"), other[2]))

        placed[day].append((s, e, ev))

        start_row = 2 + hour_index(s)  # +1 header, +1 because list starts at row2
        # determine how many hour-rows to span (merge only if duration > 60min)
        span = max(1, math.ceil(duration / 60))

        end_row = start_row + span - 1

        col = 2 + day

        # If cell already has content, append to it (maintain two lines: titles line / teachers line)
        existing = ws.cell(row=start_row, column=col).value
        title = ev["title"].strip()
        teacher = ev["speaker"].strip()
        cell_text = f"{title}\n{teacher}"

        if existing:
            # split existing into two lines
            lines = existing.split("\n")
            tline = lines[0]
            cline = lines[1] if len(lines) > 1 else ""
            # combine keeping two lines: join titles and join teachers
            tline = f"{tline}；{title}"
            cline = f"{cline}；{teacher}"
            cell_text = f"{tline}\n{cline}"

        # Write into the top-left cell, then merge if needed
        cell = ws.cell(row=start_row, column=col)
        cell.value = cell_text
        cell.alignment = align
        cell.border = border

        if span > 1:
            ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)

    # Apply borders/align to time column and all rows
    max_row = ws.max_row
    for r in range(2, max_row + 1):
        cell = ws.cell(row=r, column=1)
        cell.alignment = align
        cell.border = border

    # If conflicts, print and color conflicting merged cells red
    if conflicts:
        print("Detected time conflicts:")
        for c in conflicts:
            day, s, e, other = c
            print(f"Day {day+1} conflict: {s} - {e}")
        red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
        # color affected cells
        for day, s, e, other in conflicts:
            # find intervals in placed that match
            for item in placed[day]:
                if item[0].strftime("%H:%M") == s and item[1].strftime("%H:%M") == e:
                    r = 2 + hour_index(item[0])
                    span = max(1, math.ceil(minutes_between(item[0], item[1]) / 60))
                    for rr in range(r, r + span):
                        ws.cell(row=rr, column=2 + day).fill = red_fill

    # Final pass: ensure all weekday cells have border/alignment
    for col in range(2, 7):
        for r in range(2, max_row + 1):
            cell = ws.cell(row=r, column=col)
            cell.alignment = align
            cell.border = border

    wb.save(out_file)
    print(f"Saved {out_file}")


if __name__ == "__main__":
    # All events assigned to Monday (day=0). Modify 'day' if needed.
    events = [
        {"start": "09:00", "end": "09:30", "title": "報到", "speaker": "無", "day": 0},
        {"start": "09:30", "end": "09:40", "title": "開場致詞", "speaker": "王教授", "day": 0},
        {"start": "09:40", "end": "10:05", "title": "從 MWC 2026 到 6G：AI-RAN 標準、開源與互通測試的最新進展", "speaker": "劉教授", "day": 0},
        {"start": "10:05", "end": "10:30", "title": "基於 O-RAN 開放介面的 ISAC 無線感知技術", "speaker": "陳教授", "day": 0},
        {"start": "10:30", "end": "10:50", "title": "Break", "speaker": "無", "day": 0},
        {"start": "10:50", "end": "11:20", "title": "Federated Foundational Models in AI-RAN：Practical and Forward Looking Perspective", "speaker": "教學團隊", "day": 0},
        {"start": "11:20", "end": "12:00", "title": "O-RAN 環境與各模組化功能介紹", "speaker": "教學團隊", "day": 0},
        {"start": "12:00", "end": "13:30", "title": "Lunch", "speaker": "無", "day": 0},
        {"start": "13:30", "end": "14:00", "title": "O-RAN 開源軟體組織簡介", "speaker": "教學團隊", "day": 0},
        {"start": "14:00", "end": "14:30", "title": "O-RAN 實驗環境建置教學", "speaker": "教學團隊", "day": 0},
        {"start": "14:30", "end": "14:50", "title": "Break", "speaker": "無", "day": 0},
        {"start": "14:50", "end": "15:50", "title": "O-RAN xApps 實作建置教學", "speaker": "教學團隊", "day": 0},
        {"start": "15:50", "end": "16:30", "title": "現場討論時間", "speaker": "教學團隊", "day": 0},
    ]

    create_timetable(events, out_file="timetable.xlsx")
from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime


TIME_SLOTS = [
    "09:00~10:00",
    "10:00~11:00",
    "11:00~12:00",
    "12:00~13:00",
    "13:00~14:00",
    "14:00~15:00",
    "15:00~16:00",
    "16:00~17:00",
]

DAYS = ["週一", "週二", "週三", "週四", "週五"]


COURSES = [
    {
        "name": "雲端化無線存取網路實務",
        "teacher": "劉恩成",
        "day": "週二",
        "start": "13:00",
        "end": "16:00",
    },
    {
        "name": "工程數學",
        "teacher": "郭慶祥",
        "day": "週二",
        "start": "09:00",
        "end": "12:00",
    },
    {
        "name": "電子學",
        "teacher": "吳長洲",
        "day": "週三",
        "start": "09:00",
        "end": "12:00",
    },
    {
        "name": "資料結構",
        "teacher": "邱機平",
        "day": "週四",
        "start": "13:00",
        "end": "16:00",
    },
]


def hour_to_index(hhmm: str) -> int:
    t = datetime.strptime(hhmm, "%H:%M")
    return t.hour


def build_grid(courses):
    # grid[(day, slot_idx)] = list of courses occupying that 1-hour slot
    grid = {}
    for d in DAYS:
        for i in range(len(TIME_SLOTS)):
            grid[(d, i)] = []

    for c in courses:
        start_h = hour_to_index(c["start"])  # e.g. 13
        end_h = hour_to_index(c["end"])  # e.g. 16
        # covered indices: from start_h to end_h-1, mapping index = hour - 9
        start_idx = start_h - 9
        last_idx = end_h - 9 - 1
        for idx in range(start_idx, last_idx + 1):
            if 0 <= idx < len(TIME_SLOTS):
                grid[(c["day"], idx)].append(c)
    return grid


def find_conflict_segments(grid):
    conflicts = []  # list of tuples (day, seg_start_idx, seg_end_idx, set(course_names))
    for d in DAYS:
        i = 0
        while i < len(TIME_SLOTS):
            if len(grid[(d, i)]) > 1:
                names = set([x["name"] for x in grid[(d, i)]])
                j = i
                while j + 1 < len(TIME_SLOTS) and len(grid[(d, j + 1)]) > 1:
                    names.update([x["name"] for x in grid[(d, j + 1)]])
                    j += 1
                conflicts.append((d, i, j, names))
                i = j + 1
            else:
                i += 1
    return conflicts


def create_timetable(courses, out_filename="timetable.xlsx"):
    grid = build_grid(courses)
    conflict_segments = find_conflict_segments(grid)
    conflict_slots = set()
    for d, s, e, names in conflict_segments:
        for idx in range(s, e + 1):
            conflict_slots.add((d, idx))

    # print conflicts to console if any
    if conflict_segments:
        for d, s, e, names in conflict_segments:
            start_label = TIME_SLOTS[s].split("~")[0]
            end_label = TIME_SLOTS[e].split("~")[1]
            course_list = ", ".join(sorted(names))
            print(f"衝突：{d} {start_label}~{end_label}，衝突課程：{course_list}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # Styles
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    red_fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")

    # Header
    ws.cell(row=1, column=1, value="時間")
    for i, d in enumerate(DAYS, start=2):
        ws.cell(row=1, column=i, value=d)

    # Time labels in first column
    for idx, label in enumerate(TIME_SLOTS):
        r = idx + 2
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=1).alignment = align
        ws.cell(row=r, column=1).border = border

    # Column widths
    ws.column_dimensions[get_column_letter(1)].width = 14
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 22

    # Keep track of written slot cells to avoid double-writing merged areas
    written_slots = set()

    for c in courses:
        d = c["day"]
        start_h = hour_to_index(c["start"])  # e.g. 13
        end_h = hour_to_index(c["end"])  # e.g. 16
        start_idx = start_h - 9
        last_idx = end_h - 9 - 1
        col = DAYS.index(d) + 2
        start_row = start_idx + 2
        end_row = last_idx + 2

        # If any of these slots already written (by previous merging), still we skip re-merge
        # but ensure conflict fill is applied where needed.
        overlap = any(((d, idx) in written_slots) for idx in range(start_idx, last_idx + 1))
        if not overlap:
            ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)
            cell = ws.cell(row=start_row, column=col)
            cell.value = f"{c['name']}\n{c['teacher']}教授"
            cell.alignment = align
            # apply border and fill for all cells in merged region
            for rr in range(start_row, end_row + 1):
                for cc in [col]:
                    ws.cell(row=rr, column=cc).border = border
                    if (d, rr - 2) in conflict_slots:
                        ws.cell(row=rr, column=cc).fill = red_fill
            written_slots.update(((d, idx) for idx in range(start_idx, last_idx + 1)))

    # Ensure empty single-hour cells have border and alignment
    for d_idx, d in enumerate(DAYS, start=2):
        for slot_idx in range(len(TIME_SLOTS)):
            r = slot_idx + 2
            c = d_idx
            cell = ws.cell(row=r, column=c)
            # If part of a merged cell, the merged area top-left holds value; other cells might be empty
            cell.alignment = align
            if cell.border is None:
                cell.border = border
            # If this slot is marked conflict but belongs to an empty/overlapped region, fill red
            if (DAYS[d_idx - 2], slot_idx) in conflict_slots:
                cell.fill = red_fill

    wb.save(out_filename)
    print(f"已輸出：{out_filename}")


def main():
    create_timetable(COURSES)


if __name__ == "__main__":
    main()
