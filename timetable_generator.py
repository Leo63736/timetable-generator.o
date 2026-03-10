#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
時間表生成器
根據課程數據生成 Excel 時間表，支援跨時段課程合併和衝突檢查
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill, Font
from openpyxl.utils import get_column_letter
import os

# 課程數據：(開始時間, 結束時間, 課程名稱, 講者, 星期幾)
# 星期幾: 0=周一, 1=周二, 2=周三, 3=周四, 4=周五
SCHEDULE_DATA = [
    ("09:00", "09:30", "報到", "無", 0),  # 假設在周一
    ("09:30", "09:40", "開場致詞", "王教授", 0),
    ("09:40", "10:05", "邁向6G的AI-RAN及O-RAN趨勢介紹", "劉教授", 0),
    ("10:05", "10:30", "下世代B5G/6G專網應用與未來趨勢", "陳教授", 0),
    ("10:30", "10:50", "Break", "無", 0),
    ("10:50", "11:20", "從O-RAN到AI-RAN智慧通訊的節能應用", "教學團隊", 0),
    ("11:20", "12:00", "O-RAN環境和各模組化功能介紹", "教學團隊", 0),
    ("12:00", "13:30", "Lunch", "無", 0),
    ("13:30", "14:00", "O-RAN的市場應用案例", "教學團隊", 0),
    ("14:00", "14:30", "O-RAN OSC環境建置教學", "教學團隊", 0),
    ("14:30", "14:50", "Break", "無", 0),
    ("14:50", "15:50", "O-RAN OSC第三方應用程式xApps建置教學", "教學團隊", 0),
    ("15:50", "16:30", "現場討論時間", "教學團隊", 0),
]

# 時間槽（按小時）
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

WEEKDAYS = ["週一", "週二", "週三", "週四", "週五"]


def time_to_minutes(time_str):
    """將時間字符串轉換為分鐘數"""
    h, m = map(int, time_str.split(':'))
    return h * 60 + m


def get_time_slot_index(time_str):
    """根據時間取得時間槽索引（第一個包含該時間的時間槽）"""
    time_min = time_to_minutes(time_str)
    for i, slot in enumerate(TIME_SLOTS):
        start_str, end_str = slot.split('~')
        start_min = time_to_minutes(start_str)
        end_min = time_to_minutes(end_str)
        if start_min <= time_min < end_min:
            return i
    return -1


def get_time_slot_span(start_str, end_str):
    """計算課程跨越的時間槽數"""
    start_min = time_to_minutes(start_str)
    end_min = time_to_minutes(end_str)
    
    start_slot = get_time_slot_index(start_str)
    if start_slot == -1:
        return 1
    
    # 計算需要跨越的時間槽數
    span = 0
    for i in range(start_slot, len(TIME_SLOTS)):
        slot_start_str, slot_end_str = TIME_SLOTS[i].split('~')
        slot_end_min = time_to_minutes(slot_end_str)
        if end_min <= slot_end_min:
            span = i - start_slot + 1
            break
    
    return span if span > 0 else 1


def check_conflicts():
    """檢查衝突，返回衝突的課程對列表"""
    conflicts = {}
    conflict_pairs = []
    
    for day in range(5):
        day_schedule = [(s[0], s[1], s[2], s[3]) for s in SCHEDULE_DATA if s[4] == day]
        
        for i, (start1, end1, name1, speaker1) in enumerate(day_schedule):
            for j, (start2, end2, name2, speaker2) in enumerate(day_schedule):
                if i < j:
                    start1_min = time_to_minutes(start1)
                    end1_min = time_to_minutes(end1)
                    start2_min = time_to_minutes(start2)
                    end2_min = time_to_minutes(end2)
                    
                    # 檢查是否重疊
                    if start1_min < end2_min and start2_min < end1_min:
                        key = (day, name1, name2)
                        if key not in conflicts:
                            print(f"[衝突警告] 周{WEEKDAYS[day]} - '{name1}' ({start1}~{end1}) 與 '{name2}' ({start2}~{end2}) 時間重疊")
                            conflicts[key] = True
                            conflict_pairs.append((day, name1, name2))
    
    return conflict_pairs


def is_course_conflict(day, course_name, start_str, end_str):
    """檢查該課程是否衝突"""
    start_min = time_to_minutes(start_str)
    end_min = time_to_minutes(end_str)
    
    for s, e, n, _, d in SCHEDULE_DATA:
        if d != day or n == course_name:
            continue
        
        s_min = time_to_minutes(s)
        e_min = time_to_minutes(e)
        
        if start_min < e_min and end_min > s_min:
            return True
    
    return False


def create_timetable(output_path="timetable.xlsx"):
    """建立時間表 Excel 檔案"""
    
    print("[信息] 開始生成時間表...")
    
    # 檢查衝突
    conflict_pairs = check_conflicts()
    
    # 檢查同一時間槽是否有多個課程開始
    multiple_start_warning = []
    day_slot_starts = {}
    for day in range(5):
        day_slot_starts[day] = {}
    
    for start_str, end_str, name, speaker, day_num in SCHEDULE_DATA:
        start_slot = get_time_slot_index(start_str)
        if start_slot >= 0 and day_num < 5:
            if start_slot not in day_slot_starts[day_num]:
                day_slot_starts[day_num][start_slot] = []
            day_slot_starts[day_num][start_slot].append((start_str, end_str, name, speaker))
    
    for day in range(5):
        for slot, courses in day_slot_starts[day].items():
            if len(courses) > 1:
                courses_str = ", ".join([f"'{c[2]}'({c[0]})" for c in courses])
                multiple_start_warning.append(f"周{WEEKDAYS[day]} {TIME_SLOTS[slot]}: {courses_str} 在同一時間槽開始")
    
    if multiple_start_warning:
        print("[警告] 以下課程在同一時間槽開始（只能顯示其中一個）:")
        for msg in multiple_start_warning:
            print(f"  - {msg}")
    
    # 建立 workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "時間表"
    
    # 定義樣式
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=12)
    
    conflict_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    conflict_font = Font(color="FFFFFF", bold=True)
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    center_alignment = Alignment(
        horizontal='center',
        vertical='center',
        wrap_text=True
    )
    
    # 設定行高和列寬
    ws.row_dimensions[1].height = 25
    ws.column_dimensions['A'].width = 18
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 22
    
    # 寫入表頭
    ws['A1'] = "時間"
    ws['A1'].fill = header_fill
    ws['A1'].font = header_font
    ws['A1'].alignment = center_alignment
    ws['A1'].border = thin_border
    
    for col, weekday in enumerate(WEEKDAYS, start=2):
        cell = ws.cell(row=1, column=col)
        cell.value = weekday
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_alignment
        cell.border = thin_border
    
    # 跟蹤已合併的單元格（只標記被合併的非起始行）
    merged_cells_non_start = set()
    
    # 為每個時間槽和每一天預先計算應顯示的課程
    # 此时只考虑在该时间槽开始的课程
    day_slot_course = {}
    for day in range(5):
        day_slot_course[day] = {}
    
    for start_str, end_str, name, speaker, day_num in SCHEDULE_DATA:
        start_slot = get_time_slot_index(start_str)
        if start_slot >= 0 and day_num < 5:
            # 在该时间槽已有课程时，选择最早开始的课程（根据 SCHEDULE_DATA 的顺序）
            if start_slot not in day_slot_course[day_num]:
                day_slot_course[day_num][start_slot] = (start_str, end_str, name, speaker)
    
    # 寫入時間槽和課程
    for time_slot_idx, time_slot in enumerate(TIME_SLOTS):
        row = time_slot_idx + 2
        
        # 寫入時間槽
        time_cell = ws.cell(row=row, column=1)
        time_cell.value = time_slot
        time_cell.alignment = center_alignment
        time_cell.border = thin_border
        ws.row_dimensions[row].height = 45
        
        # 為每一天寫入課程
        for day in range(5):
            cell_col = day + 2
            
            # 檢查該單元格是否已被合併的課程占用（只檢查非起始行）
            if (row, cell_col) in merged_cells_non_start:
                continue
            
            # 獲取該時間槽該天的課程
            if time_slot_idx in day_slot_course[day]:
                start_str, end_str, name, speaker = day_slot_course[day][time_slot_idx]
                span = get_time_slot_span(start_str, end_str)
                
                # 設定單元格內容
                cell = ws.cell(row=row, column=cell_col)
                if speaker != "無":
                    cell.value = f"{name}\n/{speaker}"
                else:
                    cell.value = name
                
                cell.alignment = center_alignment
                cell.border = thin_border
                
                # 檢查是否衝突
                is_conflict = is_course_conflict(day, name, start_str, end_str)
                if is_conflict:
                    cell.fill = conflict_fill
                    cell.font = conflict_font
                
                # 如果跨越多個時間槽，合併單元格
                if span > 1:
                    end_row = row + span - 1
                    if end_row <= ws.max_row + 10:
                        ws.merge_cells(f"{get_column_letter(cell_col)}{row}:{get_column_letter(cell_col)}{end_row}")
                        # 只標記被合併的非起始行
                        for r in range(row + 1, end_row + 1):
                            merged_cells_non_start.add((r, cell_col))
            else:
                # 空單元格
                cell = ws.cell(row=row, column=cell_col)
                cell.border = thin_border
                cell.alignment = center_alignment
    
    # 保存檔案
    wb.save(output_path)
    print(f"✓ 時間表已生成: {output_path}")
    print(f"✓ 已檢測到 {len(conflict_pairs)} 個時間衝突")


if __name__ == "__main__":
    output_file = "timetable.xlsx"
    create_timetable(output_file)
