#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 时间表数据
timetable_data = [
    ("09:00-09:30", "報到", "無"),
    ("09:30-09:40", "開場致詞", "王教授"),
    ("09:40-10:05", "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "劉教授"),
    ("10:05-10:30", "下世代B5G/6G專網應用與未來趨勢", "陳教授"),
    ("10:30-10:50", "Break", "無"),
    ("10:50-11:20", "從O-RAN到AI-RAN 智慧通訊的節能應用", "教學團隊"),
    ("11:20-12:00", "O-RAN環境和各模組化功能介紹", "教學團隊"),
    ("12:00-13:30", "Lunch", "無"),
    ("13:30-14:00", "O-RAN 的市場應用案例", "教學團隊"),
    ("14:00-14:30", "O-RAN OSC環境建置教學", "教學團隊"),
    ("14:30-14:50", "Break", "無"),
    ("14:50-15:50", "O-RAN OSC第三方應用程式 xApps建置教學", "教學團隊"),
    ("15:50-16:30", "現場討論時間", "教學團隊"),
]

# 创建新的工作簿
wb = Workbook()
ws = wb.active
ws.title = "時間表"

# 设置列宽
ws.column_dimensions['A'].width = 15
ws.column_dimensions['B'].width = 35
ws.column_dimensions['C'].width = 15

# 定义样式
header_font = Font(bold=True, color="FFFFFF", size=12)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

data_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# 添加表头
headers = ["時間", "內容", "講者"]
for col_num, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col_num)
    cell.value = header
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = border

# 设置行高
ws.row_dimensions[1].height = 25

# 添加数据
for row_num, (time, content, speaker) in enumerate(timetable_data, 2):
    # 时间列
    cell_time = ws.cell(row=row_num, column=1)
    cell_time.value = time
    cell_time.alignment = center_alignment
    cell_time.border = border
    
    # 内容列
    cell_content = ws.cell(row=row_num, column=2)
    cell_content.value = content
    cell_content.alignment = data_alignment
    cell_content.border = border
    
    # 讲者列
    cell_speaker = ws.cell(row=row_num, column=3)
    cell_speaker.value = speaker
    cell_speaker.alignment = center_alignment
    cell_speaker.border = border
    
    # 设置行高
    ws.row_dimensions[row_num].height = 30

# 冻结表头
ws.freeze_panes = "A2"

# 保存文件
wb.save("timetable.xlsx")
print("時間表已成功生成: timetable.xlsx")
