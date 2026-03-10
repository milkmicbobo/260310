import openpyxl
from openpyxl.styles import Alignment

# schedule data as list of tuples (time, content, speaker)
schedule = [
    ("09:00~09:30", "報到", "無"),
    ("09:30~09:40", "開場致詞", "王教授"),
    ("09:40~10:05", "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "劉教授"),
    ("10:05~10:30", "下世代B5G/6G專網應用與未來趨勢", "陳教授"),
    ("10:30~10:50", "Break", "無"),
    ("10:50~11:20", "從O-RAN到AI-RAN 智慧通訊的節能應用", "教學團隊"),
    ("11:20~12:00", "O-RAN環境和各模組化功能介紹", "教學團隊"),
    ("12:00~13:30", "Lunch", "無"),
    ("13:30~14:00", "O-RAN 的市場應用案例", "教學團隊"),
    ("14:00~14:30", "O-RAN OSC環境建置教學", "教學團隊"),
    ("14:30~14:50", "Break", "無"),
    ("14:50~15:50", "O-RAN OSC第三方應用程式 xApps建置教學", "教學團隊"),
    ("15:50~16:30", "現場討論時間", "教學團隊"),
]

# create workbook and sheet
wb = openpyxl.Workbook()
sheet = wb.active
sheet.title = "課表"

# write header
headers = ["時間", "內容", "講者"]
for col, header in enumerate(headers, start=1):
    cell = sheet.cell(row=1, column=col, value=header)
    cell.alignment = Alignment(horizontal="center", vertical="center")

# write data rows
for row_idx, (time, content, speaker) in enumerate(schedule, start=2):
    sheet.cell(row=row_idx, column=1, value=time)
    if speaker == "無":
        # merge content and speaker columns
        sheet.cell(row=row_idx, column=2, value=content)
        sheet.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=3)
        merged = sheet.cell(row=row_idx, column=2)
        merged.alignment = Alignment(horizontal="center", vertical="center")
    else:
        sheet.cell(row=row_idx, column=2, value=content)
        sheet.cell(row=row_idx, column=3, value=speaker)
        sheet.cell(row=row_idx, column=2).alignment = Alignment(horizontal="center", vertical="center")

# adjust column widths a bit
sheet.column_dimensions['A'].width = 15
sheet.column_dimensions['B'].width = 40
sheet.column_dimensions['C'].width = 20

# save workbook
wb.save("260310.xlsx")
print("260310.xlsx has been created")
