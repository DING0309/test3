import openpyxl
from openpyxl.styles import Alignment, Border, Side

# Define schedule data
schedule = [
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

# Create workbook and sheet
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Timetable"

# Header
ws.append(["時間", "內容", "講者"])

# Add data rows
for time_range, content, speaker in schedule:
    ws.append([time_range, content, speaker])

# Styling
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin = Side(border_style="thin", color="000000")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

for row in ws.iter_rows(min_row=1, max_col=3, max_row=ws.max_row):
    for cell in row:
        cell.alignment = center
        cell.border = border

# Adjust column widths
ws.column_dimensions['A'].width = 15
ws.column_dimensions['B'].width = 50
ws.column_dimensions['C'].width = 20

# Save workbook
wb.save("timetable.xlsx")

print("timetable.xlsx generated successfully.")
