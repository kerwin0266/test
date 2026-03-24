import openpyxl
from openpyxl.styles import Alignment

# 議程資料
agenda_text = """時間：09:00~09:30，內容：報到，講者：無
時間：09:30~09:50，內容：開場致詞，講者：周院長
時間：09:50~10:20，內容：從 4G 到 5G：行動通訊網路演進與關鍵技術，講者：吳教授
時間：10:20~10:50，內容：邊緣運算在智慧交通系統中的應用實踐，講者：蔡教授
時間：10:50~11:10，內容：Break，講者：無
時間：11:10~11:40，內容：軟體定義網路與網路功能虛擬化技術探討，講者：實驗團隊
時間：11:40~12:10，內容：5G 核心網路服務化架構設計與部署，講者：實驗團隊
時間：12:10~13:30，內容：Lunch，講者：無
時間：13:30~14:00，內容：智慧農業場域中的物聯網與無線感測應用，講者：實驗團隊
時間：14:00~14:30，內容：異質網路環境下的頻譜共享與干擾管理，講者：許教授
時間：14:30~14:50，內容：Break，講者：無
時間：14:50~15:30，內容：O-RAN 非即時控制器 rApp 開發與部署實戰，講者：實驗團隊
時間：15:30~16:00，內容：綜合座談與交流，講者：實驗團隊
時間：16:00~16:20，內容：Break，講者：無
時間：16:20~17:00，內容：Multi-Access Edge Computing for Low-Latency Industrial Applications，講者：王博士
時間：17:00~17:40，內容：Graph Neural Networks for Wireless Network Optimization，講者：王博士
時間：17:40~18:10，內容：Dinner，講者：無
時間：18:10~18:50，內容：Semantic Communication in Next-Generation Wireless Networks，講者：林教授
時間：18:50~19:30，內容：Reconfigurable Intelligent Surfaces for 6G Coverage Enhancement，講者：林教授
時間：19:30~20:00，內容：Panel Discussion and Closing Remarks，講者：實驗團隊"""

# 解析資料
entries = []
for line in agenda_text.strip().split('\n'):
    parts = line.split('，')
    time = parts[0].split('：')[1]
    content = parts[1].split('：')[1]
    speaker = parts[2].split('：')[1]
    entries.append({'time': time, 'content': content, 'speaker': speaker})

# 創建工作簿
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Agenda"

# 寫入標題
ws['A1'] = '時間'
ws['B1'] = '內容'
ws['C1'] = '講者'

# 寫入資料
row = 2
for entry in entries:
    ws[f'A{row}'] = entry['time']
    ws[f'B{row}'] = entry['content']
    ws[f'C{row}'] = entry['speaker']
    row += 1

# 處理合併
# 對於講者為"無"的行，合併內容和講者欄位
for r in range(2, row):
    if ws[f'C{r}'].value == '無':
        ws.merge_cells(f'B{r}:C{r}')
        ws[f'B{r}'].alignment = Alignment(horizontal='center')

# 對於相鄰講者相同的行，垂直合併講者欄位
current_speaker = None
start_row = None
for r in range(2, row):
    speaker = ws[f'C{r}'].value
    if speaker != '無':
        if speaker == current_speaker:
            continue
        else:
            if start_row is not None:
                # 合併從start_row到r-1的C欄位
                ws.merge_cells(f'C{start_row}:C{r-1}')
                ws[f'C{start_row}'].alignment = Alignment(horizontal='center', vertical='center')
            current_speaker = speaker
            start_row = r
    else:
        if start_row is not None:
            ws.merge_cells(f'C{start_row}:C{r-1}')
            ws[f'C{start_row}'].alignment = Alignment(horizontal='center', vertical='center')
            start_row = None
            current_speaker = None

# 處理最後一個合併
if start_row is not None:
    ws.merge_cells(f'C{start_row}:C{row-1}')
    ws[f'C{start_row}'].alignment = Alignment(horizontal='center', vertical='center')

# 儲存檔案
wb.save('agenda.xlsx')
print("agenda.xlsx 已成功生成")