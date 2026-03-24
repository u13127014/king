import openpyxl
from openpyxl.styles import PatternFill
from datetime import datetime

# 會議議程數據
data = [
    {"time": "09:00~09:30", "content": "報到", "speaker": "無"},
    {"time": "09:30~09:50", "content": "開場致詞", "speaker": "周院長"},
    {"time": "09:50~10:20", "content": "從 4G 到 5G：行動通訊網路演進與關鍵技術", "speaker": "吳教授"},
    {"time": "10:20~10:50", "content": "邊緣運算在智慧交通系統中的應用實踐", "speaker": "蔡教授"},
    {"time": "10:50~11:10", "content": "Break", "speaker": "無"},
    {"time": "11:10~11:40", "content": "軟體定義網路與網路功能虛擬化技術探討", "speaker": "實驗團隊"},
    {"time": "11:40~12:10", "content": "5G 核心網路服務化架構設計與部署", "speaker": "實驗團隊"},
    {"time": "12:10~13:30", "content": "Lunch", "speaker": "無"},
    {"time": "13:30~14:00", "content": "智慧農業場域中的物聯網與無線感測應用", "speaker": "實驗團隊"},
    {"time": "14:00~14:30", "content": "異質網路環境下的頻譜共享與干擾管理", "speaker": "許教授"},
    {"time": "14:30~14:50", "content": "Break", "speaker": "無"},
    {"time": "14:50~15:30", "content": "O-RAN 非即時控制器 rApp 開發與部署實戰", "speaker": "實驗團隊"},
    {"time": "15:30~16:00", "content": "綜合座談與交流", "speaker": "實驗團隊"},
    {"time": "16:00~16:20", "content": "Break", "speaker": "無"},
    {"time": "16:20~17:00", "content": "Multi-Access Edge Computing for Low-Latency Industrial Applications", "speaker": "王博士"},
    {"time": "17:00~17:40", "content": "Graph Neural Networks for Wireless Network Optimization", "speaker": "王博士"},
    {"time": "17:40~18:10", "content": "Dinner", "speaker": "無"},
    {"time": "18:10~18:50", "content": "Semantic Communication in Next-Generation Wireless Networks", "speaker": "林教授"},
    {"time": "18:50~19:30", "content": "Reconfigurable Intelligent Surfaces for 6G Coverage Enhancement", "speaker": "林教授"},
    {"time": "19:30~20:00", "content": "Panel Discussion and Closing Remarks", "speaker": "實驗團隊"}
]

# 解析時間範圍
def parse_time_range(time_range):
    start_str, end_str = time_range.split('~')
    start = datetime.strptime(start_str, '%H:%M').time()
    end = datetime.strptime(end_str, '%H:%M').time()
    return start, end

# 檢查衝突
conflicts = []
for i, d1 in enumerate(data):
    s1, e1 = parse_time_range(d1['time'])
    for j, d2 in enumerate(data):
        if i != j:
            s2, e2 = parse_time_range(d2['time'])
            if max(s1, s2) < min(e1, e2):
                conflicts.append((i, j))

# 印出衝突提示
conflict_messages = set()
for i, j in conflicts:
    msg = f"衝突：{data[i]['content']} 和 {data[j]['content']}"
    if msg not in conflict_messages:
        print(msg)
        conflict_messages.add(msg)

# 創建 Excel 文件
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "課表"

# 標題行
ws['A1'] = '時間'
ws['B1'] = '內容'
ws['C1'] = '講者'

# 紅色填充
red_fill = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')

# 寫入數據
for idx, d in enumerate(data, start=2):
    ws[f'A{idx}'] = d['time']
    ws[f'B{idx}'] = d['content']
    ws[f'C{idx}'] = d['speaker']
    
    # 如果此活動涉及衝突，設置整行背景為紅色
    if any(i == idx-2 or j == idx-2 for i, j in conflicts):
        for col in ['A', 'B', 'C']:
            ws[f'{col}{idx}'].fill = red_fill

# 保存文件
wb.save('king.xlsx')
print("已生成 king.xlsx")