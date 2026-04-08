from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference, PieChart
from openpyxl.utils import get_column_letter

wb = load_workbook('/home/claude/analysis_dashboard.xlsx')

# 新しいダッシュボードシートを作成
if 'ダッシュボード' in wb.sheetnames:
    del wb['ダッシュボード']
    
ws_dash = wb.create_sheet('ダッシュボード', 1)

# スタイル定義
header_fill = PatternFill(start_color="203864", end_color="203864", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=12, name="Arial")
section_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
section_font = Font(bold=True, color="FFFFFF", size=11, name="Arial")
alert_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
success_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
warning_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
info_fill = PatternFill(start_color="B4C7E7", end_color="B4C7E7", fill_type="solid")
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# タイトル
ws_dash['A1'] = '顧客課題診断ダッシュボード'
ws_dash['A1'].font = Font(bold=True, size=16, name="Arial", color="FFFFFF")
ws_dash['A1'].fill = header_fill
ws_dash['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws_dash.merge_cells('A1:H1')
ws_dash.row_dimensions[1].height = 30

# 顧客情報セクション
row = 3
ws_dash[f'A{row}'] = '顧客基本情報'
ws_dash[f'A{row}'].font = section_font
ws_dash[f'A{row}'].fill = section_fill
ws_dash.merge_cells(f'A{row}:D{row}')

row += 1
ws_dash[f'A{row}'] = '顧客名'
ws_dash[f'B{row}'] = "=IF('01_顧客ヒアリング'!C4<>\"\", '01_顧客ヒアリング'!C4, \"未入力\")"
ws_dash[f'C{row}'] = '業界'
ws_dash[f'D{row}'] = "=IF('01_顧客ヒアリング'!C5<>\"\", '01_顧客ヒアリング'!C5, \"未入力\")"

for col in ['A', 'C']:
    ws_dash[f'{col}{row}'].fill = info_fill
    ws_dash[f'{col}{row}'].font = Font(bold=True, name="Arial")

row += 1
ws_dash[f'A{row}'] = 'ヒアリング日'
ws_dash[f'B{row}'] = "=IF('01_顧客ヒアリング'!C7<>\"\", '01_顧客ヒアリング'!C7, \"未入力\")"
ws_dash[f'C{row}'] = '担当者'
ws_dash[f'D{row}'] = "=IF('01_顧客ヒアリング'!C6<>\"\", '01_顧客ヒアリング'!C6, \"未入力\")"

for col in ['A', 'C']:
    ws_dash[f'{col}{row}'].fill = info_fill
    ws_dash[f'{col}{row}'].font = Font(bold=True, name="Arial")

# 課題サマリーセクション
row = 8
ws_dash[f'A{row}'] = '選択された課題'
ws_dash[f'A{row}'].font = section_font
ws_dash[f'A{row}'].fill = section_fill
ws_dash.merge_cells(f'A{row}:D{row}')

# 課題カテゴリの数式ベース集計
row += 1
categories = [
    ('集客課題', 11, 15, 'FF6B6B'),
    ('転換課題', 17, 21, 'FFC000'),
    ('分析・戦略課題', 23, 27, '4ECDC4'),
    ('運用課題', 29, 33, '9B59B6'),
    ('ブランド・コンテンツ課題', 35, 39, 'E91E63')
]

ws_dash[f'A{row}'] = '課題カテゴリ'
ws_dash[f'B{row}'] = '選択数'
ws_dash[f'C{row}'] = '優先度'
ws_dash[f'D{row}'] = '推奨サービス'

for col in ['A', 'B', 'C', 'D']:
    ws_dash[f'{col}{row}'].fill = info_fill
    ws_dash[f'{col}{row}'].font = Font(bold=True, name="Arial")
    ws_dash[f'{col}{row}'].alignment = Alignment(horizontal='center')

row += 1
start_data_row = row

for category, start_row, end_row, color in categories:
    ws_dash[f'A{row}'] = category
    # チェックボックスの数をカウント（C列に入力があればカウント）
    ws_dash[f'B{row}'] = f"=COUNTA('01_顧客ヒアリング'!C{start_row}:C{end_row})"
    ws_dash[f'C{row}'].fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    
    # サービス推奨
    if category == '集客課題':
        ws_dash[f'D{row}'] = 'SEO / AD/デジタル広告'
    elif category == '転換課題':
        ws_dash[f'D{row}'] = '制作 / LPO改善'
    elif category == '分析・戦略課題':
        ws_dash[f'D{row}'] = 'WEB解析 / 全体戦略'
    elif category == '運用課題':
        ws_dash[f'D{row}'] = 'インハウス支援 / CMO代行'
    else:
        ws_dash[f'D{row}'] = 'コンテンツマーケティング / SNS・PR'
    
    ws_dash[f'A{row}'].fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    ws_dash[f'A{row}'].font = Font(color="FFFFFF", name="Arial")
    
    for col in ['A', 'B', 'C', 'D']:
        ws_dash[f'{col}{row}'].border = border
    
    row += 1

# 推奨アクションセクション
row += 1
ws_dash[f'F{3}'] = '推奨アクション'
ws_dash[f'F{3}'].font = section_font
ws_dash[f'F{3}'].fill = section_fill
ws_dash.merge_cells(f'F{3}:H{3}')

action_row = 4
actions = [
    ('優先度高', "=IF(B10>=2, \"集客課題の詳細分析を実施\", IF(B11>=2, \"CVR改善施策の検討\", IF(B12>=2, \"データ活用環境の整備\", \"課題の優先順位を顧客と確認\")))", 'FF6B6B'),
    ('次のステップ', "=IF(COUNTA('01_顧客ヒアリング'!C4:C7)<4, \"ヒアリング情報を完成させる\", \"02_分析手法マッピングで詳細確認\")", 'FFC000'),
    ('提案方針', "=IF(COUNTA(B10:B14)>=3, \"統合的な全体戦略を提案\", IF(COUNTA(B10:B14)>=1, \"課題特化型の施策提案\", \"再ヒアリングが必要\"))", '4ECDC4')
]

for action_title, formula, color in actions:
    ws_dash[f'F{action_row}'] = action_title
    ws_dash[f'F{action_row}'].fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    ws_dash[f'F{action_row}'].font = Font(color="FFFFFF", bold=True, name="Arial")
    ws_dash[f'F{action_row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws_dash[f'G{action_row}'] = formula
    ws_dash.merge_cells(f'G{action_row}:H{action_row}')
    ws_dash[f'G{action_row}'].alignment = Alignment(vertical='center', wrap_text=True)
    ws_dash[f'G{action_row}'].border = border
    
    ws_dash.row_dimensions[action_row].height = 40
    action_row += 1

# データ保有状況セクション
row = action_row + 1
ws_dash[f'F{row}'] = 'データ保有状況'
ws_dash[f'F{row}'].font = section_font
ws_dash[f'F{row}'].fill = section_fill
ws_dash.merge_cells(f'F{row}:H{row}')

row += 1
data_sources = [
    ('GA4/Analytics', 38),
    ('Search Console', 39),
    ('広告データ', 40),
    ('CRM/MA', 41),
    ('売上データ', 42)
]

for data_name, data_row in data_sources:
    ws_dash[f'F{row}'] = data_name
    ws_dash[f'G{row}'] = f"=IF('01_顧客ヒアリング'!D{data_row}<>\"\", \"✓\", \"✗\")"
    ws_dash[f'G{row}'].alignment = Alignment(horizontal='center', vertical='center')
    ws_dash[f'G{row}'].font = Font(size=14, name="Arial")
    
    # 条件付き書式の代わりに数式で色分け
    ws_dash[f'H{row}'] = f"=IF('01_顧客ヒアリング'!D{data_row}<>\"\", \"保有\", \"なし\")"
    
    for col in ['F', 'G', 'H']:
        ws_dash[f'{col}{row}'].border = border
    
    row += 1

# 提案進捗トラッカー
row += 1
ws_dash[f'A{row}'] = '提案進捗'
ws_dash[f'A{row}'].font = section_font
ws_dash[f'A{row}'].fill = section_fill
ws_dash.merge_cells(f'A{row}:H{row}')

row += 1
steps = [
    'ヒアリング完了',
    '課題分析完了',
    'サービス選定完了',
    '提案書作成中',
    '提案完了'
]

ws_dash[f'A{row}'] = 'ステップ'
ws_dash[f'B{row}'] = 'ステータス'
ws_dash[f'C{row}'] = '確認事項'
ws_dash[f'D{row}'] = '完了日'

for col in ['A', 'B', 'C', 'D']:
    ws_dash[f'{col}{row}'].fill = info_fill
    ws_dash[f'{col}{row}'].font = Font(bold=True, name="Arial")
    ws_dash[f'{col}{row}'].alignment = Alignment(horizontal='center')

ws_dash.merge_cells(f'C{row}:C{row}')

row += 1
checklist = [
    '基本情報・課題を全て入力',
    '優先課題を特定',
    '推奨サービスを確認',
    '提案資料を作成',
    '顧客承認を取得'
]

for step, check in zip(steps, checklist):
    ws_dash[f'A{row}'] = step
    ws_dash[f'B{row}'].fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_dash[f'C{row}'] = check
    ws_dash[f'D{row}'].fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    
    for col in ['A', 'B', 'C', 'D']:
        ws_dash[f'{col}{row}'].border = border
        ws_dash[f'{col}{row}'].alignment = Alignment(vertical='center')
    
    row += 1

# 列幅設定
ws_dash.column_dimensions['A'].width = 20
ws_dash.column_dimensions['B'].width = 12
ws_dash.column_dimensions['C'].width = 18
ws_dash.column_dimensions['D'].width = 25
ws_dash.column_dimensions['E'].width = 3
ws_dash.column_dimensions['F'].width = 18
ws_dash.column_dimensions['G'].width = 15
ws_dash.column_dimensions['H'].width = 20

# 注釈追加
row += 2
ws_dash[f'A{row}'] = '使い方：01_顧客ヒアリングシートに情報を入力すると、このダッシュボードが自動更新されます'
ws_dash[f'A{row}'].font = Font(italic=True, size=9, name="Arial", color="808080")
ws_dash.merge_cells(f'A{row}:H{row}')

# 保存
wb.save('/home/claude/analysis_dashboard_with_dashboard.xlsx')
print("ダッシュボードシート追加完了")
