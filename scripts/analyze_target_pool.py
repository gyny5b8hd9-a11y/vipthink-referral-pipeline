#!/usr/bin/env python3
"""
目标池转介绍执行分析 — 四维打分模型
分析范围：当前学员状态=执行中，用户维度去重
"""
import pandas as pd
import numpy as np
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ===================== 配置 =====================
INPUT_FILE = r"C:\Users\admin\Desktop\BI自动文档下载\LP转介绍监控\思维转介绍过程跟进明细-目标池_20260609.xlsx"
OUTPUT_FILE = r"C:\Users\admin\Desktop\BI自动文档下载\LP转介绍监控\目标池转介绍执行分析_20260609.xlsx"

# ===================== 加载 =====================
print("[1/5] 加载数据...")
df = pd.read_excel(INPUT_FILE, header=None)
data = df.iloc[5:].copy()
data.columns = [
    '当前大区','当前团队','当前小组','当前LP姓名','当前LPid','用户id','学员姓名',
    '当前学员状态','池子分类','区域等级','本月外呼次数','秒挂次数','本月有效沟通总时长',
    '是否当月外呼跟进数','是否当月外呼有效跟进数','是否当月微信有效回复数','是否当月综合有效跟进数',
    '是否当月微信外呼跟进数','是否当月企微覆盖数','例子数','当月微信外呼次数','微信本月沟通总时长',
    '是否当月跟进总人数（系统+企微）','当月跟进总时长（系统+企微）','是否转介绍沟通','转介绍分析材料'
]

# 筛选：执行中
data = data[data['当前学员状态'] == '执行中'].copy()
print(f"  执行中学员行数: {len(data)}")

# 类型转换
num_cols = ['本月外呼次数','秒挂次数','本月有效沟通总时长','例子数','当月微信外呼次数','微信本月沟通总时长','当月跟进总时长（系统+企微）']
for c in num_cols:
    data[c] = pd.to_numeric(data[c], errors='coerce').fillna(0).astype(int)

bool_cols = ['是否当月外呼跟进数','是否当月外呼有效跟进数','是否当月微信有效回复数',
             '是否当月综合有效跟进数','是否当月微信外呼跟进数','是否当月企微覆盖数',
             '是否当月跟进总人数（系统+企微）','是否转介绍沟通']
for c in bool_cols:
    data[c] = pd.to_numeric(data[c], errors='coerce').fillna(0).astype(int)

# ===================== 四维打分 =====================
print("[2/5] 四维打分...")

# D1: 转介绍执行 (50%)
data['D1_转介绍执行'] = data['是否转介绍沟通'].apply(lambda x: 100 if x == 1 else 0)

# D2: 跟进触达质量 (20%)
def score_d2(row):
    s = 0
    if row['是否当月综合有效跟进数'] == 1:
        s += 40
    if row['是否当月外呼有效跟进数'] == 1:
        s += 25
    if row['是否当月微信有效回复数'] == 1:
        s += 20
    if row['是否当月企微覆盖数'] == 1:
        s += 15
    return min(s, 100)

data['D2_跟进触达'] = data.apply(score_d2, axis=1)

# D3: 沟通投入度 (20%)
def score_d3(row):
    s = 0
    outcall = row['本月外呼次数']
    if outcall >= 3:
        s += 30
    elif outcall >= 1:
        s += 15
    duration = row['本月有效沟通总时长']
    if duration >= 600:
        s += 30
    elif duration >= 120:
        s += 15
    elif duration > 0:
        s += 5
    wechat = row['当月微信外呼次数']
    if wechat >= 2:
        s += 20
    elif wechat >= 1:
        s += 10
    if row['例子数'] > 0:
        s += 10
    return min(s, 100)

data['D3_沟通投入'] = data.apply(score_d3, axis=1)

# D4: 渠道覆盖广度 (10%)
def score_d4(row):
    coverage = 0
    if row['是否当月外呼跟进数'] == 1 or row['是否当月外呼有效跟进数'] == 1:
        coverage += 1
    if row['是否当月微信有效回复数'] == 1:
        coverage += 1
    if row['是否当月企微覆盖数'] == 1:
        coverage += 1
    if coverage >= 3:
        return 100
    elif coverage == 2:
        return 60
    elif coverage == 1:
        return 30
    else:
        return 0

data['D4_渠道覆盖'] = data.apply(score_d4, axis=1)

# 综合得分
data['综合得分'] = (
    data['D1_转介绍执行'] * 0.50 +
    data['D2_跟进触达'] * 0.20 +
    data['D3_沟通投入'] * 0.20 +
    data['D4_渠道覆盖'] * 0.10
).round(1)

# 分级
def classify(score):
    if score >= 70:
        return '✅ 强执行'
    elif score >= 40:
        return '⚠️ 弱执行'
    elif score >= 10:
        return '🔸 浅执行'
    else:
        return '❌ 未执行'

data['分级判定'] = data['综合得分'].apply(classify)

# ===================== 用户维度去重 =====================
print("[3/5] 用户去重...")

# 按用户取综合得分最高的行
idx = data.groupby('用户id')['综合得分'].idxmax()
user_df = data.loc[idx].copy()

# 保留行数信息
row_count = data.groupby('用户id').size().reset_index(name='记录条数')
user_df = user_df.merge(row_count, on='用户id')

print(f"  执行中行数: {len(data)}, 去重用户: {len(user_df)}")

# 整理输出列
out_cols = [
    '用户id', '学员姓名', '当前LP姓名', '当前LPid', '当前小组', '当前团队', '当前大区',
    '池子分类', '区域等级', '记录条数',
    '本月外呼次数', '本月有效沟通总时长', '当月微信外呼次数', '例子数',
    '是否当月外呼跟进数', '是否当月外呼有效跟进数', '是否当月微信有效回复数',
    '是否当月综合有效跟进数', '是否当月企微覆盖数',
    '是否转介绍沟通',
    'D1_转介绍执行', 'D2_跟进触达', 'D3_沟通投入', 'D4_渠道覆盖',
    '综合得分', '分级判定',
    '转介绍分析材料'
]

for c in out_cols:
    if c not in user_df.columns:
        user_df[c] = 0

user_df = user_df[out_cols]

# ===================== 分组汇总 =====================
print("[4/5] 分组汇总...")

def build_group_stats(df):
    """按当前小组汇总"""
    stats = df.groupby('当前小组').agg(
        执行中学员数=('用户id', 'nunique'),
        转介绍沟通数=('是否转介绍沟通', 'sum'),
        强执行=('分级判定', lambda x: (x == '✅ 强执行').sum()),
        弱执行=('分级判定', lambda x: (x == '⚠️ 弱执行').sum()),
        浅执行=('分级判定', lambda x: (x == '🔸 浅执行').sum()),
        未执行=('分级判定', lambda x: (x == '❌ 未执行').sum()),
        平均综合得分=('综合得分', 'mean'),
        平均外呼次数=('本月外呼次数', 'mean'),
        平均沟通时长s=('本月有效沟通总时长', 'mean'),
    ).reset_index()

    stats['转介绍执行率'] = (stats['转介绍沟通数'] / stats['执行中学员数'] * 100).round(1)
    stats['强执行率'] = (stats['强执行'] / stats['执行中学员数'] * 100).round(1)
    stats['平均综合得分'] = stats['平均综合得分'].round(1)
    stats['平均外呼次数'] = stats['平均外呼次数'].round(1)
    stats['平均沟通时长s'] = stats['平均沟通时长s'].round(0).astype(int)

    # 外呼跟进率
    stats['外呼跟进率'] = (df.groupby('当前小组')['是否当月外呼跟进数'].sum() / 
                        df.groupby('当前小组')['用户id'].nunique() * 100).round(1).values
    stats['外呼跟进率'] = round(stats['外呼跟进率'], 1)

    # 有效沟通率
    stats['有效沟通率'] = (df.groupby('当前小组')['是否当月综合有效跟进数'].sum() / 
                        df.groupby('当前小组')['用户id'].nunique() * 100).round(1).values

    stats = stats.sort_values('转介绍执行率', ascending=False)

    # 合计行
    total = pd.DataFrame([{
        '当前小组': '合计',
        '执行中学员数': stats['执行中学员数'].sum(),
        '转介绍沟通数': stats['转介绍沟通数'].sum(),
        '强执行': stats['强执行'].sum(),
        '弱执行': stats['弱执行'].sum(),
        '浅执行': stats['浅执行'].sum(),
        '未执行': stats['未执行'].sum(),
        '平均综合得分': round(df['综合得分'].mean(), 1),
        '平均外呼次数': round(df['本月外呼次数'].mean(), 1),
        '平均沟通时长s': int(df['本月有效沟通总时长'].mean()),
        '转介绍执行率': round(stats['转介绍沟通数'].sum() / stats['执行中学员数'].sum() * 100, 1),
        '强执行率': round(stats['强执行'].sum() / stats['执行中学员数'].sum() * 100, 1),
        '外呼跟进率': round(df['是否当月外呼跟进数'].sum() / len(df) * 100, 1),
        '有效沟通率': round(df['是否当月综合有效跟进数'].sum() / len(df) * 100, 1),
    }])
    return pd.concat([stats, total], ignore_index=True)

group_stats = build_group_stats(user_df)

# 池子分类交叉
def build_pool_cross(df):
    cross = df.groupby(['当前小组', '池子分类']).agg(
        学员数=('用户id', 'nunique'),
        转介绍沟通数=('是否转介绍沟通', 'sum'),
    ).reset_index()
    cross['执行率'] = (cross['转介绍沟通数'] / cross['学员数'] * 100).round(1)
    return cross

pool_cross = build_pool_cross(user_df)

# 将池子交叉融入分组汇总表
pool_pivot = pool_cross.pivot_table(
    index='当前小组', columns='池子分类', values='执行率', aggfunc='first'
).fillna(0).round(1)

pool_order = ['首消M6+', '首消M1_M3', '首消M4_M6', '当月续费用户', '服务池', '上月最后7天续费']
for po in pool_order:
    if po not in pool_pivot.columns:
        pool_pivot[po] = 0
pool_pivot = pool_pivot[pool_order]

# 将池子执行率合并到 group_stats
pool_merged = pool_pivot.reset_index()
group_stats = group_stats.merge(pool_merged, on='当前小组', how='left')
for po in pool_order:
    group_stats[po] = group_stats[po].fillna(0).round(1)

# 重新排序列
gs_cols = ['当前小组','执行中学员数','转介绍沟通数','转介绍执行率',
           '强执行','弱执行','浅执行','未执行',
           '首消M6+','首消M1_M3','首消M4_M6','当月续费用户','服务池','上月最后7天续费',
           '平均综合得分','平均外呼次数','平均沟通时长s','外呼跟进率','有效沟通率']
group_stats = group_stats[gs_cols]

# 合计行补池子数据
total_row = group_stats.iloc[-1].copy()
for po in pool_order:
    pool_total = pool_cross[pool_cross['池子分类'] == po]
    if len(pool_total) > 0:
        total_row[po] = round(pool_total['转介绍沟通数'].sum() / pool_total['学员数'].sum() * 100, 1)
    else:
        total_row[po] = 0
group_stats.iloc[-1] = total_row

# ===================== 输出 Excel =====================
print("[5/5] 生成 Excel...")

THIN = Side(style='thin')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
HEADER_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
DATA_FONT = Font(name='微软雅黑', size=9)
TITLE_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F4E79')
GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
YELLOW_FILL = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
ORANGE_FILL = PatternFill(start_color='F4B183', end_color='F4B183', fill_type='solid')
RED_FILL = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
TOTAL_FILL = PatternFill(start_color='D9E2F3', end_color='D9E2F3', fill_type='solid')

wb = Workbook()

def write_sheet(ws, df_data, title_text, freeze_row=3, is_student=False, is_pool_cross=False):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df_data.columns))
    tc = ws.cell(row=1, column=1, value=title_text)
    tc.font = TITLE_FONT
    tc.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    for ci, cn in enumerate(df_data.columns, 1):
        c = ws.cell(row=2, column=ci, value=cn)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[2].height = 35
    
    for ri, (_, rd) in enumerate(df_data.iterrows(), 3):
        for ci, val in enumerate(rd, 1):
            c = ws.cell(row=ri, column=ci)
            if pd.isna(val):
                c.value = ''
            elif isinstance(val, float):
                c.value = round(val, 2) if abs(val) < 10000 else int(val)
            else:
                c.value = val
            c.font = DATA_FONT
            c.border = BORDER
            c.alignment = Alignment(vertical='center')
        ws.row_dimensions[ri].height = 22
    
    # 列宽
    for ci in range(1, len(df_data.columns) + 1):
        ml = 0
        for ri in range(2, ws.max_row + 1):
            v = ws.cell(row=ri, column=ci).value
            if v:
                cl = sum(2 if ord(ch) > 127 else 1 for ch in str(v)[:50])
                ml = max(ml, cl)
        ws.column_dimensions[get_column_letter(ci)].width = min(ml + 4, 55)
    
    ws.freeze_panes = f'A{freeze_row}'
    
    if is_student:
        # 分级上色
        gc = None
        for ci in range(1, len(df_data.columns) + 1):
            if ws.cell(row=2, column=ci).value == '分级判定':
                gc = ci; break
        if gc:
            for ri in range(3, ws.max_row + 1):
                c = ws.cell(row=ri, column=gc)
                v = str(c.value) if c.value else ''
                if '强执行' in v: c.fill = GREEN_FILL
                elif '弱执行' in v: c.fill = YELLOW_FILL
                elif '浅执行' in v: c.fill = ORANGE_FILL
                elif '未执行' in v: c.fill = RED_FILL
    
    # 合计行高亮
    if not is_student and not is_pool_cross:
        lr = ws.max_row
        for ci in range(1, len(df_data.columns) + 1):
            c = ws.cell(row=lr, column=ci)
            c.fill = TOTAL_FILL
            c.font = Font(name='微软雅黑', size=9, bold=True)

# Sheet1: 分组汇总
ws1 = wb.active
ws1.title = '分组汇总'
write_sheet(ws1, group_stats, '目标池转介绍执行分析 — 分组汇总（含池子交叉 | 2026.06.01-06.09）')

# Sheet2: 学员清单
ws2 = wb.create_sheet('学员清单')
write_sheet(ws2, user_df, '目标池转介绍执行分析 — 学员清单（执行中 | 2026.06.01-06.09）', is_student=True)
wb.save(OUTPUT_FILE)
print(f"\n✅ 输出: {OUTPUT_FILE}")
print(f"   Sheet1 分组汇总: {len(group_stats)} 行")
print(f"   Sheet2 学员清单: {len(user_df)} 行")
print(f"\n===== 得分分布 =====")
print(user_df['分级判定'].value_counts().to_string())
print(f"\n===== 各小组执行率 =====")
for _, r in group_stats.iterrows():
    pools = ' | '.join([f"{po}={r[po]}%" for po in pool_order if r[po] > 0])
    print(f"  {r['当前小组']}: {r['转介绍执行率']}% [{pools}]")
raise SystemExit(0)

# --- 以下为废弃代码, 不执行 ---
_dummy = pool_cross.pivot_table(
    index='当前小组', columns='池子分类', values='执行率', aggfunc='first'
).fillna(0).round(1).reset_index()
# 重新排列池子
pool_order = ['首消M6+', '首消M1_M3', '首消M4_M6', '当月续费用户', '服务池', '上月最后7天续费']
for po in pool_order:
    if po not in pool_cross_pivot.columns:
        pool_cross_pivot[po] = 0
pool_cross_pivot = pool_cross_pivot[['当前小组'] + pool_order]
# 写入 sheet1 的池子交叉区（从第2行+组数+合计+2行空开始）
start_row = len(group_stats) + 4
ws1.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(pool_cross_pivot.columns))
tc2 = ws1.cell(row=start_row, column=1, value='▼ 按池子分类交叉 — 转介绍执行率(%)')
tc2.font = Font(name='微软雅黑', size=12, bold=True, color='1F4E79')
tc2.alignment = Alignment(horizontal='left', vertical='center')
ws1.row_dimensions[start_row].height = 25

for ci, cn in enumerate(pool_cross_pivot.columns, 1):
    c = ws1.cell(row=start_row + 1, column=ci, value=cn)
    c.fill = HEADER_FILL
    c.font = HEADER_FONT
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border = BORDER

for ri, (_, rd) in enumerate(pool_cross_pivot.iterrows(), start_row + 2):
    for ci, val in enumerate(rd, 1):
        c = ws1.cell(row=ri, column=ci)
        c.value = val
        c.font = DATA_FONT
        c.border = BORDER
        c.alignment = Alignment(vertical='center')
    ws1.row_dimensions[ri].height = 22

# Sheet2: 学员清单
ws2 = wb.create_sheet('学员清单')
write_sheet(ws2, user_df, '目标池转介绍执行分析 — 学员清单（执行中 | 2026.06.01-06.09）', is_student=True)

wb.save(OUTPUT_FILE)

# ===================== 结果汇报 =====================
print(f"\n✅ 输出: {OUTPUT_FILE}")
print(f"   Sheet1 分组汇总: {len(group_stats)} 行（含合计 + 池子交叉）")
print(f"   Sheet2 学员清单: {len(user_df)} 行")
print(f"\n===== 得分分布 =====")
print(user_df['分级判定'].value_counts().to_string())
print(f"\n===== 各小组转介绍执行率 =====")
for _, r in group_stats.iterrows():
    print(f"  {r['当前小组']}: {r['转介绍执行率']}% ({int(r['转介绍沟通数'])}/{int(r['执行中学员数'])})")
print(f"\n===== 池子交叉执行率 =====")
for _, r in pool_cross.iterrows():
    print(f"  {r['当前小组']} | {r['池子分类']}: {r['执行率']}% ({int(r['转介绍沟通数'])}/{int(r['学员数'])})")
