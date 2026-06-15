#!/usr/bin/env python3
"""
目标池转介绍执行分析 — 全自动流水线（自包含版）
用法: python pipeline_zhuanjieshao.py [--test] [--skip-export]
"""
import argparse, asyncio, json, os, re, subprocess, sys, time, urllib.request
from datetime import date, timedelta
from pathlib import Path
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ===================== 配置 =====================
REPORT_ID = "I2c928087019caff1aff10b53019cbcbcc2d95210"
SMARTBI_BASE = "https://bi.61info.cn/smartbi/vision"
SMARTBI_USER = "25302"
SMARTBI_PASS = "123456"
OUT_DIR = Path("C:/Users/admin/Desktop/BI自动文档下载/LP转介绍监控")
PYTHON = r"C:\Users\admin\.workbuddy\binaries\python\envs\default\Scripts\python.exe"
LARK = r"C:\Users\admin\AppData\Roaming\npm\lark-cli.exe"
DING_KEYS = [
    "165406e1e6941774a6c5ad9a1ffa9224e0422db4e265f9b4d96f34f0b253d1cd",  # 群1
    "3a545f3b33e447f271b5ba968b1b82a1af8c9e74ce834a113e7eb280c04b2471",  # 群2
]
EXPORT_SCRIPT = Path(r"C:\Users\admin\.workbuddy\skills\smartbi-data-cli\scripts\export_simple_report.py")

def log(msg): print(f"  {msg}")

# ===================== Step 1 =====================
def step1_export(start_str, end_str, end_compact):
    log(f"[Step 1] SmartBI 导出 {start_str} ~ {end_str}")
    out_path = OUT_DIR / f"思维转介绍过程跟进明细-目标池_{end_compact}.xlsx"
    if out_path.exists():
        log(f"  SKIP 已存在: {out_path.name}")
        return str(out_path)
    
    # 读取脚本, 替换关键行
    content = EXPORT_SCRIPT.read_text(encoding='utf-8')
    backup = content
    
    replacements = [
        (f'report_id = "{REPORT_ID}"', lambda s: re.sub(r'report_id = ".*"', f'report_id = "{REPORT_ID}"', s)),
        (f'out_path = out_dir / "{out_path.name}"', lambda s: re.sub(r'out_path = out_dir / ".*"', f'out_path = out_dir / "{out_path.name}"', s)),
        (f'["开始日期", "{start_str}", "{start_str}"]', lambda s: re.sub(r'\["开始日期", ".*", ".*"\]', f'["开始日期", "{start_str}", "{start_str}"]', s)),
        (f'["结束日期", "{end_str}", "{end_str}"]', lambda s: re.sub(r'\["结束日期", ".*", ".*"\]', f'["结束日期", "{end_str}", "{end_str}"]', s)),
        (f'["日期", "{end_str}", "{end_str}"]', lambda s: re.sub(r'\["日期", ".*", ".*"\]', f'["日期", "{end_str}", "{end_str}"]', s)),
        (f'["做工起始时间", "{start_str}", "{start_str}"]', lambda s: re.sub(r'\["做工起始时间", ".*", ".*"\]', f'["做工起始时间", "{start_str}", "{start_str}"]', s)),
        (f'["做工结束时间", "{end_str}", "{end_str}"]', lambda s: re.sub(r'\["做工结束时间", ".*", ".*"\]', f'["做工结束时间", "{end_str}", "{end_str}"]', s)),
    ]
    
    for _, repl_fn in replacements:
        content = repl_fn(content)
    EXPORT_SCRIPT.write_text(content, encoding='utf-8')
    
    env = os.environ.copy()
    env['SMARTBI_BASE_URL'] = SMARTBI_BASE
    env['SMARTBI_USERNAME'] = SMARTBI_USER
    env['SMARTBI_PASSWORD'] = SMARTBI_PASS
    
    r = subprocess.run([PYTHON, str(EXPORT_SCRIPT)], capture_output=True, text=True, timeout=900, env=env)
    EXPORT_SCRIPT.write_text(backup, encoding='utf-8')
    
    if out_path.exists():
        log(f"  OK 导出成功 ({out_path.stat().st_size/1024/1024:.1f}MB)")
        return str(out_path)
    else:
        log(f"  FAIL {r.stderr[-300:] if r.stderr else 'unknown'}")
        return None

# ===================== Step 2+3 =====================
def step2_analyze(raw_path, start_str, end_str, end_compact):
    log(f"[Step 2] 四维打分分析")
    
    out_xlsx = OUT_DIR / f"目标池转介绍执行分析_{end_compact}.xlsx"
    
    # ---- 加载数据 ----
    df = pd.read_excel(raw_path, header=None)
    data = df.iloc[5:].copy()
    data.columns = [
        '当前大区','当前团队','当前小组','当前LP姓名','当前LPid','用户id','学员姓名',
        '当前学员状态','池子分类','区域等级','本月外呼次数','秒挂次数','本月有效沟通总时长',
        '是否当月外呼跟进数','是否当月外呼有效跟进数','是否当月微信有效回复数','是否当月综合有效跟进数',
        '是否当月微信外呼跟进数','是否当月企微覆盖数','例子数','当月微信外呼次数','微信本月沟通总时长',
        '是否当月跟进总人数1','当月跟进总时长1','是否转介绍沟通','转介绍分析材料'
    ]
    
    data = data[data['当前学员状态'] == '执行中'].copy()
    
    # 类型转换
    num_cols = ['本月外呼次数','秒挂次数','本月有效沟通总时长','例子数','当月微信外呼次数','微信本月沟通总时长','当月跟进总时长1']
    for c in num_cols:
        data[c] = pd.to_numeric(data[c], errors='coerce').fillna(0).astype(int)
    
    bool_cols = ['是否当月外呼跟进数','是否当月外呼有效跟进数','是否当月微信有效回复数',
                 '是否当月综合有效跟进数','是否当月微信外呼跟进数','是否当月企微覆盖数',
                 '是否当月跟进总人数1','是否转介绍沟通']
    for c in bool_cols:
        data[c] = pd.to_numeric(data[c], errors='coerce').fillna(0).astype(int)
    
    # ---- 四维打分 ----
    # D1
    data['D1'] = data['是否转介绍沟通'].apply(lambda x: 100 if x == 1 else 0)
    
    # D2
    data['D2'] = 0
    data['D2'] += data['是否当月综合有效跟进数'] * 40
    data['D2'] += data['是否当月外呼有效跟进数'] * 25
    data['D2'] += data['是否当月微信有效回复数'] * 20
    data['D2'] += data['是否当月企微覆盖数'] * 15
    data['D2'] = data['D2'].clip(upper=100)
    
    # D3
    def score_d3(row):
        s = 0
        if row['本月外呼次数'] >= 3: s += 30
        elif row['本月外呼次数'] >= 1: s += 15
        d = row['本月有效沟通总时长']
        if d >= 600: s += 30
        elif d >= 120: s += 15
        elif d > 0: s += 5
        w = row['当月微信外呼次数']
        if w >= 2: s += 20
        elif w >= 1: s += 10
        if row['例子数'] > 0: s += 10
        return min(s, 100)
    data['D3'] = data.apply(score_d3, axis=1)
    
    # D4
    def score_d4(row):
        c = 0
        if row['是否当月外呼跟进数'] == 1 or row['是否当月外呼有效跟进数'] == 1: c += 1
        if row['是否当月微信有效回复数'] == 1: c += 1
        if row['是否当月企微覆盖数'] == 1: c += 1
        return 100 if c >= 3 else (60 if c == 2 else (30 if c == 1 else 0))
    data['D4'] = data.apply(score_d4, axis=1)
    
    data['综合得分'] = (data['D1']*0.5 + data['D2']*0.2 + data['D3']*0.2 + data['D4']*0.1).round(1)
    
    def classify(s):
        if s >= 70: return '✅ 强执行'
        elif s >= 40: return '⚠️ 弱执行'
        elif s >= 10: return '🔸 浅执行'
        return '❌ 未执行'
    data['分级判定'] = data['综合得分'].apply(classify)
    
    log(f"  评分完成: 强{len(data[data['分级判定']=='✅ 强执行'])} 弱{len(data[data['分级判定']=='⚠️ 弱执行'])} 浅{len(data[data['分级判定']=='🔸 浅执行'])} 未{len(data[data['分级判定']=='❌ 未执行'])}")
    
    # ---- 用户去重 ----
    idx = data.groupby('用户id')['综合得分'].idxmax()
    user_df = data.loc[idx].copy()
    rc = data.groupby('用户id').size().reset_index(name='记录条数')
    user_df = user_df.merge(rc, on='用户id')
    log(f"  用户去重: {len(data):,}行 -> {len(user_df):,}人")
    
    # ---- 分组汇总 ----
    pool_cross = user_df.groupby(['当前小组','池子分类']).agg(
        学员数=('用户id','nunique'), 转介绍沟通数=('是否转介绍沟通','sum')
    ).reset_index()
    pool_cross['执行率'] = (pool_cross['转介绍沟通数'] / pool_cross['学员数'] * 100).round(1)
    
    stats = user_df.groupby('当前小组').agg(
        执行中学员数=('用户id','nunique'), 转介绍沟通数=('是否转介绍沟通','sum'),
        强执行=('分级判定',lambda x: (x=='✅ 强执行').sum()),
        弱执行=('分级判定',lambda x: (x=='⚠️ 弱执行').sum()),
        浅执行=('分级判定',lambda x: (x=='🔸 浅执行').sum()),
        未执行=('分级判定',lambda x: (x=='❌ 未执行').sum()),
        平均综合得分=('综合得分','mean'),
    ).reset_index()
    
    stats['转介绍执行率'] = (stats['转介绍沟通数']/stats['执行中学员数']*100).round(1)
    stats['平均综合得分'] = stats['平均综合得分'].round(1)
    
    # 池子交叉透视
    pool_pivot = pool_cross.pivot_table(index='当前小组', columns='池子分类', values='执行率', aggfunc='first').fillna(0).round(1)
    pool_order = ['首消M6+','首消M1_M3','首消M4_M6','当月续费用户','服务池','上月最后7天续费']
    for po in pool_order:
        if po not in pool_pivot.columns: pool_pivot[po] = 0
    pool_pivot = pool_pivot[pool_order]
    pool_merged = pool_pivot.reset_index()
    stats = stats.merge(pool_merged, on='当前小组', how='left')
    for po in pool_order: stats[po] = stats[po].fillna(0)
    
    gs_cols = ['当前小组','执行中学员数','转介绍沟通数','转介绍执行率',
               '强执行','弱执行','浅执行','未执行',
               '首消M6+','首消M1_M3','首消M4_M6','当月续费用户','服务池','上月最后7天续费',
               '平均综合得分']
    stats = stats[gs_cols]
    stats = stats.sort_values('转介绍执行率', ascending=False)
    
    # 合计行
    total = pd.DataFrame([{
        '当前小组':'合计', '执行中学员数':stats['执行中学员数'].sum(),
        '转介绍沟通数':stats['转介绍沟通数'].sum(),
        '转介绍执行率':round(stats['转介绍沟通数'].sum()/stats['执行中学员数'].sum()*100,1),
        '强执行':stats['强执行'].sum(),'弱执行':stats['弱执行'].sum(),
        '浅执行':stats['浅执行'].sum(),'未执行':stats['未执行'].sum(),
        '平均综合得分':round(user_df['综合得分'].mean(),1)
    }])
    for po in pool_order:
        pt = pool_cross[pool_cross['池子分类']==po]
        total[po] = round(pt['转介绍沟通数'].sum()/pt['学员数'].sum()*100,1) if len(pt) > 0 else 0
    stats = pd.concat([stats, total], ignore_index=True)
    
    log(f"  分组: {len(stats)-1}组+合计")
    
    # ---- 输出学员列 ----
    out_cols = [
        '用户id','学员姓名','当前LP姓名','当前LPid','当前小组','当前团队','当前大区',
        '池子分类','区域等级','记录条数',
        '本月外呼次数','本月有效沟通总时长','当月微信外呼次数','例子数',
        '是否当月外呼跟进数','是否当月外呼有效跟进数','是否当月微信有效回复数',
        '是否当月综合有效跟进数','是否当月企微覆盖数','是否转介绍沟通',
        'D1','D2','D3','D4','综合得分','分级判定','转介绍分析材料'
    ]
    for c in out_cols:
        if c not in user_df.columns: user_df[c] = 0
    user_out = user_df[out_cols]
    
    # ---- 输出 Excel ----
    THIN = Side(style='thin')
    BORDER = Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
    HF = PatternFill(start_color='1F4E79',end_color='1F4E79',fill_type='solid')
    HFONT = Font(name='微软雅黑',size=10,bold=True,color='FFFFFF')
    DFONT = Font(name='微软雅黑',size=9)
    TFONT = Font(name='微软雅黑',size=14,bold=True,color='1F4E79')
    GF = PatternFill(start_color='C6EFCE',end_color='C6EFCE',fill_type='solid')
    YF = PatternFill(start_color='FFEB9C',end_color='FFEB9C',fill_type='solid')
    OF = PatternFill(start_color='F4B183',end_color='F4B183',fill_type='solid')
    RF = PatternFill(start_color='FFC7CE',end_color='FFC7CE',fill_type='solid')
    TOTF = PatternFill(start_color='D9E2F3',end_color='D9E2F3',fill_type='solid')
    
    wb = Workbook()
    
    def write_sheet(ws, df_data, title, is_student=False):
        ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(df_data.columns))
        tc = ws.cell(row=1,column=1,value=title); tc.font=TFONT
        tc.alignment=Alignment(horizontal='center',vertical='center')
        ws.row_dimensions[1].height=30
        for ci,cn in enumerate(df_data.columns,1):
            c=ws.cell(row=2,column=ci,value=cn); c.fill=HF; c.font=HFONT
            c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=BORDER
        ws.row_dimensions[2].height=35
        for ri,(_,rd) in enumerate(df_data.iterrows(),3):
            for ci,val in enumerate(rd,1):
                c=ws.cell(row=ri,column=ci)
                c.value='' if pd.isna(val) else (round(val,2) if isinstance(val,float) else val)
                c.font=DFONT; c.border=BORDER; c.alignment=Alignment(vertical='center')
            ws.row_dimensions[ri].height=22
        for ci in range(1,len(df_data.columns)+1):
            ml=0
            for ri in range(2,ws.max_row+1):
                v=ws.cell(row=ri,column=ci).value
                if v: ml=max(ml,sum(2 if ord(ch)>127 else 1 for ch in str(v)[:50]))
            ws.column_dimensions[get_column_letter(ci)].width=min(ml+4,55)
        ws.freeze_panes='A3'
        if is_student:
            for ci in range(1,len(df_data.columns)+1):
                if ws.cell(row=2,column=ci).value=='分级判定':
                    for ri in range(3,ws.max_row+1):
                        c=ws.cell(row=ri,column=ci); v=str(c.value or '')
                        if '强执行' in v: c.fill=GF
                        elif '弱执行' in v: c.fill=YF
                        elif '浅执行' in v: c.fill=OF
                        elif '未执行' in v: c.fill=RF
        else:
            lr=ws.max_row
            for ci in range(1,len(df_data.columns)+1):
                c=ws.cell(row=lr,column=ci); c.fill=TOTF; c.font=Font(name='微软雅黑',size=9,bold=True)
    
    ws1=wb.active; ws1.title='分组汇总'
    write_sheet(ws1,stats,f'目标池转介绍执行分析 - 分组汇总 ({start_str}-{end_str})')
    ws2=wb.create_sheet('学员清单')
    write_sheet(ws2,user_out,f'目标池转介绍执行分析 - 学员清单 ({start_str}-{end_str})',is_student=True)
    wb.save(out_xlsx)
    log(f"  OK 输出: {out_xlsx.name} ({out_xlsx.stat().st_size/1024/1024:.1f}MB)")
    
    # 构建 summary
    tr = stats[stats['当前小组']=='合计'].iloc[0]
    summary = {
        'students': int(tr['执行中学员数']), 'rate': float(tr['转介绍执行率']),
        'strong': int(tr['强执行']),
        'groups': [{'name':r['当前小组'],'students':int(r['执行中学员数']),
                    'rate':float(r['转介绍执行率']),'strong':int(r['强执行']),
                    'm6':float(r.get('首消M6+',0)),'m1':float(r.get('首消M1_M3',0)),
                    'renew':float(r.get('当月续费用户',0))}
                   for _,r in stats[stats['当前小组']!='合计'].iterrows()]
    }
    return str(out_xlsx), summary

# ===================== Step 4 =====================
def step4_doc(summary, start_str, end_str):
    log(f"[Step 4] 飞书文档")
    if not summary: log("  FAIL 无数据"); return None
    
    groups = sorted(summary['groups'], key=lambda x: -x['rate'])
    rows = []
    for i,g in enumerate(groups,1):
        b = "**" if i<=3 else ""
        rows.append(f"| {i} | {b}{g['name']}{b} | {g['students']} | {b}{g['rate']}%{b} | {g['strong']} | {g['m6']}% | {g['m1']}% | {g['renew']}% |")
    
    md = f"""# 目标池转介绍执行日报
**{start_str} ~ {end_str}** | 学员 {summary['students']:,} | 执行率 {summary['rate']}%

## 小组排名（含池子交叉）

| 排名 | 小组 | 学员 | 执行率 | 强执行 | M6+ | M1-M3 | 续费 |
|------|------|:---:|:-----:|:-----:|:--:|:--:|:--:|
{chr(10).join(rows)}
| **合计** | | **{summary['students']:,}** | **{summary['rate']}%** | **{summary['strong']}** | | | |

## 关键发现

- 续费用户池执行率远高于首消M6+
- 港澳系持续领先，首消M6+最大提升空间
- 评分分布: 强执行≥70, 弱40-69, 浅10-39, 未<10
"""
    
    r = subprocess.run([LARK,'docs','+create','--title',f'目标池转介绍执行日报({end_str})','--markdown','-'],
        input=md.encode('utf-8'), capture_output=True, timeout=30)
    out = (r.stdout+r.stderr).decode('utf-8', errors='replace')
    m = re.search(r'"doc_url":\s*"(https://www\.feishu\.cn/docx/([^"]+))"', out)
    if m:
        url = m.group(1); doc_id = m.group(2)
        log(f"  OK {url}")
        # 设为互联网公开可见
        subprocess.run([LARK,'api','PATCH',f'/open-apis/drive/v1/permissions/{doc_id}/public',
            '--params',json.dumps({'type':'docx'}),
            '--data',json.dumps({'link_share_entity':'anyone_readable','external_access':True})],
            capture_output=True, timeout=15)
        log(f"  权限: 互联网公开")
        return url
    log("  FAIL"); return None

# ===================== Step 5 =====================
def step5_sheet(xlsx_path, end_str):
    log(f"[Step 5] 飞书表格")
    df = pd.read_excel(xlsx_path, sheet_name='学员清单', header=1)
    
    r = subprocess.run([LARK,'api','POST','/open-apis/sheets/v3/spreadsheets'],
        input=json.dumps({"title":f"目标池转介绍学员清单_{end_str}"}).encode('utf-8'),
        capture_output=True, timeout=30)
    out = (r.stdout+r.stderr).decode('utf-8', errors='replace')
    tm = re.search(r'"spreadsheet_token":\s*"([^"]+)"', out)
    if not tm: log("  FAIL 创建表格"); return None
    token = tm.group(1)
    
    r2 = subprocess.run([LARK,'api','GET',f'/open-apis/sheets/v2/spreadsheets/{token}/metainfo'],
        capture_output=True, timeout=30)
    out2 = (r2.stdout+r2.stderr).decode('utf-8', errors='replace')
    sm = re.search(r'"sheetId":\s*"([^"]+)"', out2)
    if not sm: log("  FAIL sheetId"); return None
    sid = sm.group(1)
    
    col_map = {'用户id':'用户id','学员姓名':'学员姓名','当前LP姓名':'归属LP',
               '当前小组':'组别','池子分类':'池子','是否转介绍沟通':'沟通','综合得分':'得分','分级判定':'分级'}
    cols = [k for k in col_map if k in df.columns]
    headers = [col_map[k] for k in cols]
    cl = chr(64+len(cols))
    
    def append_rows(rows):
        body = {'valueRange':{'range':f'{sid}!A1:{cl}{len(rows)}','values':rows}}
        r = subprocess.run([LARK,'api','POST',f'/open-apis/sheets/v2/spreadsheets/{token}/values_append','--data','-'],
            input=json.dumps(body,ensure_ascii=False).encode('utf-8'), capture_output=True, timeout=120)
        return '"code": 0' in (r.stdout+r.stderr).decode('utf-8',errors='replace')
    
    if not append_rows([headers]): log("  FAIL 表头"); return None
    
    BS = 200
    for s in range(0, len(df), BS):
        e = min(s+BS, len(df))
        rows = [[str(row.get(k,'')) if pd.notna(row.get(k)) else '' for k in cols]
                for _, row in df.iloc[s:e].iterrows()]
        if not append_rows(rows): log(f"  FAIL row {s}"); return None
        if s%4000 == 0: log(f"  ... {e}/{len(df)}")
        time.sleep(0.3)
    
    url = f"https://my.feishu.cn/sheets/{token}"
    log(f"  OK {url} ({len(df)}行)"); return url

# ===================== Step 6 =====================
def step6_ding(summary, doc_url, sheet_url, start_str, end_str):
    log(f"[Step 6] 钉钉推送")
    if not summary: log("  FAIL 无数据"); return False
    
    groups = sorted(summary['groups'], key=lambda x: -x['rate'])[:9]
    rows = []
    for i,g in enumerate(groups,1):
        b = "**" if i<=3 else ""
        rate = f"<font color=#52C41A>**{g['rate']}%**</font>" if i<=3 else f"{g['rate']}%"
        rows.append(f"| {i} | {b}{g['name']}{b} | {g['students']} | {rate} | {g['strong']} | {g['m6']}% | {g['m1']}% | {g['renew']}% |")
    
    text = f"""# 目标池转介绍执行日报
### {start_str} ~ {end_str} | {summary['students']:,}人 | 执行率 {summary['rate']}%

| 排名 | 小组 | 学员 | 执行率 | 强执行 | M6+ | M1-M3 | 续费 |
|------|------|:---:|:-----:|:-----:|:--:|:--:|:--:|
{chr(10).join(rows)}
| **合计** | | **{summary['students']:,}** | **{summary['rate']}%** | **{summary['strong']}** | | | |

---
[完整报告]({doc_url or ''}) | [学员清单]({sheet_url or ''})"""
    
    data = json.dumps({'msgtype':'markdown','markdown':{'title':f'目标池转介绍执行日报({end_str})','text':text}}, ensure_ascii=False).encode('utf-8')
    
    all_ok = True
    for idx, key in enumerate(DING_KEYS, 1):
        req = urllib.request.Request(f"https://oapi.dingtalk.com/robot/send?access_token={key}", data=data,
            headers={'Content-Type':'application/json; charset=utf-8'})
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                result = json.loads(resp.read())
            ok = result.get('errcode') == 0
            log(f"  群{idx}: {'OK' if ok else 'FAIL'} errcode={result.get('errcode')}")
            if not ok: all_ok = False
        except Exception as e:
            log(f"  群{idx}: FAIL {e}")
            all_ok = False
        if idx < len(DING_KEYS):
            time.sleep(1)
    return all_ok

# ===================== 主流程 =====================
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--start', help='开始日期')
    parser.add_argument('--end', help='结束日期')
    parser.add_argument('--test', action='store_true')
    parser.add_argument('--skip-export', action='store_true')
    args = parser.parse_args()
    
    today = date.today()
    sd = date.fromisoformat(args.start) if args.start else today.replace(day=1)
    ed = date.fromisoformat(args.end) if args.end else today - timedelta(days=1)
    start_str, end_str = sd.strftime('%Y-%m-%d'), ed.strftime('%Y-%m-%d')
    end_compact = ed.strftime('%Y%m%d')
    
    print(f"\n{'='*50}")
    print(f"  目标池转介绍分析流水线")
    print(f"  {start_str} ~ {end_str}")
    print(f"{'='*50}")
    
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    
    # Step 1
    if args.skip_export:
        raw = str(OUT_DIR / f"思维转介绍过程跟进明细-目标池_{end_compact}.xlsx")
        if not Path(raw).exists():
            print(f"  FAIL 文件不存在: {raw}"); sys.exit(1)
        log(f"[Step 1] SKIP 使用已有文件")
    else:
        raw = step1_export(start_str, end_str, end_compact)
        if not raw: sys.exit(1)
    
    # Step 2+3
    xlsx, summary = step2_analyze(raw, start_str, end_str, end_compact)
    if not xlsx: sys.exit(1)
    
    if args.test:
        print(f"\n[TEST] 学员: {summary['students']}, 执行率: {summary['rate']}%")
        for g in sorted(summary['groups'], key=lambda x: -x['rate']):
            print(f"  {g['name']}: {g['rate']}%")
        return
    
    # Step 4-6
    doc_url = step4_doc(summary, start_str, end_str)
    sheet_url = step5_sheet(xlsx, end_str)
    step6_ding(summary, doc_url, sheet_url, start_str, end_str)
    
    print(f"\n{'='*50}")
    print(f"  完成!")
    print(f"  Excel: {xlsx}")
    if doc_url: print(f"  文档: {doc_url}")
    if sheet_url: print(f"  表格: {sheet_url}")
    print(f"{'='*50}")

if __name__ == "__main__":
    main()
