"""批量写入飞书表格 - stdin管道 + values_append"""
import pandas as pd, json, subprocess, time, sys

LARK = r'C:\Users\admin\AppData\Roaming\npm\lark-cli.exe'
TOKEN = 'ESXSsOSsEhDa7rtAFjAcMzuhnlH'
SID = 'cf453b'
NC = 8  # number of columns

df = pd.read_excel(r'C:\Users\admin\Desktop\BI自动文档下载\LP转介绍监控\目标池转介绍执行分析_20260609.xlsx', sheet_name='学员清单', header=1)
print(f'Read {len(df)} students')

col_map = {
    '用户id':'用户id','学员姓名':'学员姓名',
    '当前LP姓名':'归属LP','当前小组':'组别','池子分类':'池子',
    '是否转介绍沟通':'是否转介绍沟通','综合得分':'综合得分','分级判定':'分级判定'
}
cols = [k for k in col_map if k in df.columns]

def append_rows(rows, batch_num):
    """Append rows via stdin pipe to lark-cli"""
    # Build body
    col_letter = chr(64 + len(cols))
    body = {'valueRange': {'range': f'{SID}!A1:{col_letter}{len(rows)}', 'values': rows}}
    json_str = json.dumps(body, ensure_ascii=False)
    
    # Use subprocess with stdin pipe
    r = subprocess.run(
        [LARK, 'api', 'POST',
         f'/open-apis/sheets/v2/spreadsheets/{TOKEN}/values_append',
         '--data', '-'],
        input=json_str.encode('utf-8'), capture_output=True, timeout=120
    )
    combined = (r.stdout + r.stderr).decode('utf-8', errors='replace')
    if '"code": 0' in combined and '"updates"' in combined:
        # Extract updatedRows for progress
        import re
        m = re.search(r'"updatedRows":\s*(\d+)', combined)
        return {'code': 0, 'updatedRows': int(m.group(1)) if m else 1}
    return {'code': -1, 'msg': combined[:500]}

# Write header first
print('Writing header...')
r = append_rows([[col_map[k] for k in cols]], 0)
if r.get('code') != 0:
    print(f'Header fail')
    sys.exit(1)
print(f'  Header OK ({r.get("updatedRows",1)} row)')

# Batch write data
BS = 200
batches = 1
for start in range(0, len(df), BS):
    end = min(start + BS, len(df))
    rows = [[str(row.get(k,'')) if pd.notna(row.get(k)) else '' for k in cols] for _, row in df.iloc[start:end].iterrows()]
    r = append_rows(rows, batches)
    if r.get('code') != 0:
        print(f'Batch {batches+1} FAIL at row ~{start+1}')
        break
    batches += 1
    updated = r.get('updatedRows', 1)
    if batches % 20 == 0:
        print(f'  {end}/{len(df)} rows ({batches} batches, +{updated})')
    time.sleep(0.3)

print(f'\nDone: {len(df)}+header rows, {batches} API calls')
print(f'https://my.feishu.cn/sheets/{TOKEN}')
