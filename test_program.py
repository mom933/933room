# -*- coding: utf-8 -*-
import pandas as pd
import os
import ctypes
import requests

def get_desktop_path():
    try:
        CSIDL_DESKTOP = 0
        SHGFP_TYPE_CURRENT = 0
        buf = ctypes.create_unicode_buffer(260)
        ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_DESKTOP, None, SHGFP_TYPE_CURRENT, buf)
        return buf.value
    except:
        return os.path.join(os.path.expanduser("~"), "Desktop")

print("=" * 50)
print("网页表格提取工具 - 测试版")
print("=" * 50)
print()

url = "https://companiesmarketcap.com/"
print(f"正在获取: {url}")

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
}

print("发送请求...")
response = requests.get(url, headers=headers, timeout=60)
print(f"状态码: {response.status_code}")

print("解析表格...")
tables = pd.read_html(response.text)
print(f"找到 {len(tables)} 个表格")

not_empty = 0
for i, df in enumerate(tables, 1):
    if len(df) > 0:
        not_empty += 1
        print(f"  表格{i}: {df.shape[0]} 行 x {df.shape[1]} 列")
        print(f"    表头: {list(df.columns)[:5]}...")

print()

desktop = get_desktop_path()
output_path = os.path.join(desktop, "网页表格数据_测试.xlsx")
print(f"保存到: {output_path}")

with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    for i, df in enumerate(tables, 1):
        if len(df) > 0:
            if isinstance(df.columns, pd.MultiIndex):
                df.columns = ['_'.join(col).strip('_') for col in df.columns.values]
            
            df.to_excel(writer, index=False, sheet_name=f'表格{i}')

print()
print("✅ 测试成功！")
print(f"文件已保存到桌面！")
print("=" * 50)
