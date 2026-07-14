import pandas as pd
import requests
import os
import ctypes

def get_desktop_path():
    try:
        CSIDL_DESKTOP = 0
        SHGFP_TYPE_CURRENT = 0
        buf = ctypes.create_unicode_buffer(260)
        ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_DESKTOP, None, SHGFP_TYPE_CURRENT, buf)
        return buf.value
    except:
        return os.path.join(os.path.expanduser("~"), "Desktop")

print('正在尝试获取网页...')
url = 'https://companiesmarketcap.com/'
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
}

response = requests.get(url, headers=headers, timeout=30)
print(f'状态码: {response.status_code}')

print('尝试提取表格...')
tables = pd.read_html(response.text)
print(f'找到 {len(tables)} 个表格')

if tables:
    for i, df in enumerate(tables, 1):
        print(f'表格{i} 形状: {df.shape}')
        if len(df) > 0:
            print(df.head(2))
    
    desktop = get_desktop_path()
    output_path = os.path.join(desktop, "marketcap_test.xlsx")
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        for i, df in enumerate(tables, 1):
            if len(df) > 0:
                if isinstance(df.columns, pd.MultiIndex):
                    df.columns = ['_'.join(col).strip('_') for col in df.columns.values]
                df.to_excel(writer, index=False, sheet_name=f'表格{i}')
    print(f'✅ 成功保存到: {output_path}')
