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

print('正在获取东方财富网数据...')
api_url = "https://datacenter-web.eastmoney.com/api/data/v1/get"
params = {
    "sortColumns": "PUBLIC_START_DATE",
    "sortTypes": "-1",
    "pageSize": "50",
    "pageNumber": "1",
    "reportName": "RPT_NEWSHARELIST",
    "columns": "ALL",
    "filter": "(SECURITY_TYPE_CODE in ('058001001','058001002'))(TRADE_MARKET_CODE!='069001017')"
}

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36",
    "Referer": "https://data.eastmoney.com/xg/xg/"
}

response = requests.get(api_url, params=params, headers=headers, timeout=30)
data = response.json()

print(f'API 响应: {data}')

if data.get("success") and data.get("result", {}).get("data"):
    df = pd.DataFrame(data["result"]["data"])
    print(f'获取到 {len(df)} 条数据')
    
    desktop = get_desktop_path()
    output_path = os.path.join(desktop, "网页表格数据.xlsx")
    df.to_excel(output_path, index=False, engine='openpyxl')
    print(f'✅ 成功保存到: {output_path}')
else:
    print('❌ 未获取到数据')
