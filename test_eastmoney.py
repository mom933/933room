import pandas as pd
import os
import ctypes
from DrissionPage import ChromiumPage
import time

def get_desktop_path():
    try:
        CSIDL_DESKTOP = 0
        SHGFP_TYPE_CURRENT = 0
        buf = ctypes.create_unicode_buffer(260)
        ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_DESKTOP, None, SHGFP_TYPE_CURRENT, buf)
        return buf.value
    except:
        return os.path.join(os.path.expanduser("~"), "Desktop")

url = 'https://data.eastmoney.com/xg/xg/'
print(f'正在加载网页: {url}')
page = ChromiumPage()
page.get(url)
print('等待页面加载完成...')
time.sleep(5)
print('滚动页面...')
page.scroll.to_bottom()
time.sleep(3)
print('获取页面内容...')
html = page.html
page.quit()

print('提取表格数据...')
tables = pd.read_html(html)
print(f'找到 {len(tables)} 个表格')

if tables:
    desktop = get_desktop_path()
    output_path = os.path.join(desktop, '网页表格数据.xlsx')
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        all_data = []
        for i, df in enumerate(tables, 1):
            df['来源表格'] = f'表格{i}'
            all_data.append(df)
            df.to_excel(writer, index=False, sheet_name=f'表格{i}')
        final_df = pd.concat(all_data, ignore_index=True)
        final_df.to_excel(writer, index=False, sheet_name='汇总数据')
    print(f'✅ 成功保存到: {output_path}')
else:
    print('❌ 未找到表格')
