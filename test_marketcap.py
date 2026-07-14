from DrissionPage import ChromiumPage
import time
import pandas as pd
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

print('正在打开浏览器...')
page = ChromiumPage()
page.get('https://companiesmarketcap.com/')
print('等待页面加载...')
time.sleep(10)
print('滚动页面...')
page.scroll.to_bottom()
time.sleep(3)
print('获取页面源代码...')
html = page.html
print('保存到文件...')
with open('marketcap_page.html', 'w', encoding='utf-8') as f:
    f.write(html)
print('✅ 页面源码已保存')
page.quit()

print('\n尝试提取表格...')
tables = pd.read_html('marketcap_page.html')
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
    print(f'✅ 保存到: {output_path}')
