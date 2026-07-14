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

html_file = 'E:\\一键导出excel\\page_source.html'
print('正在读取 HTML 文件...')
tables = pd.read_html(html_file)
print(f'找到 {len(tables)} 个表格')

desktop = get_desktop_path()
output_path = os.path.join(desktop, "网页表格数据.xlsx")

with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    for i, df in enumerate(tables, 1):
        if len(df) > 0:
            print(f'保存表格{i}，形状: {df.shape}')
            
            if isinstance(df.columns, pd.MultiIndex):
                df.columns = ['_'.join(col).strip('_') for col in df.columns.values]
            
            df.to_excel(writer, index=False, sheet_name=f'表格{i}')

print(f'✅ 成功保存到: {output_path}')
