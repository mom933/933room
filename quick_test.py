# -*- coding: utf-8 -*-
import pandas as pd
import os
import ctypes

print("=" * 60)
print("网页表格提取工具 - 快速测试")
print("=" * 60)

try:
    def get_desktop_path():
        try:
            CSIDL_DESKTOP = 0
            SHGFP_TYPE_CURRENT = 0
            buf = ctypes.create_unicode_buffer(260)
            ctypes.windll.shell32.SHGetFolderPathW(None, CSIDL_DESKTOP, None, SHGFP_TYPE_CURRENT, buf)
            return buf.value
        except:
            return os.path.join(os.path.expanduser("~"), "Desktop")

    html_file = "E:\\一键导出excel\\page_source.html"
    
    print(f"\n[1/3] 读取已保存的HTML文件...")
    
    print(f"\n[2/3] 解析表格...")
    tables = pd.read_html(html_file)
    print(f"      找到 {len(tables)} 个表格")
    
    valid_tables = [df for df in tables if len(df) > 0]
    print(f"      其中 {len(valid_tables)} 个表格有数据")
    
    if valid_tables:
        for i, df in enumerate(valid_tables, 1):
            print(f"        表格{i}: {df.shape[0]}行 x {df.shape[1]}列")
    
    desktop = get_desktop_path()
    output_path = os.path.join(desktop, "网页表格数据_测试.xlsx")
    print(f"\n[3/3] 保存到桌面: {os.path.basename(output_path)}")
    
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        sheet_idx = 1
        for i, df in enumerate(tables, 1):
            if len(df) > 0:
                if isinstance(df.columns, pd.MultiIndex):
                    df.columns = ['_'.join(col).strip('_') for col in df.columns.values]
                
                df.to_excel(writer, index=False, sheet_name=f'表格{sheet_idx}')
                sheet_idx += 1
    
    print(f"\n✅ 测试成功！")
    print(f"\n文件已保存到: {output_path}")
    print("=" * 60)

except Exception as e:
    print(f"\n❌ 错误: {type(e).__name__}: {e}")
    import traceback
    traceback.print_exc()
    print("=" * 60)
