# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import messagebox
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

def extract_tables():
    url = url_entry.get().strip()
    if not url:
        messagebox.showerror("错误", "请输入网址！")
        return
    
    status_label.config(text="正在获取网页...", fg="orange")
    root.update()
    
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        }
        response = requests.get(url, headers=headers, timeout=60)
        response.raise_for_status()
        
        status_label.config(text="正在解析表格...", fg="orange")
        root.update()
        
        tables = pd.read_html(response.text)
        
        if not tables:
            status_label.config(text="未找到表格数据", fg="red")
            return
        
        desktop = get_desktop_path()
        output_path = os.path.join(desktop, "网页表格数据.xlsx")
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for i, df in enumerate(tables, 1):
                if len(df) > 0:
                    if isinstance(df.columns, pd.MultiIndex):
                        df.columns = ['_'.join(col).strip('_') for col in df.columns.values]
                    
                    df.to_excel(writer, index=False, sheet_name=f'表格{i}')
        
        status_label.config(text="成功！文件已保存到桌面", fg="green")
        messagebox.showinfo("成功", f"文件已保存到：\n{output_path}")
        
    except Exception as e:
        status_label.config(text=f"提取失败: {str(e)}", fg="red")
        messagebox.showerror("错误", f"发生错误：\n{str(e)}")

root = tk.Tk()
root.title("网页表格提取工具")
root.geometry("550x200")
root.resizable(False, False)

tk.Label(root, text="请输入网页地址：", font=("Arial", 12)).pack(pady=10)

url_entry = tk.Entry(root, width=65, font=("Arial", 10))
url_entry.pack(pady=5)

btn = tk.Button(root, text="开始提取", command=extract_tables, font=("Arial", 12), bg="#4CAF50", fg="white", padx=25, pady=8)
btn.pack(pady=15)

status_label = tk.Label(root, text="等待开始...", font=("Arial", 10))
status_label.pack(pady=5)

root.mainloop()
