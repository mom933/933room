# 安装和打包说明

## 第一步：安装 Python

如果你还没安装 Python，请先去 https://www.python.org/downloads/ 下载并安装最新版本的 Python。

**注意：安装时一定要勾选 "Add Python to PATH" 选项！**

## 第二步：安装依赖库

打开命令提示符（CMD）或 PowerShell，进入这个文件夹，然后运行：

```bash
pip install pandas openpyxl requests
```

## 第三步：运行程序测试

在命令提示符中运行：

```bash
python web_table_extractor.py
```

## 第四步：打包成 .exe 文件（可选）

如果你想打包成双击运行的 .exe 文件，先安装 PyInstaller：

```bash
pip install pyinstaller
```

然后打包：

```bash
pyinstaller --onefile --noconsole --name "网页表格提取工具" web_table_extractor.py
```

打包完成后，在 `dist` 文件夹里就能找到 `网页表格提取工具.exe`，双击就能运行了！
