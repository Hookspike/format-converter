# 安装和使用指南

## 系统要求

- **操作系统**: Windows 10/11
- **Python**: 3.8 或更高版本
- **Microsoft Word**: 必须安装（Word 转 PDF/Excel 转 PDF 需要）
- **可选**: LibreOffice（macOS/Linux 或不使用 Word 时）

## 快速安装

### 1. 安装 Python

1. 访问 [python.org](https://www.python.org/downloads/)
2. 下载并安装 Python 3.8 或更高版本
3. 安装时勾选 "Add Python to PATH"

### 2. 下载项目

**方法 A：GitHub（推荐）**
```bash
git clone https://github.com/yourusername/format-converter.git
cd format-converter
```

**方法 B：下载 ZIP**
1. 从 GitHub 下载项目 ZIP 文件
2. 解压到任意目录
3. 进入解压后的文件夹

### 3. 安装依赖

打开命令行（CMD 或 PowerShell），在项目目录中运行：

**完整版（推荐）** - 支持所有转换功能：
```bash
pip install -r requirements.txt
```

**精简版** - 仅支持 Word、PPT、JPG 互转（依赖更少）：
```bash
pip install -r requirements-minimal.txt
```

**依赖说明**：
- **核心依赖**（必需）：python-docx, python-pptx, Pillow
- **PDF 转换**（可选）：pdf2docx, docx2pdf, pymupdf
- **Excel 转换**（可选）：openpyxl, pdfplumber
- **OCR 识别**（可选）：pytesseract（需额外安装 Tesseract 软件）

### 4. 运行程序

```bash
python gui.py
```

## 使用说明

### 基本操作

1. **选择输入文件**
   - 点击"浏览"按钮选择要转换的文件
   - 支持格式：Word (.docx)、PPT (.pptx)、PDF (.pdf)、Excel (.xlsx)、JPG (.jpg)

2. **选择输出位置**
   - 点击"浏览"按钮选择输出位置
   - 系统会自动建议输出格式

3. **快速选择转换方式**
   - 点击预设按钮快速设置转换类型
   - 例如："Word → PDF"、"PDF → Word" 等

4. **开始转换**
   - 点击"开始转换"按钮
   - 等待转换完成
   - 查看日志了解转换状态

### 支持的转换

| 转换类型 | 输入 | 输出 |
|---------|------|------|
| Word 转 PDF | .docx | .pdf |
| PDF 转 Word | .pdf | .docx |
| Word 转 PPT | .docx | .pptx |
| PPT 转 Word | .pptx | .docx |
| Word 转 JPG | .docx | 文件夹（多张图片） |
| PPT 转 JPG | .pptx | 文件夹（多张图片） |
| JPG 转 Word | .jpg | .docx |
| JPG 转 PPT | .jpg | .pptx |
| PDF 转 Excel | .pdf | .xlsx |
| Excel 转 PDF | .xlsx | .pdf |

## 常见问题

### 1. 安装依赖时出错

**问题**: `pip install` 失败

**解决**:
```bash
# 升级 pip
python -m pip install --upgrade pip

# 使用国内镜像源
pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

### 2. Word 转 PDF 失败

**问题**: 显示 RPC 错误或转换失败

**解决**:
- 确保已安装 Microsoft Word
- 重启软件
- 关闭其他 Word 文档
- 检查文件是否损坏

### 3. 中文显示为方框

**问题**: 转换的图片中文字符显示为方框

**解决**:
- 确保系统安装了中文字体（微软雅黑、黑体等）
- 这是字体缺失问题，软件已自动尝试多种字体

### 4. 转换后文件名重复

**问题**: 多次转换时文件被覆盖

**解决**:
- 软件会自动添加序号（_1, _2, _3...）
- 例如：document.pdf, document_1.pdf, document_2.pdf

### 5. 系统卡死

**问题**: 转换时界面无响应

**解决**:
- 软件已使用多线程，应不会卡死
- 如仍有问题，请重启软件
- 关闭其他占用 Office 的程序

## 卸载

只需删除项目文件夹即可，无需其他卸载步骤。

## 技术支持

如遇到问题，请检查：
1. Python 版本是否正确
2. 所有依赖是否安装
3. Microsoft Word 是否正常工作
4. 文件是否损坏

## 更新日志

### v1.0.0
- 支持 Word、PPT、PDF、Excel、JPG 互相转换
- 保持页面布局和页码
- 自动文件命名避免覆盖
- 进程清理防止卡死
- 现代化 GUI 界面
