# 格式转换软件

一款支持 **Word (.docx)**、**PowerPoint (.pptx)**、**JPG**、**PDF** 与 **Excel** 之间互相转换的桌面应用。

## 功能支持

| 转换方向 | 说明 |
|---------|------|
| Word → PPT | 将 Word 文档按段落转换为 PPT 幻灯片，大字号段落识别为标题 |
| PPT → Word | 将 PPT 每页内容提取为 Word 文档，标题转为一级标题 |
| Word → JPG | 将 Word 内容分页渲染为 JPG 图片 |
| JPG → Word | 将 JPG 图片通过 OCR 识别文字并生成 Word（需安装 Tesseract） |
| PPT → JPG | 将每页幻灯片渲染为 JPG 图片 |
| JPG → PPT | 将图片依次插入到 PPT 中，每页一张 |
| Word → PDF | 将 Word 文档转换为 PDF（需安装 Microsoft Word 或 LibreOffice） |
| PDF → Word | 将 PDF 转换为 Word 文档 |
| PDF → Excel | 从 PDF 中提取表格并保存为 Excel（需要 PDF 包含表格） |
| Excel → PDF | 将 Excel 转换为 PDF（需安装 Microsoft Excel 或 LibreOffice） |

## 环境要求

- Python 3.8+
- Windows / macOS / Linux

## 安装依赖

```bash
pip install -r requirements.txt
```

> **OCR 可选**：如需 `JPG → Word` 的文字识别功能，请额外安装 [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) 并在环境变量中配置路径。

## 使用方式

### 图形界面（推荐）

```bash
python gui.py
``十

界面支持：
- 一键浏览选择输入/输出文件
- 八组快速预设按钮
- 实时日志输出

### 命令行

```bash
python converter.py <输入文件> <输出文件>
```

示例：
```bash
python converter.py report.docx report.pptx
python converter.py slides.pptx slides.docx
python converter.py document.docx ./output_images/
python converter.py document.docx document.pdf
python converter.py document.pdf document.docx
python converter.py tables.pdf tables.xlsx
python converter.py data.xlsx data.pdf
```

## 项目结构

```
.
├── converter.py      # 核心转换逻辑
├── gui.py            # 图形界面
├── requirements.txt  # Python 依赖
└── README.md         # 本说明文件
```

## 技术说明

- **Word 处理**：基于 `python-docx`
- **PPT 处理**：基于 `python-pptx`
- **图片生成**：基于 `Pillow` 将文档内容绘制为图片
- **OCR 识别**：基于 `pytesseract`（可选依赖）
- **Word → PDF**：基于 `docx2pdf`（需要系统安装 Microsoft Word 或 LibreOffice）
- **PDF → Word**：基于 `pdf2docx`
- **PDF → Excel**：基于 `tabula-py` 提取 PDF 表格
- **Excel → PDF**：基于 `pywin32`（Windows）或 LibreOffice（macOS/Linux）
- **Excel 处理**：基于 `openpyxl`

## 注意事项

- 渲染型转换（Word/PPT → JPG）采用 Pillow 绘制，效果为文本简化渲染，适合预览或缩略图场景。
- 批量转换时，若输出格式为 JPG，会自动创建文件夹并按页/幻灯片编号输出。
- **Word → PDF** 需要系统已安装 Microsoft Word（Windows）或 LibreOffice（macOS/Linux），否则转换会失败。
- **PDF → Word** 的转换质量取决于 PDF 文档的复杂度，纯文本 PDF 效果最佳。
- **PDF → Excel** 需要包含表格数据的 PDF，否则无法提取有效内容。
- **Excel → PDF** 需要 Windows 安装 Microsoft Excel 或其他平台安装 LibreOffice，否则转换会失败。
