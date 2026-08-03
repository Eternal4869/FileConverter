# 文件格式转换器

一个基于 Python 的文件格式转换工具，支持 Word (.docx)、PDF 和 Markdown (.md) 三种格式之间的互相转换。

## 功能特性

- Word ↔ PDF
- Word ↔ Markdown
- PDF ↔ Markdown
- 简洁的图形用户界面
- 支持中文内容

## 安装与运行

### 1. 环境要求

- Python 3.7 或更高版本
- 依赖库已包含在 requirements.txt 中

### 2. 安装步骤

```bash
# 克隆或下载项目
cd FileConverter

# 创建虚拟环境
python -m venv venv

# 激活虚拟环境
# Windows:
.\venv\Scripts\activate
# Linux/Mac:
source venv/bin/activate

# 安装依赖
pip install -r requirements.txt

# 运行程序
python converter.py
```

### 3. 快速启动 (Windows)

双击 `run_converter.bat` 即可启动程序。

## 使用说明

1. 点击"浏览..."按钮选择要转换的文件
2. 点击对应的转换按钮（如 "Word → PDF"）
3. 选择保存位置
4. 等待转换完成

## 支持的转换方向

| 源格式 | 目标格式 | 支持 |
|--------|----------|------|
| Word (.docx) | PDF | ✓ |
| Word (.docx) | Markdown (.md) | ✓ |
| PDF | Word (.docx) | ✓ |
| PDF | Markdown (.md) | ✓ |
| Markdown (.md) | Word (.docx) | ✓ |
| Markdown (.md) | PDF | ✓ |

## 依赖库

- python-docx: Word 文档处理
- PyPDF2: PDF 文件读取
- fpdf2: PDF 文件生成
- markdown: Markdown 解析
- tkinter: GUI 界面 (Python 内置)

## 注意事项

- PDF 转换可能因 PDF 文件的复杂性而有所差异
- 中文 PDF 需要系统安装中文字体（Windows 系统通常已包含）
- 建议在转换前备份重要文件

## 项目结构

```
FileConverter/
├── converter.py          # 主程序
├── run_converter.bat     # Windows 启动脚本
├── requirements.txt      # 依赖列表
├── sample.md            # 示例 Markdown 文件
└── README.md            # 本文件
```

## 许可证

MIT License
