#!/usr/bin/env python3
"""
File Converter - Word, PDF, Markdown 互转工具
支持 .docx, .pdf, .md 三种格式之间的互相转换
支持图片处理
"""

import os
import sys
import re
import io
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import threading

# Markdown 图片语法正则: ![alt](src)
IMAGE_PATTERN = re.compile(r'!\[([^\]]*)\]\(([^)]+)\)')


class FileConverter:
    """文件格式转换器核心类"""

    @staticmethod
    def _resolve_image_path(src, base_dir):
        """解析图片路径，返回绝对路径或None"""
        # URL 不处理（返回 None 让调用方决定）
        if src.startswith(('http://', 'https://')):
            return None
        # Markdown 中常见的根相对路径写法（如 /assets/img.png），
        # 在 Windows 上按相对于文档目录的路径解析
        src = src.lstrip('/\\')
        # 相对路径
        path = Path(src)
        if not path.is_absolute():
            path = base_dir / src
        if path.exists():
            return str(path)
        return None

    @staticmethod
    def _get_image_ext(img_path):
        """根据文件内容或扩展名获取图片扩展名"""
        ext = Path(img_path).suffix.lower()
        ext_map = {'.jpg': '.jpg', '.jpeg': '.jpg', '.png': '.png',
                    '.gif': '.gif', '.bmp': '.bmp', '.webp': '.png',
                    '.tiff': '.tiff', '.tif': '.tiff', '.svg': '.png'}
        return ext_map.get(ext, '.png')

    @staticmethod
    def word_to_markdown(docx_path, output_dir=None):
        """Word 转 Markdown，提取图片"""
        from docx import Document
        from docx.opc.constants import RELATIONSHIP_TYPE as RT

        doc = Document(docx_path)
        md_content = []

        # 确定图片输出目录
        if output_dir is None:
            output_dir = Path(docx_path).parent / (Path(docx_path).stem + '_images')
        else:
            output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

        # 构建 rId -> (blob, content_type) 映射
        image_rels = {}
        for rel in doc.part.rels.values():
            if "image" in rel.reltype:
                try:
                    blob = rel.target_part.blob
                    content_type = rel.target_part.content_type
                    ext_map = {'image/png': '.png', 'image/jpeg': '.jpg',
                               'image/gif': '.gif', 'image/bmp': '.bmp'}
                    ext = ext_map.get(content_type, '.png')
                    image_rels[rel.rId] = (blob, ext)
                except Exception:
                    pass

        for para in doc.paragraphs:
            # 提取段落中的内嵌图片
            images_in_para = []
            for run in para.runs:
                drawing = run._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing')
                if not drawing:
                    drawing = run._element.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
                for d in drawing:
                    blips = d.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip') if d.tag.endswith('}blip') else d.findall('.//{http://schemas.openxmlformats.org/drawingml/2006/main}blip')
                    if not blips:
                        blips = [d] if d.tag.endswith('}blip') else []
                    for blip in blips:
                        embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                        if embed and embed in image_rels:
                            blob, ext = image_rels[embed]
                            img_name = f"img_{len(list(output_dir.iterdir()))+1}{ext}"
                            img_path = output_dir / img_name
                            try:
                                with open(img_path, 'wb') as f:
                                    f.write(blob)
                                rel_path = os.path.relpath(img_path, Path(docx_path).parent)
                                images_in_para.append(f"![image]({rel_path})")
                            except Exception:
                                images_in_para.append("[图片提取失败]")

            # 构建段落文本
            if para.style.name.startswith('Heading'):
                level = int(para.style.name.replace('Heading ', ''))
                md_content.append(f"{'#' * level} {para.text}")
            elif para.style.name == 'List Bullet':
                md_content.append(f"- {para.text}")
            elif para.style.name == 'List Number':
                md_content.append(f"1. {para.text}")
            else:
                if para.text.strip():
                    md_content.append(para.text)

            # 在段落文本后追加图片引用
            md_content.extend(images_in_para)

        # 处理表格
        for table in doc.tables:
            headers = [cell.text for cell in table.rows[0].cells]
            md_content.append("| " + " | ".join(headers) + " |")
            md_content.append("| " + " | ".join(["---"] * len(headers)) + " |")
            for row in table.rows[1:]:
                cells = [cell.text for cell in row.cells]
                md_content.append("| " + " | ".join(cells) + " |")

        return "\n\n".join(md_content)

    @staticmethod
    def markdown_to_word(md_path, output_path):
        """Markdown 转 Word，嵌入图片"""
        from docx import Document
        from docx.shared import Inches, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from PIL import Image

        with open(md_path, 'r', encoding='utf-8') as f:
            content = f.read()

        doc = Document()
        lines = content.split('\n')
        base_dir = Path(md_path).parent

        for line in lines:
            # 检测图片行
            img_match = IMAGE_PATTERN.search(line)
            if img_match:
                alt_text = img_match.group(1)
                src = img_match.group(2)
                resolved = FileConverter._resolve_image_path(src, base_dir)
                if resolved:
                    try:
                        with Image.open(resolved) as img:
                            w, h = img.size
                        # 限制最大宽度 5.5 英寸 (标准页面宽度 - 边距)
                        max_width_inches = 5.5
                        dpi = img.info.get('dpi', (72, 72))[0] if hasattr(img, 'info') else 72
                        width_inches = min(w / dpi, max_width_inches)
                        doc.add_picture(resolved, width=Inches(width_inches))
                    except Exception:
                        doc.add_paragraph(f"[图片未找到: {src}]")
                else:
                    doc.add_paragraph(f"[图片未找到: {src}]")
                continue

            if line.startswith('#'):
                level = len(line) - len(line.lstrip('#'))
                text = line.lstrip('#').strip()
                if level <= 3:
                    doc.add_heading(text, level=level)
                else:
                    doc.add_paragraph(text, style='Normal')
            elif line.startswith('- ') or line.startswith('* '):
                doc.add_paragraph(line[2:], style='List Bullet')
            elif line.startswith('1. '):
                doc.add_paragraph(line[3:], style='List Number')
            elif line.startswith('|'):
                cells = [cell.strip() for cell in line.split('|')[1:-1]]
                if cells and not all(c == '---' for c in cells):
                    if not hasattr(doc, '_current_table'):
                        table = doc.add_table(rows=1, cols=len(cells))
                        table.style = 'Table Grid'
                        doc._current_table = table
                        doc._current_row = 0
                    else:
                        doc._current_table.add_row()
                        doc._current_row += 1
                    for i, cell in enumerate(cells):
                        doc._current_table.rows[doc._current_row].cells[i].text = cell
            else:
                if hasattr(doc, '_current_table'):
                    delattr(doc, '_current_table')
                if line.strip():
                    doc.add_paragraph(line)

        doc.save(output_path)
        return output_path

    @staticmethod
    def word_to_pdf(docx_path, output_path):
        """Word 转 PDF (通过 Markdown 中转)"""
        # 先转 Markdown，图片提取到临时目录
        stem = Path(docx_path).stem
        temp_dir = Path(docx_path).parent / f"_temp_{stem}_images"
        md_content = FileConverter.word_to_markdown(docx_path, output_dir=temp_dir)
        temp_md = Path(docx_path).parent / f"_temp_{stem}.md"
        with open(temp_md, 'w', encoding='utf-8') as f:
            f.write(md_content)

        # 再转 PDF
        try:
            result = FileConverter.markdown_to_pdf(str(temp_md), output_path)
        finally:
            # 清理临时文件
            if temp_md.exists():
                temp_md.unlink()
            if temp_dir.exists():
                shutil.rmtree(temp_dir, ignore_errors=True)
        return result

    @staticmethod
    def pdf_to_markdown(pdf_path, output_dir=None):
        """PDF 转 Markdown，尝试提取图片"""
        # 尝试使用 PyMuPDF 提取图片
        try:
            import fitz
            doc = fitz.open(pdf_path)

            # 确定图片输出目录
            if output_dir is None:
                output_dir = Path(pdf_path).parent / (Path(pdf_path).stem + '_images')
            else:
                output_dir = Path(output_dir)
            output_dir.mkdir(parents=True, exist_ok=True)

            md_content = []
            img_count = 0

            for page_num in range(len(doc)):
                page = doc[page_num]
                text = page.get_text()
                if text.strip():
                    md_content.append(text.strip())

                # 提取图片
                images = page.get_images(full=True)
                for img_info in images:
                    xref = img_info[0]
                    try:
                        base_image = doc.extract_image(xref)
                        image_bytes = base_image["image"]
                        image_ext = base_image["ext"]
                        img_count += 1
                        img_name = f"img_{img_count}.{image_ext}"
                        img_path = output_dir / img_name
                        with open(img_path, 'wb') as f:
                            f.write(image_bytes)
                        rel_path = os.path.relpath(img_path, Path(pdf_path).parent)
                        md_content.append(f"![image]({rel_path})")
                    except Exception:
                        md_content.append("[图片提取失败]")

            doc.close()

            # 如果没有提取到内容，返回空
            if not md_content:
                return "<!-- 图片未提取 -->"

            return "\n\n".join(md_content)

        except ImportError:
            # PyMuPDF 不可用，降级为 PyPDF2 纯文本
            from PyPDF2 import PdfReader
            reader = PdfReader(pdf_path)
            md_content = []
            for page in reader.pages:
                text = page.extract_text()
                if text:
                    md_content.append(text.strip())
            return "\n\n".join(md_content) + "\n\n<!-- 注意: 图片未提取 (需要 PyMuPDF) -->"

    @staticmethod
    def markdown_to_pdf(md_path, output_path):
        """Markdown 转 PDF，支持图片"""
        from fpdf import FPDF
        from PIL import Image

        with open(md_path, 'r', encoding='utf-8') as f:
            content = f.read()

        pdf = FPDF()
        pdf.set_auto_page_break(auto=True, margin=15)
        pdf.add_page()

        # 添加中文字体支持
        font_path = None
        possible_paths = [
            r"C:\Windows\Fonts\msyh.ttc",
            r"C:\Windows\Fonts\simhei.ttf",
            r"C:\Windows\Fonts\simsun.ttc",
        ]
        for path in possible_paths:
            if os.path.exists(path):
                font_path = path
                break

        if font_path:
            pdf.add_font("Chinese", "", font_path, uni=True)
            pdf.set_font("Chinese", size=12)
        else:
            pdf.set_font("Arial", size=12)

        lines = content.split('\n')
        in_code_block = False
        base_dir = Path(md_path).parent

        for line in lines:
            # 处理代码块
            if line.strip().startswith('```'):
                in_code_block = not in_code_block
                continue

            if in_code_block:
                pdf.set_font("Courier", size=10)
                pdf.cell(10)
                pdf.multi_cell(180, 6, line)
                pdf.set_font("Chinese" if font_path else "Arial", size=12)
                continue

            # 处理图片
            img_match = IMAGE_PATTERN.search(line)
            if img_match:
                alt_text = img_match.group(1)
                src = img_match.group(2)
                resolved = FileConverter._resolve_image_path(src, base_dir)
                if resolved:
                    try:
                        with Image.open(resolved) as img:
                            w, h = img.size
                        # 计算显示宽度，最大 180mm
                        max_width_mm = 180
                        # 使用 DPI 计算物理尺寸，或默认 72dpi
                        dpi = 72
                        width_mm = min(w / dpi * 25.4, max_width_mm)
                        height_mm = h / dpi * 25.4 * (width_mm / (w / dpi * 25.4))

                        # 检查是否需要换页
                        if pdf.get_y() + height_mm > 297 - 15:
                            pdf.add_page()

                        pdf.image(resolved, x=10, w=width_mm)
                        pdf.ln(height_mm + 2)
                    except Exception:
                        pdf.set_font("Chinese" if font_path else "Arial", size=12)
                        pdf.cell(0, 8, f"[图片: {alt_text or src}]", ln=True)
                else:
                    pdf.set_font("Chinese" if font_path else "Arial", size=12)
                    pdf.cell(0, 8, f"[图片未找到: {alt_text or src}]", ln=True)
                continue

            # 处理标题
            if line.startswith('#'):
                level = len(line) - len(line.lstrip('#'))
                text = line.lstrip('#').strip()
                if not text:
                    continue
                size = max(24 - level * 4, 12)
                if font_path:
                    pdf.set_font("Chinese", size=size)
                else:
                    pdf.set_font("Arial", size=size, style='B')
                pdf.cell(0, 10, text, ln=True)
                if font_path:
                    pdf.set_font("Chinese", size=12)
                else:
                    pdf.set_font("Arial", size=12)
            # 处理无序列表
            elif line.startswith('- ') or line.startswith('* '):
                pdf.cell(10)
                pdf.cell(0, 8, f"• {line[2:]}", ln=True)
            # 处理有序列表
            elif line.startswith('1. ') or line.startswith('2. ') or line.startswith('3. '):
                pdf.cell(10)
                pdf.cell(0, 8, line, ln=True)
            # 处理表格
            elif line.startswith('|'):
                cells = [cell.strip() for cell in line.split('|')[1:-1]]
                if not all(c == '---' for c in cells):
                    cell_count = len(cells)
                    if cell_count > 0:
                        cell_width = 180 / cell_count
                        for cell_text in cells:
                            display_text = cell_text[:20] + "..." if len(cell_text) > 20 else cell_text
                            pdf.cell(cell_width, 8, display_text, border=1)
                        pdf.ln()
            # 处理水平线
            elif line.strip() == '---':
                pdf.line(10, pdf.get_y(), 200, pdf.get_y())
                pdf.ln(5)
            # 处理斜体文本
            elif line.startswith('*') and line.endswith('*') and not line.startswith('**'):
                text = line.strip('*')
                if font_path:
                    pdf.set_font("Chinese", size=12)
                else:
                    pdf.set_font("Arial", size=12, style='I')
                pdf.cell(0, 8, text, ln=True)
                if font_path:
                    pdf.set_font("Chinese", size=12)
                else:
                    pdf.set_font("Arial", size=12)
            # 处理空行
            elif not line.strip():
                pdf.ln(5)
            # 处理普通文本
            else:
                pdf.multi_cell(0, 8, line)

        pdf.output(output_path)
        return output_path

    @staticmethod
    def pdf_to_word(pdf_path, output_path):
        """PDF 转 Word (通过 Markdown 中转)"""
        stem = Path(pdf_path).stem
        temp_dir = Path(pdf_path).parent / f"_temp_{stem}_images"
        md_content = FileConverter.pdf_to_markdown(pdf_path, output_dir=temp_dir)
        temp_md = Path(pdf_path).parent / f"_temp_{stem}.md"
        with open(temp_md, 'w', encoding='utf-8') as f:
            f.write(md_content)

        try:
            result = FileConverter.markdown_to_word(str(temp_md), output_path)
        finally:
            if temp_md.exists():
                temp_md.unlink()
            if temp_dir.exists():
                shutil.rmtree(temp_dir, ignore_errors=True)
        return result


class ConverterApp:
    """文件转换器 GUI 应用"""

    def __init__(self, root):
        self.root = root
        self.root.title("文件格式转换器 - Word / PDF / Markdown")
        self.root.geometry("700x500")
        self.root.resizable(True, True)

        style = ttk.Style()
        style.theme_use('clam')

        self.current_file = None
        self.create_widgets()
        # 监听文件路径输入框，切换文件时自动更新按钮状态
        self.file_path_var.trace_add("write", self._on_path_changed)
        self.update_buttons_state()

    def create_widgets(self):
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        title_label = ttk.Label(main_frame, text="文件格式转换器", font=("微软雅黑", 18, "bold"))
        title_label.pack(pady=(0, 20))

        file_frame = ttk.LabelFrame(main_frame, text="选择文件", padding="10")
        file_frame.pack(fill=tk.X, pady=(0, 15))

        self.file_path_var = tk.StringVar()
        file_entry = ttk.Entry(file_frame, textvariable=self.file_path_var, width=50)
        file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        browse_btn = ttk.Button(file_frame, text="浏览...", command=self.browse_file)
        browse_btn.pack(side=tk.LEFT)

        convert_frame = ttk.LabelFrame(main_frame, text="格式转换", padding="10")
        convert_frame.pack(fill=tk.X, pady=(0, 15))

        btn_frame = ttk.Frame(convert_frame)
        btn_frame.pack(fill=tk.X)

        self.btn_docx_to_md = ttk.Button(btn_frame, text="Word → Markdown",
                                          command=lambda: self.convert("docx", "md"))
        self.btn_docx_to_md.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)

        self.btn_docx_to_pdf = ttk.Button(btn_frame, text="Word → PDF",
                                           command=lambda: self.convert("docx", "pdf"))
        self.btn_docx_to_pdf.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)

        self.btn_md_to_docx = ttk.Button(btn_frame, text="Markdown → Word",
                                          command=lambda: self.convert("md", "docx"))
        self.btn_md_to_docx.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)

        btn_frame2 = ttk.Frame(convert_frame)
        btn_frame2.pack(fill=tk.X, pady=(10, 0))

        self.btn_md_to_pdf = ttk.Button(btn_frame2, text="Markdown → PDF",
                                         command=lambda: self.convert("md", "pdf"))
        self.btn_md_to_pdf.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)

        self.btn_pdf_to_md = ttk.Button(btn_frame2, text="PDF → Markdown",
                                         command=lambda: self.convert("pdf", "md"))
        self.btn_pdf_to_md.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)

        self.btn_pdf_to_docx = ttk.Button(btn_frame2, text="PDF → Word",
                                           command=lambda: self.convert("pdf", "docx"))
        self.btn_pdf_to_docx.pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)

        # 按源格式分组，用于按文件格式启用/禁用按钮
        self.convert_buttons = {
            "docx": [self.btn_docx_to_md, self.btn_docx_to_pdf],
            "md": [self.btn_md_to_docx, self.btn_md_to_pdf],
            "pdf": [self.btn_pdf_to_md, self.btn_pdf_to_docx],
        }

        status_frame = ttk.Frame(main_frame)
        status_frame.pack(fill=tk.X, pady=(10, 0))

        self.status_var = tk.StringVar()
        self.status_var.set("就绪 - 请选择要转换的文件")
        status_label = ttk.Label(status_frame, textvariable=self.status_var,
                                  relief=tk.SUNKEN, anchor=tk.W)
        status_label.pack(fill=tk.X)

        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=(5, 0))

    def update_buttons_state(self):
        """根据当前文件的扩展名启用对应转换按钮，其余禁用"""
        ext = ""
        if self.current_file:
            ext = Path(self.current_file).suffix.lower().lstrip('.')
        for fmt, buttons in self.convert_buttons.items():
            state = tk.NORMAL if ext == fmt else tk.DISABLED
            for btn in buttons:
                btn.config(state=state)

    def _on_path_changed(self, *args):
        """文件路径输入框内容变化时（含切换文件）刷新按钮状态"""
        path = self.file_path_var.get().strip()
        if path and Path(path).exists():
            self.current_file = path
        else:
            self.current_file = None
        self.update_buttons_state()

    def browse_file(self):
        filetypes = [
            ("所有支持的格式", "*.docx *.pdf *.md"),
            ("Word 文档", "*.docx"),
            ("PDF 文件", "*.pdf"),
            ("Markdown 文件", "*.md"),
            ("所有文件", "*.*"),
        ]
        file_path = filedialog.askopenfilename(title="选择要转换的文件", filetypes=filetypes)
        if file_path:
            self.current_file = file_path
            self.file_path_var.set(file_path)
            ext = Path(file_path).suffix.lower()
            self.status_var.set(f"已选择: {Path(file_path).name} ({ext})")

    def convert(self, from_format, to_format):
        if not self.current_file:
            messagebox.showwarning("提示", "请先选择要转换的文件！")
            return

        file_ext = Path(self.current_file).suffix.lower().lstrip('.')
        if file_ext != from_format:
            messagebox.showerror("错误", f"选择的文件不是 {from_format.upper()} 格式！")
            return

        output_ext = f".{to_format}"
        output_name = Path(self.current_file).stem + output_ext
        output_path = filedialog.asksaveasfilename(
            title="保存转换后的文件",
            initialfile=output_name,
            defaultextension=output_ext,
            filetypes=[(f"{to_format.upper()} 文件", f"*{output_ext}")]
        )

        if not output_path:
            return

        self.progress.start()
        self.status_var.set("正在转换...")

        def do_conversion():
            try:
                converter = FileConverter()
                if from_format == "docx" and to_format == "md":
                    content = converter.word_to_markdown(self.current_file)
                    with open(output_path, 'w', encoding='utf-8') as f:
                        f.write(content)
                elif from_format == "docx" and to_format == "pdf":
                    converter.word_to_pdf(self.current_file, output_path)
                elif from_format == "md" and to_format == "docx":
                    converter.markdown_to_word(self.current_file, output_path)
                elif from_format == "md" and to_format == "pdf":
                    converter.markdown_to_pdf(self.current_file, output_path)
                elif from_format == "pdf" and to_format == "md":
                    content = converter.pdf_to_markdown(self.current_file)
                    with open(output_path, 'w', encoding='utf-8') as f:
                        f.write(content)
                elif from_format == "pdf" and to_format == "docx":
                    converter.pdf_to_word(self.current_file, output_path)
                self.root.after(0, lambda: self.on_conversion_success(output_path))
            except Exception as e:
                self.root.after(0, lambda: self.on_conversion_error(str(e)))

        thread = threading.Thread(target=do_conversion, daemon=True)
        thread.start()

    def on_conversion_success(self, output_path):
        self.progress.stop()
        self.status_var.set(f"转换完成: {Path(output_path).name}")
        messagebox.showinfo("成功", f"文件已成功转换！\n\n保存到: {output_path}")

    def on_conversion_error(self, error_msg):
        self.progress.stop()
        self.status_var.set("转换失败")
        messagebox.showerror("错误", f"转换失败:\n{error_msg}")


def main():
    root = tk.Tk()
    app = ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
