#!/usr/bin/env python3
"""
测试转换功能 - 包含图片处理测试
"""

import os
import shutil
from converter import FileConverter


def create_sample_docx():
    """创建示例 Word 文档（不含图片）"""
    from docx import Document

    doc = Document()
    doc.add_heading('测试文档', 0)
    doc.add_heading('一级标题', 1)
    doc.add_paragraph('这是一个段落。')
    doc.add_heading('二级标题', 2)
    doc.add_paragraph('这是另一个段落。')
    doc.add_heading('列表示例', 2)
    doc.add_paragraph('项目一', style='List Bullet')
    doc.add_paragraph('项目二', style='List Bullet')
    doc.add_paragraph('项目三', style='List Bullet')
    doc.add_heading('表格示例', 2)

    table = doc.add_table(rows=3, cols=3)
    table.style = 'Table Grid'
    table.rows[0].cells[0].text = '姓名'
    table.rows[0].cells[1].text = '年龄'
    table.rows[0].cells[2].text = '职业'
    table.rows[1].cells[0].text = '张三'
    table.rows[1].cells[1].text = '25'
    table.rows[1].cells[2].text = '工程师'
    table.rows[2].cells[0].text = '李四'
    table.rows[2].cells[1].text = '30'
    table.rows[2].cells[2].text = '设计师'

    doc.save('test_sample.docx')
    print("✓ 创建 test_sample.docx")


def create_sample_docx_with_image():
    """创建含图片的 Word 文档"""
    from docx import Document

    doc = Document()
    doc.add_heading('含图片的文档', 0)
    doc.add_paragraph('这是一段文字。')
    doc.add_heading('图片示例', 1)

    # 嵌入图片
    img_path = 'assets/neteasy_music.png'
    if os.path.exists(img_path):
        doc.add_picture(img_path, width=None)
        doc.add_paragraph('上面是一张图片。')
    else:
        doc.add_paragraph('[测试图片不存在]')

    doc.save('test_sample_with_image.docx')
    print("✓ 创建 test_sample_with_image.docx")


def test_conversions():
    """测试所有基本转换功能（不含图片）"""
    print("\n=== 基本转换测试（无图片） ===\n")

    create_sample_docx()

    print("1. 测试 Word -> Markdown")
    content = FileConverter.word_to_markdown('test_sample.docx')
    with open('test_from_docx.md', 'w', encoding='utf-8') as f:
        f.write(content)
    print("   ✓ 转换成功: test_from_docx.md")

    print("2. 测试 Markdown -> Word")
    FileConverter.markdown_to_word('sample.md', 'test_from_md.docx')
    print("   ✓ 转换成功: test_from_md.docx")

    print("3. 测试 Markdown -> PDF")
    FileConverter.markdown_to_pdf('sample.md', 'test_from_md.pdf')
    print("   ✓ 转换成功: test_from_md.pdf")

    print("4. 测试 Word -> PDF")
    FileConverter.word_to_pdf('test_sample.docx', 'test_from_docx.pdf')
    print("   ✓ 转换成功: test_from_docx.pdf")

    print("5. 测试 PDF -> Markdown")
    content = FileConverter.pdf_to_markdown('test_from_md.pdf')
    with open('test_from_pdf.md', 'w', encoding='utf-8') as f:
        f.write(content)
    print("   ✓ 转换成功: test_from_pdf.md")

    print("6. 测试 PDF -> Word")
    FileConverter.pdf_to_word('test_from_docx.pdf', 'test_from_pdf.docx')
    print("   ✓ 转换成功: test_from_pdf.docx")

    print("\n所有基本测试完成！")


def test_image_conversions():
    """测试含图片的转换功能"""
    print("\n=== 图片转换测试 ===\n")

    create_sample_docx_with_image()

    # 1. Word -> Markdown (图片提取)
    print("1. 测试 Word -> Markdown (图片提取)")
    content = FileConverter.word_to_markdown('test_sample_with_image.docx')
    with open('test_with_img_from_docx.md', 'w', encoding='utf-8') as f:
        f.write(content)
    has_image_ref = '![' in content
    print(f"   ✓ 转换成功: test_with_img_from_docx.md (包含图片引用: {has_image_ref})")

    # 2. Markdown -> Word (图片嵌入)
    print("2. 测试 Markdown -> Word (图片嵌入)")
    FileConverter.markdown_to_word('sample_with_image.md', 'test_with_img_from_md.docx')
    from docx import Document
    doc = Document('test_with_img_from_md.docx')
    img_count = len(doc.inline_shapes)
    print(f"   ✓ 转换成功: test_with_img_from_md.docx (嵌入图片数: {img_count})")

    # 3. Markdown -> PDF (图片渲染)
    print("3. 测试 Markdown -> PDF (图片渲染)")
    FileConverter.markdown_to_pdf('sample_with_image.md', 'test_with_img_from_md.pdf')
    print("   ✓ 转换成功: test_with_img_from_md.pdf")

    # 4. Word -> PDF (端到端图片)
    print("4. 测试 Word -> PDF (端到端图片)")
    FileConverter.word_to_pdf('test_sample_with_image.docx', 'test_with_img_from_docx.pdf')
    print("   ✓ 转换成功: test_with_img_from_docx.pdf")

    # 5. PDF -> Markdown (图片提取)
    print("5. 测试 PDF -> Markdown (图片提取)")
    content = FileConverter.pdf_to_markdown('test_with_img_from_md.pdf')
    with open('test_with_img_from_pdf.md', 'w', encoding='utf-8') as f:
        f.write(content)
    print(f"   ✓ 转换成功: test_with_img_from_pdf.md")

    # 6. PDF -> Word (端到端图片)
    print("6. 测试 PDF -> Word (端到端图片)")
    FileConverter.pdf_to_word('test_with_img_from_docx.pdf', 'test_with_img_from_pdf.docx')
    print("   ✓ 转换成功: test_with_img_from_pdf.docx")

    # 7. 图片不存在时的优雅降级
    print("7. 测试图片不存在时的优雅降级")
    try:
        FileConverter.markdown_to_pdf('sample_with_image.md', 'test_bad_image.pdf')
        print("   ✓ 优雅降级: 不存在的图片不会导致崩溃")
    except Exception as e:
        print(f"   ✗ 失败: {e}")

    print("\n所有图片测试完成！")


def cleanup_test_files():
    """清理测试生成的文件"""
    test_files = [
        'test_sample.docx', 'test_sample_with_image.docx',
        'test_from_docx.md', 'test_from_docx.pdf',
        'test_from_md.docx', 'test_from_md.pdf', 'test_from_pdf.md', 'test_from_pdf.docx',
        'test_with_img_from_docx.md', 'test_with_img_from_docx.pdf',
        'test_with_img_from_md.docx', 'test_with_img_from_md.pdf',
        'test_with_img_from_pdf.md', 'test_with_img_from_pdf.docx',
        'test_bad_image.pdf',
    ]
    test_dirs = [
        'test_sample_images', 'test_sample_with_image_images',
        '_temp_test_sample_images', '_temp_test_sample_with_image_images',
    ]

    for f in test_files:
        if os.path.exists(f):
            os.remove(f)
    for d in test_dirs:
        if os.path.exists(d):
            shutil.rmtree(d, ignore_errors=True)

    # 清理可能残留的临时目录
    for item in os.listdir('.'):
        if item.startswith('_temp_') and item.endswith('_images'):
            shutil.rmtree(item, ignore_errors=True)

    print("\n✓ 测试文件已清理")


if __name__ == "__main__":
    try:
        test_conversions()
        test_image_conversions()
    finally:
        cleanup_test_files()

    print("\n" + "="*50)
    print("所有测试完成！")
