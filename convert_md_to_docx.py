#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
将 Markdown 学术论文转换为符合格式要求的 Word 文档
格式要求：
- 标题居中
- 摘要段落缩进
- 关键词格式
- 正文段落首行缩进2字符
- 章节编号（一、二、三...）
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
import re


def set_chinese_font(run, font_name='宋体', bold=False, size=None):
    """设置中文字体"""
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    if bold:
        run.font.bold = True
    if size:
        run.font.size = Pt(size)


def set_english_font(run, font_name='Times New Roman', size=None):
    """设置英文字体"""
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:ascii'), font_name)
    run._element.rPr.rFonts.set(qn('w:hAnsi'), font_name)
    if size:
        run.font.size = Pt(size)


def set_paragraph_style(paragraph, alignment=None, first_line_indent=None, line_spacing=None, space_after=None):
    """设置段落样式"""
    if alignment:
        paragraph.alignment = alignment
    if first_line_indent:
        paragraph.paragraph_format.first_line_indent = first_line_indent
    if line_spacing:
        paragraph.paragraph_format.line_spacing = line_spacing
    if space_after is not None:
        paragraph.paragraph_format.space_after = Pt(space_after)


def main():
    # 读取 markdown 文件
    with open('yuwen.md', 'r', encoding='utf-8') as f:
        content = f.read()

    # 创建 Word 文档
    doc = Document()

    # 设置默认字体 - 仿宋四号
    doc.styles['Normal'].font.name = '仿宋'
    doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
    doc.styles['Normal'].font.size = Pt(14)  # 四号
    doc.styles['Normal'].paragraph_format.first_line_indent = Cm(0.74)  # 首行缩进2字符
    doc.styles['Normal'].paragraph_format.line_spacing = 1.5

    # 分割内容
    lines = content.split('\n')

    i = 0

    while i < len(lines):
        line = lines[i].strip()

        # 跳过空行
        if not line:
            i += 1
            continue

        # 主标题（# 标题）
        if line.startswith('# ') and not re.match(r'^# (一|二|三|四|五|六|七|八|九|十)', line):
            title = line[2:].strip()
            para = doc.add_paragraph()
            set_chinese_font(para.add_run(title), font_name='宋体', bold=True, size=22)  # 小二号
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5, space_after=12)

        # 摘要
        elif line.startswith('摘要：'):
            # 添加"摘要"标签 - 黑体小四号
            para = doc.add_paragraph()
            set_chinese_font(para.add_run('摘要'), font_name='黑体', bold=False, size=12)
            para.add_run('：')
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=0)

            # 获取摘要内容 - 仿宋小四号
            abstract_content = line[3:].strip()
            if abstract_content:
                para = doc.add_paragraph()
                set_chinese_font(para.add_run(abstract_content), font_name='仿宋', size=12)
                set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_indent=Cm(0.74), line_spacing=1.5, space_after=12)

        # 关键词 - 摘要用仿宋，关键词也用仿宋小四号（按照正文格式）
        elif line.startswith('关键词：'):
            para = doc.add_paragraph()
            run = para.add_run('关键词')
            set_chinese_font(run, font_name='黑体', size=12)
            run = para.add_run('：')
            keywords_content = line[4:].strip()
            run = para.add_run(keywords_content)
            set_chinese_font(run, font_name='仿宋', size=12)
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5, space_after=12)

        # 一级标题（# 一、# 二、# 三...）- 黑体加粗三号
        elif re.match(r'^# ([一二三四五六七八九十][、])', line):
            match = re.match(r'^# ([一二三四五六七八九十][、])(.*)$', line)
            section_num = match.group(1)
            section_title = match.group(2).strip()
            para = doc.add_paragraph()
            set_chinese_font(para.add_run(f'{section_num}{section_title}'), font_name='黑体', bold=True, size=16)  # 三号
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.5, space_after=12)

        # 二级标题（## （一）、## （二）...）- 楷体加粗小三号
        elif re.match(r'^## (.（[一二三四五六七八九十]）)', line):
            match = re.match(r'^## (.（[一二三四五六七八九十]）)(.*)$', line)
            subsection_num = match.group(1)
            subsection_title = match.group(2).strip()
            para = doc.add_paragraph()
            set_chinese_font(para.add_run(f'{subsection_num}{subsection_title}'), font_name='楷体', bold=True, size=15)  # 小三号
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.5, space_after=12)

        # 三级标题（### 1. ### 2. ### 3. ...）- 仿宋加粗四号
        elif re.match(r'^### (\d+\.)', line):
            match = re.match(r'^### (\d+\.)(.*)$', line)
            subsubsection_num = match.group(1)
            subsubsection_title = match.group(2).strip()
            para = doc.add_paragraph()
            set_chinese_font(para.add_run(f'{subsubsection_num}{subsubsection_title}'), font_name='仿宋', bold=True, size=14)  # 四号
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.5, space_after=12)

        # 表格标题或包含"表"的内容
        elif '表' in line and not line.startswith('|'):
            para = doc.add_paragraph()
            set_chinese_font(para.add_run(line), font_name='仿宋', size=14)
            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5, space_after=12)

        # Markdown 表格行
        elif line.startswith('|'):
            # 跳过表格分隔行
            if '---' in line:
                i += 1
                continue

            # 解析表格
            table_data = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                row = [cell.strip() for cell in lines[i].strip().split('|') if cell.strip()]
                if row and not all(c == '---' or c == '' for c in row):
                    table_data.append(row)
                i += 1
            i -= 1

            if table_data and len(table_data) > 0:
                table = doc.add_table(rows=len(table_data), cols=len(table_data[0]))
                for row_idx, row_data in enumerate(table_data):
                    row = table.rows[row_idx]
                    for col_idx, cell_data in enumerate(row_data):
                        cell = row.cells[col_idx]
                        set_chinese_font(cell.paragraphs[0].add_run(cell_data), font_name='仿宋', size=14)
                        cell.paragraphs[0].paragraph_format.line_spacing = 1.2
                        cell.paragraphs[0].paragraph_format.first_line_indent = 0
                        if row_idx == 0:
                            cell.paragraphs[0].runs[0].font.bold = True
                doc.add_paragraph()  # 表格后加空行
            i += 1
            continue

        # 普通段落 - 仿宋四号
        else:
            # 跳过已经处理的 # 标题
            if line.startswith('#'):
                i += 1
                continue

            para = doc.add_paragraph()

            # 处理中文和数字/英文混合的内容
            # 改进的正则，避免错误分割中文标点
            # 使用 Unicode 范围匹配英文和数字
            content_parts = re.split(r'([A-Za-z0-9\-\./@%&+:,;=!?)\("]+)', line)
            for part in content_parts:
                if part.strip():
                    # 判断是否是纯英文或数字（排除中文标点）
                    if re.match(r'^[A-Za-z0-9\-\./@%&+:,;=!?)\("]+$', part):
                        set_english_font(para.add_run(part), size=14)
                    else:
                        set_chinese_font(para.add_run(part), font_name='仿宋', size=14)

            set_paragraph_style(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_indent=Cm(0.74), line_spacing=1.5, space_after=0)

        i += 1

    # 保存文档
    doc.save('yuwen_test4.docx')
    print('转换完成！文件已保存为 yuwen_test4.docx')


if __name__ == '__main__':
    main()
