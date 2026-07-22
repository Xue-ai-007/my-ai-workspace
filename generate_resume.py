#!/usr/bin/env python3
"""Generate a Word resume document as a table-style resume."""

from docx import Document
from docx.shared import Pt, Cm, Inches, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

# ── helpers ──────────────────────────────────────────────────────────────

def set_cell_border(cell, **kwargs):
    """Set cell border. Usage: set_cell_border(cell, top={"sz":4,"color":"000000","val":"single"}, ...)"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}></w:tcBorders>')
    for edge, attrs in kwargs.items():
        el = parse_xml(
            f'<w:{edge} {nsdecls("w")} w:val="{attrs.get("val","single")}" '
            f'w:sz="{attrs.get("sz",4)}" w:space="0" '
            f'w:color="{attrs.get("color","000000")}"/>'
        )
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_table_borders(table):
    """Apply borders to every cell in a table."""
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}></w:tblPr>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)
    # also set table width to 100%
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="5000" w:type="pct"/>')
    # Remove existing tblW if any
    for existing in tblPr.findall(qn('w:tblW')):
        tblPr.remove(existing)
    tblPr.append(tblW)


def set_cell_text(cell, text, bold=False, size=Pt(11), alignment=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = alignment
    run = p.add_run(text)
    run.bold = bold
    run.font.size = size
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    # Set paragraph spacing to 0
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(14)


def merge_cells(table, col_start, row_start, col_end, row_end):
    """Merge cells from (row_start, col_start) to (row_end, col_end) inclusive."""
    cell = table.cell(row_start, col_start)
    cell_target = table.cell(row_end, col_end)
    cell.merge(cell_target)


def add_section_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(14)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(2)


# ── document creation ───────────────────────────────────────────────────

doc = Document()

# Page setup: A4, 2cm margins
section = doc.sections[0]
section.page_width  = Cm(21.0)
section.page_height = Cm(29.7)
section.top_margin    = Cm(2)
section.bottom_margin = Cm(2)
section.left_margin   = Cm(2)
section.right_margin  = Cm(2)

# ── Title ────────────────────────────────────────────────────────────────
title_p = doc.add_paragraph()
title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title_p.add_run('个人简历')
run.bold = True
run.font.size = Pt(22)
run.font.name = '宋体'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ── Info table: 9 rows × 5 cols ─────────────────────────────────────────
table = doc.add_table(rows=9, cols=5)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(table)

# Column widths (approximate): col1 narrow, col2 wide, col3 narrow, col4 wide, col5 photo
# Set preferred widths
widths = [Cm(2.2), Cm(4.0), Cm(2.2), Cm(4.0), Cm(3.6)]
for row in table.rows:
    for idx, w in enumerate(widths):
        row.cells[idx].width = w

# Row 0 (header)
headers = ['项目', '内容', '项目', '内容', '照片']
for i, h in enumerate(headers):
    set_cell_text(table.cell(0, i), h, bold=True, size=Pt(10))

# Row 1
set_cell_text(table.cell(1, 0), '姓名', bold=True, size=Pt(10))
set_cell_text(table.cell(1, 1), '徐阳', size=Pt(10))
set_cell_text(table.cell(1, 2), '性别', bold=True, size=Pt(10))
set_cell_text(table.cell(1, 3), '男', size=Pt(10))
# Cell (1,4) will be merged later

# Row 2
set_cell_text(table.cell(2, 0), '民族', bold=True, size=Pt(10))
set_cell_text(table.cell(2, 1), '汉族', size=Pt(10))
set_cell_text(table.cell(2, 2), '政治面貌', bold=True, size=Pt(10))
set_cell_text(table.cell(2, 3), '群众', size=Pt(10))

# Row 3
set_cell_text(table.cell(3, 0), '出生年月', bold=True, size=Pt(10))
set_cell_text(table.cell(3, 1), '2005.10', size=Pt(10))
set_cell_text(table.cell(3, 2), '婚姻状况', bold=True, size=Pt(10))
set_cell_text(table.cell(3, 3), '未婚', size=Pt(10))

# Row 4
set_cell_text(table.cell(4, 0), '籍贯', bold=True, size=Pt(10))
set_cell_text(table.cell(4, 1), '江西', size=Pt(10))
set_cell_text(table.cell(4, 2), '身高', bold=True, size=Pt(10))
set_cell_text(table.cell(4, 3), '175cm', size=Pt(10))

# Row 5
set_cell_text(table.cell(5, 0), '学历', bold=True, size=Pt(10))
set_cell_text(table.cell(5, 1), '专科', size=Pt(10))
set_cell_text(table.cell(5, 2), '身份证号', bold=True, size=Pt(10))
set_cell_text(table.cell(5, 3), '**********2015', size=Pt(10))

# Row 6
set_cell_text(table.cell(6, 0), '联系电话', bold=True, size=Pt(10))
set_cell_text(table.cell(6, 1), '18879659145', size=Pt(10))
set_cell_text(table.cell(6, 2), '毕业院校', bold=True, size=Pt(10))
set_cell_text(table.cell(6, 3), '江西水利职业学院', size=Pt(10))

# Row 7
set_cell_text(table.cell(7, 0), '所学专业', bold=True, size=Pt(10))
set_cell_text(table.cell(7, 1), '计算机专业', size=Pt(10))
set_cell_text(table.cell(7, 2), '现居住地', bold=True, size=Pt(10))
set_cell_text(table.cell(7, 3), '吉安', size=Pt(10))

# Row 8
set_cell_text(table.cell(8, 0), '求职意向', bold=True, size=Pt(10))
set_cell_text(table.cell(8, 1), '软件测试工程师', size=Pt(10))
# Merge cells (8,2)-(8,4)
merge_cells(table, 2, 8, 4, 8)
set_cell_text(table.cell(8, 2), '', size=Pt(10))

# Merge photo column: rows 1-8, col 4 (0-indexed: rows 1..8, col 4)
merge_cells(table, 4, 1, 4, 8)
set_cell_text(table.cell(1, 4), '（此处可\n插入证件照）', size=Pt(10))

# ── 教育经历 ──
add_section_title(doc, '教育经历')
t2 = doc.add_table(rows=2, cols=3)
t2.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t2)
t2_h = ['起止日期', '就读院校', '专业/学历情况']
for i, h in enumerate(t2_h):
    set_cell_text(t2.cell(0, i), h, bold=True, size=Pt(10))
set_cell_text(t2.cell(1, 0), '2024.09-2027.06', size=Pt(10))
set_cell_text(t2.cell(1, 1), '江西水利职业学院', size=Pt(10))
set_cell_text(t2.cell(1, 2), '计算机专业/专科', size=Pt(10))

# ── 工作简历 ──
add_section_title(doc, '工作简历')
t3 = doc.add_table(rows=2, cols=3)
t3.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t3)
t3_h = ['起止日期', '工作单位', '岗位/职责']
for i, h in enumerate(t3_h):
    set_cell_text(t3.cell(0, i), h, bold=True, size=Pt(10))
set_cell_text(t3.cell(1, 0), '2025.07.08-2025.08.22（实习）', size=Pt(10))
set_cell_text(t3.cell(1, 1), '深圳恩普电子技术有限公司', size=Pt(10))
set_cell_text(t3.cell(1, 2), '实习生', size=Pt(10))

# ── 专业证书 ──
add_section_title(doc, '专业证书')
p_cert = doc.add_paragraph()
p_cert.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p_cert.add_run('无')
run.font.size = Pt(11)
run.font.name = '宋体'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ── 个人荣誉 ──
add_section_title(doc, '个人荣誉')
p_hon = doc.add_paragraph()
p_hon.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p_hon.add_run('荣誉证书：三好学生')
run.font.size = Pt(11)
run.font.name = '宋体'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ── 兴趣爱好 ──
add_section_title(doc, '兴趣爱好')
p_int = doc.add_paragraph()
p_int.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p_int.add_run('读书、打篮球')
run.font.size = Pt(11)
run.font.name = '宋体'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ── 自我评价 ──
add_section_title(doc, '自我评价')

items = [
    '具备软件测试相关实习经历，动手能力强，学习意愿高，能快速理解业务需求并适配测试流程；',
    '熟练掌握JavaScript、Python编程语言，可编写基础测试脚本；熟练使用Word文档与Excel表格，能高效完成测试用例整理、数据统计与报告撰写工作；',
    '性格踏实稳重，责任心强，沟通协作能力良好，能高效配合团队完成测试任务，抗压能力强，乐于接受新的技术与工作挑战。',
]
# Note: only 3 items provided but the spec says 4. The user's text has 3 numbered items (1,2,3) after the titles.
# The spec shows "4条有序列表" but only lists 3. We'll write exactly what's given.
for idx, item in enumerate(items, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run(f'{idx}. {item}')
    run.font.size = Pt(11)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ── Save ──
output_path = r'C:\Users\XFDN\Desktop\个人简历_徐阳.docx'
doc.save(output_path)
print(f'✅ Resume saved to: {output_path}')

# Verify
if os.path.exists(output_path):
    size = os.path.getsize(output_path)
    print(f'✅ File exists, size: {size} bytes')
else:
    print('❌ File not found!')
