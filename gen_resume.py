#!/usr/bin/env python3
"""
Generate 个人简历 Word document.
Run this script to create the resume at C:\Users\XFDN\Desktop\个人简历_徐阳.docx
"""
import subprocess, sys, os

# First install python-docx
subprocess.check_call([sys.executable, '-m', 'pip', 'install', 'python-docx', '-q'])

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

def set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}></w:tblPr>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="5000" w:type="pct"/>')
    for existing in tblPr.findall(qn('w:tblW')):
        tblPr.remove(existing)
    tblPr.append(tblW)

def set_cell(cell, text, bold=False, size=Pt(10), align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.font.size = size
    r.font.name = '宋体'
    r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(14)

def merge_cells(table, c1, r1, c2, r2):
    table.cell(r1, c1).merge(table.cell(r2, c2))

def section_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(14)
    r.font.name = '宋体'
    r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)

doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
for attr in ['top_margin','bottom_margin','left_margin','right_margin']:
    setattr(sec, attr, Cm(2))

# Title
tp = doc.add_paragraph()
tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = tp.add_run('个人简历')
r.bold = True; r.font.size = Pt(22); r.font.name = '宋体'
r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# Info table: 9 rows x 5 cols
t = doc.add_table(rows=9, cols=5)
t.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t)
cw = [Cm(2.2), Cm(4.0), Cm(2.2), Cm(4.0), Cm(3.6)]
for row in t.rows:
    for i, w in enumerate(cw):
        row.cells[i].width = w
for i, h in enumerate(['项目','内容','项目','内容','照片']):
    set_cell(t.cell(0,i), h, bold=True)
data = [
    ['姓名','徐阳','性别','男'],
    ['民族','汉族','政治面貌','群众'],
    ['出生年月','2005.10','婚姻状况','未婚'],
    ['籍贯','江西','身高','175cm'],
    ['学历','专科','身份证号','**********2015'],
    ['联系电话','18879659145','毕业院校','江西水利职业学院'],
    ['所学专业','计算机专业','现居住地','吉安'],
]
for ri, row_data in enumerate(data, 1):
    set_cell(t.cell(ri,0), row_data[0], bold=True)
    set_cell(t.cell(ri,1), row_data[1])
    set_cell(t.cell(ri,2), row_data[2], bold=True)
    set_cell(t.cell(ri,3), row_data[3])
set_cell(t.cell(8,0), '求职意向', bold=True)
set_cell(t.cell(8,1), '软件测试工程师')
merge_cells(t, 4,1,4,8)
merge_cells(t, 2,8,4,8)
set_cell(t.cell(1,4), '（此处可\n插入证件照）')
set_cell(t.cell(8,2), '')

# Education
section_title(doc, '教育经历')
t2 = doc.add_table(rows=2, cols=3)
t2.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t2)
for i, h in enumerate(['起止日期','就读院校','专业/学历情况']):
    set_cell(t2.cell(0,i), h, bold=True)
set_cell(t2.cell(1,0), '2024.09-2027.06')
set_cell(t2.cell(1,1), '江西水利职业学院')
set_cell(t2.cell(1,2), '计算机专业/专科')

# Work
section_title(doc, '工作简历')
t3 = doc.add_table(rows=2, cols=3)
t3.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t3)
for i, h in enumerate(['起止日期','工作单位','岗位/职责']):
    set_cell(t3.cell(0,i), h, bold=True)
set_cell(t3.cell(1,0), '2025.07.08-2025.08.22（实习）')
set_cell(t3.cell(1,1), '深圳恩普电子技术有限公司')
set_cell(t3.cell(1,2), '实习生')

# Certificates
section_title(doc, '专业证书')
cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = cp.add_run('无'); r.font.size = Pt(11); r.font.name = '宋体'
r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# Honors
section_title(doc, '个人荣誉')
hp = doc.add_paragraph(); hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = hp.add_run('荣誉证书：三好学生'); r.font.size = Pt(11); r.font.name = '宋体'
r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# Interests
section_title(doc, '兴趣爱好')
ipp = doc.add_paragraph(); ipp.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = ipp.add_run('读书、打篮球'); r.font.size = Pt(11); r.font.name = '宋体'
r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# Self-evaluation
section_title(doc, '自我评价')
items = [
    '具备软件测试相关实习经历，动手能力强，学习意愿高，能快速理解业务需求并适配测试流程；',
    '熟练掌握JavaScript、Python编程语言，可编写基础测试脚本；熟练使用Word文档与Excel表格，能高效完成测试用例整理、数据统计与报告撰写工作；',
    '性格踏实稳重，责任心强，沟通协作能力良好，能高效配合团队完成测试任务，抗压能力强，乐于接受新的技术与工作挑战。',
]
for idx, item in enumerate(items, 1):
    bp = doc.add_paragraph()
    bp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    bp.paragraph_format.left_indent = Cm(0.5)
    r = bp.add_run(f'{idx}. {item}')
    r.font.size = Pt(11); r.font.name = '宋体'
    r._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

out = r'C:\Users\XFDN\Desktop\个人简历_徐阳.docx'
doc.save(out)
print(f'SAVED: {out}')
if os.path.exists(out):
    print(f'SIZE: {os.path.getsize(out)} bytes')
