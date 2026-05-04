from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from PIL import Image, ImageDraw, ImageFont
import os, random, math

doc = Document()

# ============ GLOBAL STYLE ============
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)

def add_hyperlink(paragraph, url, text):
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = paragraph._element.makeelement(qn('w:hyperlink'), {qn('r:id'): r_id})
    new_run = paragraph._element.makeelement(qn('w:r'), {})
    rPr = paragraph._element.makeelement(qn('w:rPr'), {})
    color = paragraph._element.makeelement(qn('w:color'), {qn('w:val'): '0000FF'})
    u = paragraph._element.makeelement(qn('w:u'), {qn('w:val'): 'single'})
    rPr.append(color)
    rPr.append(u)
    new_run.append(rPr)
    t = paragraph._element.makeelement(qn('w:t'), {})
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._element.append(hyperlink)

def add_heading(level, text, font_name='宋体', size=15):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.name = font_name
    return p

def add_body(text, font_name='宋体', size=12):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.name = font_name
    return p

def add_caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.size = Pt(9)
    run.font.name = '宋体'
    run.italic = True
    run.font.color.rgb = RGBColor(100, 100, 100)
    return p

def add_separator():
    p = doc.add_paragraph()
    run = p.add_run('-' * 40)
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(180, 180, 180)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

# ============ COVER TITLE ============
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('Word 文档处理能力测试')
run.bold = True
run.font.size = Pt(22)
run.font.name = '宋体'
run.font.color.rgb = RGBColor(0, 51, 153)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('Comprehensive Word Processing Capability Test')
run.italic = True
run.font.size = Pt(14)
run.font.name = 'Times New Roman'
run.font.color.rgb = RGBColor(102, 102, 102)

info = doc.add_paragraph()
info.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = info.add_run('python-docx + MCP safe-docx 双引擎协同')
run.font.size = Pt(11)
run.font.name = '宋体'
run.font.color.rgb = RGBColor(128, 128, 128)

doc.add_paragraph()

# ============ TOC ============
toc_items = [
    '一、字体与字号控制',
    '二、文字颜色与标记体系',
    '三、粗体 / 斜体 / 下划线格式',
    '四、超链接插入',
    '五、参考文献：脚注与上标引用',
    '六、图片插入与尺寸控制',
    '七、程序化生成数据图',
    '八、综合能力矩阵',
]
for item in toc_items:
    p = doc.add_paragraph()
    run = p.add_run(item)
    run.font.size = Pt(12)
    run.font.name = '宋体'

doc.add_paragraph()

# ============ 一、字体与字号 ============
add_heading(14, '一、字体与字号控制（Font & Size Control）')
add_body('以下示例展示了 python-docx 对不同字体族和字号的精确控制能力：', '宋体', 11)

font_samples = [
    (8,   '宋体',             False, False, False, '8pt  宋体 -- 极小字（脚注 / 页眉用）'),
    (9,   'Times New Roman',  False, True,  False, '9pt  Times New Roman Italic -- 图注 / 表格注文'),
    (10.5,'宋体',             False, False, False, '10.5pt 宋体 -- 中文公文正文标准'),
    (12,  'Times New Roman',  False, False, False, '12pt Times New Roman -- 英文正文标准'),
    (14,  '微软雅黑',         True,  False, False, '14pt 微软雅黑 Bold -- 段落标题候选'),
    (16,  '黑体',             True,  False, False, '16pt 黑体 Bold -- 二级标题常用'),
    (18,  '宋体',             True,  False, False, '18pt 宋体 Bold -- 一级标题'),
    (22,  'Times New Roman',  True,  False, False, '22pt Times New Roman Bold -- 文档大标题'),
]
for size, font_name, bold, italic, underline, text in font_samples:
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.name = font_name
    run.bold = bold
    run.italic = italic
    run.underline = underline

add_separator()

# ============ 二、颜色标记 ============
add_heading(14, '二、文字颜色与标记体系（Color Tagging）')

color_samples = [
    (RGBColor(238,   0,   0), 'EE0000 红色 -- 重要结论 / 原文核心标记'),
    (RGBColor(  0,   0, 255), '0000FF 蓝色 -- AI 补充建议 / 待审核内容'),
    (RGBColor(  0, 128,   0), '008000 绿色 -- 已验证 / 已确认结论'),
    (RGBColor(255, 128,   0), 'FF8000 橙色 -- 待确认 / 存疑 / 需进一步验证'),
    (RGBColor(128,   0, 128), '800080 紫色 -- 背景补充 / 前人工作总结'),
    (RGBColor(128, 128, 128), '808080 灰色 -- 注释 / 辅助信息'),
]
for color, text in color_samples:
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.color.rgb = color
    run.font.size = Pt(12)
    run.font.name = '宋体'

add_body('颜色标记策略建议：红=核心/新知、蓝=补充/审核、绿=确认、橙=待定。在 Notes.docx 中已用 0000FF 蓝色标记所有 AI 补充内容。', '宋体', 10)

add_separator()

# ============ 三、格式组合 ============
add_heading(14, '三、粗体 / 斜体 / 下划线格式组合（Formatting Effects）')

style_samples = [
    (True, False, False, '粗体 Bold -- 强调关键词、标题、重要结论'),
    (False, True, False, '斜体 Italic -- 外文术语、变量符号、书名'),
    (False, False, True, '下划线 Underline -- 次要标记、链接指示'),
    (True, True, False, '粗体+斜体 Bold+Italic -- 强强调，常用于核心概念'),
    (True, False, True, '粗体+下划线 Bold+Underline -- 警告/特别注意'),
    (True, True, True, '粗体+斜体+下划线 三者组合 -- 极强调（慎用）'),
]
for bold, italic, underline, text in style_samples:
    p = doc.add_paragraph()
    run = p.add_run(f'  {text}')
    run.bold = bold
    run.italic = italic
    run.underline = underline
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'

add_separator()

# ============ 四、超链接 ============
add_heading(14, '四、超链接插入（Hyperlink）')

add_body('python-docx 可通过 OOXML 直写插入真实超链接。以下为示例（Ctrl+Click 可跳转）：', '宋体', 11)

links = [
    ('https://doi.org/10.1016/0965-9773(93)90088-S', 'Weissmueller J. Nanostructured Materials, 1993'),
    ('https://doi.org/10.1126/science.1224817', 'Chookajorn T, Schuh C A. Science, 2012'),
    ('https://doi.org/10.1016/j.actamat.2010.10.027', 'Kirchheim R. Acta Materialia, 2002'),
]
for url, text in links:
    p = doc.add_paragraph()
    run = p.add_run('  - ')
    run.font.size = Pt(11)
    run.font.name = '宋体'
    add_hyperlink(p, url, text)

add_body('注：MCP safe-docx 同样支持通过 <a href="..."> 标签插入超链接。', '宋体', 10)

add_separator()

# ============ 五、参考文献 ============
add_heading(14, '五、参考文献：脚注与上标引用（References & Footnotes）')

add_body('以下段落使用了上标引用标记（蓝色上标数字），模仿学术论文中的参考文献引用格式：', '宋体', 11)

p1 = doc.add_paragraph()
run = p1.add_run('Weissmueller 模型')
run.font.name = 'Times New Roman'
run.font.size = Pt(12)
run.bold = True
run = p1.add_run(' 建立了晶界能随溶质偏聚变化的热力学框架')
run.font.name = '宋体'
run.font.size = Pt(12)
run = p1.add_run('[1]')
run.font.superscript = True
run.font.color.rgb = RGBColor(0, 0, 255)
run.font.size = Pt(9)

p2 = doc.add_paragraph()
run = p2.add_run('Zener 钉扎')
run.font.name = 'Times New Roman'
run.font.size = Pt(12)
run.bold = True
run = p2.add_run(' 是动力学稳定晶粒尺寸的经典机制')
run.font.name = '宋体'
run.font.size = Pt(12)
run = p2.add_run('[2]')
run.font.superscript = True
run.font.color.rgb = RGBColor(0, 0, 255)
run.font.size = Pt(9)

p3 = doc.add_paragraph()
run = p3.add_run('Gibbs 吸附等温式')
run.font.name = 'Times New Roman'
run.font.size = Pt(12)
run.bold = True
run = p3.add_run(' d-gamma = -Gamma x d-mu 给出了晶界能变化与溶质过剩量的定量关系')
run.font.name = '宋体'
run.font.size = Pt(12)
run = p3.add_run('[3]')
run.font.superscript = True
run.font.color.rgb = RGBColor(0, 0, 255)
run.font.size = Pt(9)

doc.add_paragraph()
ref_p = doc.add_paragraph()
run = ref_p.add_run('【参考文献列表】')
run.bold = True
run.font.size = Pt(11)
run.font.name = '宋体'

refs = [
    '[1] Weissmueller J. Alloy effects in nanostructures. Nanostructured Materials, 1993, 3(1-6): 261-272.',
    '[2] Smith C S. Grains, phases, and interfaces. Trans. Metall. Soc. AIME, 1948, 175: 15-51.',
    '[3] Gibbs J W. The Collected Works of J. Willard Gibbs. Vol. I. Longmans, Green and Co., 1928.',
    '[4] Chookajorn T, Murdoch H A, Schuh C A. Design of stable nanocrystalline alloys. Science, 2012, 337: 951-954.',
    '[5] Kirchheim R. Grain coarsening inhibited by solute segregation. Acta Materialia, 2002, 50(2): 413-419.',
]
for ref in refs:
    p = doc.add_paragraph()
    run = p.add_run(ref)
    run.font.size = Pt(9)
    run.font.name = 'Times New Roman'

add_body('提示：MCP safe-docx 的 add_footnote 工具可在此段落添加 Word 原生脚注。python-docx 难以原生实现脚注，建议用 MCP 工具补充。', '宋体', 10)

add_separator()

# ============ 六、图片插入 ============
add_heading(14, '六、图片插入与尺寸控制（Image Insertion & Sizing）')

img_path = r'C:\Users\yxh_s\Desktop\Grain boundary stability\sample_grain_boundary.png'

# Recreate image if missing
if not os.path.exists(img_path):
    random.seed(42)
    img = Image.new('RGB', (800, 500), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rectangle([(0, 0), (800, 40)], fill=(41, 65, 122))
    draw.text((300, 8), 'Grain Boundary Stabilization Schematic', fill=(255, 255, 255))
    draw.text((350, 28), '晶界稳定化示意图', fill=(255, 255, 220))
    for i in range(20):
        cx, cy = random.randint(80, 720), random.randint(120, 460)
        color = random.choice([(255,230,200), (200,230,255), (230,255,200), (255,220,220), (240,240,200)])
        n_vertices = random.randint(5, 8)
        radius = random.randint(30, 70)
        points = []
        for v in range(n_vertices):
            angle = 2 * math.pi * v / n_vertices + random.uniform(-0.2, 0.2)
            r = radius * random.uniform(0.7, 1.3)
            points.append((cx + int(r * math.cos(angle)), cy + int(r * math.sin(angle))))
        draw.polygon(points, fill=color, outline=(80, 80, 80), width=2)
    img.save(img_path, 'PNG')

size_demos = [
    (1.2, '1.2英寸 -- 缩略图'),
    (2.5, '2.5英寸 -- 正文插图'),
    (4.5, '4.5英寸 -- 跨栏大图'),
    (6.0, '6.0英寸 -- 全页宽图'),
]
for size_inch, label in size_demos:
    p = doc.add_paragraph()
    run = p.add_run(f'{label}:')
    run.font.size = Pt(10)
    run.font.name = '宋体'
    run.bold = True
    doc.add_picture(img_path, width=Inches(size_inch))

add_caption('图1: 纳米晶晶界稳定化示意图（同图多尺寸缩放演示）')

add_separator()

# ============ 七、程序化生成数据图 ============
add_heading(14, '七、程序化生成数据图（Programmatic Chart Generation）')

chart_path = r'C:\Users\yxh_s\Desktop\Grain boundary stability\sample_hall_petch.png'
if not os.path.exists(chart_path):
    chart = Image.new('RGB', (600, 350), color=(255, 255, 255))
    d = ImageDraw.Draw(chart)
    d.line([(80, 300), (580, 300)], fill=(0, 0, 0), width=2)
    d.line([(80, 300), (80, 30)], fill=(0, 0, 0), width=2)
    d.text((260, 320), 'Grain Size D (nm)', fill=(0, 0, 0))
    d.rectangle([(80, 20), (160, 280)], fill=(255, 200, 200), outline=(200, 0, 0))
    d.text((85, 170), 'HP Breakdown', fill=(200, 0, 0))
    bars = [
        (120, 200, '10', (0, 100, 200)),
        (220, 170, '50', (50, 120, 200)),
        (320, 140, '100', (100, 140, 200)),
        (420, 110, '500', (150, 160, 200)),
        (520, 80, 'CG', (200, 180, 200)),
    ]
    for x, h, lab, col in bars:
        d.rectangle([(x-28, 300-h), (x+28, 300)], fill=col, outline=(0, 0, 0))
        d.text((x-15, 310), lab, fill=(0, 0, 0))
    chart.save(chart_path, 'PNG')

doc.add_picture(chart_path, width=Inches(5.0))
add_caption('图2: 霍尔-佩奇关系示意图 -- Pillow 程序化绘图 + python-docx 嵌入 Word')

add_body('程序化绘图的优势：可通过数据驱动自动生成/更新图表，无需手动截图。适合实验数据自动报告生成流程。', '宋体', 10)

add_separator()

# ============ 八、综合能力矩阵 ============
add_heading(14, '八、综合能力矩阵（Capability Matrix）')

add_body('下表总结了在 Windows Word 处理中的完整工具链能力：', '宋体', 11)

table = doc.add_table(rows=12, cols=4)
table.style = 'Light Grid Accent 1'

headers = ['能力项', 'python-docx', 'MCP safe-docx', '推荐方案']
for i, h in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.text = h
    for p in cell.paragraphs:
        for run in p.runs:
            run.bold = True
            run.font.size = Pt(10)

data = [
    ['创建新文档',     'Yes - 完善',       'No',                   'python-docx'],
    ['字体族设置',     'Yes - 精准',       '部分（内联标签）',     'python-docx 预设'],
    ['字号控制',       'Yes - 精确到0.5pt','有限',                 'python-docx'],
    ['粗/斜/下划线',   'Yes',              'Yes - 内联标签',       '两者皆可'],
    ['文字颜色',       'Yes - RGB',        'Yes - hex color',      '两者皆可'],
    ['超链接',         'Yes - 原生OOXML',  'Yes - <a> 标签',       '两者皆可'],
    ['脚注',           'No - 极复杂',      'Yes - 原生API',        'MCP safe-docx'],
    ['评论/批注',      'No',               'Yes - 原生API',        'MCP safe-docx'],
    ['图片插入',       'Yes - 多格式',     'No',                   'python-docx'],
    ['段落级编辑',     '不方便',           'Yes - 便捷',           'MCP safe-docx'],
    ['表格',           'Yes - 完善',       'Warning - 有限',       'python-docx 建 + MCP 改'],
]
for row_idx, row_data in enumerate(data, 1):
    for col_idx, cell_text in enumerate(row_data):
        table.rows[row_idx].cells[col_idx].text = cell_text
        for p in table.rows[row_idx].cells[col_idx].paragraphs:
            for run in p.runs:
                run.font.size = Pt(9)

doc.add_paragraph()

# ============ FOOTER ============
add_separator()
footer = doc.add_paragraph()
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run('本测试文档由 python-docx 程序化生成 + MCP safe-docx 编辑，全面覆盖 Word 文档处理能力。')
run.font.size = Pt(9)
run.font.name = '宋体'
run.italic = True
run.font.color.rgb = RGBColor(128, 128, 128)

run = footer.add_run('\n生成方式：python-docx 创建框架/样式/图片/表格 + MCP safe-docx 补充脚注/评论/段落编辑')
run.font.size = Pt(8)
run.font.name = '宋体'
run.italic = True
run.font.color.rgb = RGBColor(150, 150, 150)

# ============ SAVE ============
output_path = r'C:\Users\yxh_s\Desktop\Grain boundary stability\Test_Comprehensive_Word_Capabilities.docx'
doc.save(output_path)
print(f'Comprehensive test document saved to: {output_path}')
print('Contains:')
print('  - Font/Size: 8pt~22pt, 4 font families')
print('  - Colors: 6-color tagging system')
print('  - Formatting: 6 style combinations')
print('  - Hyperlinks: 3 clickable DOI links')
print('  - References: superscript [1][2][3] + 5-item bibliography')
print('  - Images: 4 sizes (1.2" to 6.0")')
print('  - Chart: 1 programmatic Hall-Petch diagram')
print('  - Table: 11-row x 4-col capability matrix')
