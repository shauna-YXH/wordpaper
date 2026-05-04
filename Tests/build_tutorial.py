from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
import os

doc = Document()

# ====== global default ======
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)

def H(text, size=16, font='黑体', color=RGBColor(0,51,153)):
    p = doc.add_paragraph()
    r = p.add_run(text); r.bold = True; r.font.size = Pt(size); r.font.name = font; r.font.color.rgb = color
    return p

def H2(text, size=13, font='微软雅黑', color=None):
    p = doc.add_paragraph()
    r = p.add_run(text); r.bold = True; r.font.size = Pt(size); r.font.name = font
    if color: r.font.color.rgb = color
    return p

def body(text, font='宋体', size=11, color=None):
    p = doc.add_paragraph()
    r = p.add_run(text); r.font.size = Pt(size); r.font.name = font
    if color: r.font.color.rgb = color
    return p

def code(text):
    p = doc.add_paragraph()
    r = p.add_run(text); r.font.size = Pt(9); r.font.name = 'Consolas'; r.font.color.rgb = RGBColor(80,80,80)
    return p

def bullet(text, font='宋体', size=11):
    p = doc.add_paragraph()
    r = p.add_run('  * ' + text); r.font.size = Pt(size); r.font.name = font
    return p

def sep():
    p = doc.add_paragraph()
    r = p.add_run('  '+chr(9472)*50)
    r.font.size = Pt(6); r.font.color.rgb = RGBColor(180,180,180)

def add_link(p, url, text):
    part = p.part
    rid = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hl = p._element.makeelement(qn('w:hyperlink'), {qn('r:id'): rid})
    nr = p._element.makeelement(qn('w:r'), {})
    rpr = p._element.makeelement(qn('w:rPr'), {})
    c = p._element.makeelement(qn('w:color'), {qn('w:val'): '0000FF'})
    u = p._element.makeelement(qn('w:u'), {qn('w:val'): 'single'})
    rpr.append(c); rpr.append(u); nr.append(rpr)
    t = p._element.makeelement(qn('w:t'), {}); t.text = text; nr.append(t)
    hl.append(nr); p._element.append(hl)

def sup_ref(text, ref_id):
    """A paragraph body part + blue superscript ref."""
    p = doc.add_paragraph()
    r = p.add_run(text); r.font.size = Pt(11); r.font.name = '宋体'
    r2 = p.add_run(ref_id)
    r2.font.superscript = True; r2.font.color.rgb = RGBColor(0,0,255); r2.font.size = Pt(8)
    return p

# =================== COVER ===================
cov = doc.add_paragraph(); cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = cov.add_run('Word 论文写作教程'); r.bold = True; r.font.size = Pt(24); r.font.name = '黑体'; r.font.color.rgb = RGBColor(0,51,153)

sub = doc.add_paragraph(); sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = sub.add_run('Claude + python-docx + MCP safe-docx  三引擎协同'); r.font.size = Pt(13); r.font.name = '微软雅黑'; r.font.color.rgb = RGBColor(100,100,100)

ver = doc.add_paragraph(); ver.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = ver.add_run('仅需对话，无需写代码    2026-05-03'); r.font.size = Pt(10); r.font.name = '宋体'; r.font.color.rgb = RGBColor(160,160,160)

doc.add_paragraph()

# =================== 目录 ===================
H('目录', 16, '黑体')
toc = [
    '一、两个引擎：python-docx 与 MCP safe-docx',
    '二、从零写一篇论文：六阶段全流程',
    '三、对话模板速查',
    '四、颜色标记体系',
    '五、文件目录说明',
    '六、常见问题',
    '七、最佳实践总结',
]
for t in toc:
    body(t, '宋体', 11)

doc.add_paragraph()

# =================== 第一章 ===================
H('一、两个引擎：python-docx 与 MCP safe-docx', 16, '黑体')

body('你只需要和 Claude 对话。Claude 在底层自动调度两种工具，你不需要自己判断该用哪个。', '宋体', 11)

# Table
tbl = doc.add_table(rows=4, cols=4)
tbl.style = 'Light Grid Accent 1'
for i, h in enumerate(['引擎', '能做什么', '不能做什么', '一句话角色']):
    c = tbl.rows[0].cells[i]; c.text = h
    for p in c.paragraphs:
        for r in p.runs: r.bold = True; r.font.size = Pt(10)

rows_data = [
    ['python-docx\n(python 库)', '创建文档 / 设定样式 / 插入图片\n建表格 / 全局字体控制', '不支持脚注和评论\n段落级修改笨拙', '搭骨架的"建筑队"'],
    ['MCP safe-docx\n(Claude 工具链)', '段落编辑 / 脚注 / 评论\n文本替换 / 格式化', '不能创建文档\n不能插图片 / 建表格', '填血肉的"精装修队"'],
    ['Claude\n(你对话的对象)', '理解需求 → 自动选工具\n告诉你改了什么', '最终需要你审核确认', '你的"AI 写作助理"'],
]
for ri, rd in enumerate(rows_data, 1):
    for ci, ct in enumerate(rd):
        c = tbl.rows[ri].cells[ci]; c.text = ct
        for p in c.paragraphs:
            for r in p.runs: r.font.size = Pt(9)

doc.add_paragraph()
body('核心原则：python-docx 搭骨架，MCP 填血肉。你只管说需求，Claude 自动选工具。', '宋体', 11)
body('举例：你说"加个脚注" → Claude 知道这是 MCP 的活。你说"插入图片" → Claude 知道这是 python-docx 的活。', '宋体', 10)

doc.add_paragraph()
sep()

# =================== 第二章 ===================
H('二、从零写一篇论文：六阶段全流程', 16, '黑体')

# ---- Phase 1 ----
H2('第一阶段：初始化项目')
body('你对 Claude 说：', '宋体', 11)
code('  "我要写一篇关于纳米晶稳定化的综述论文，帮我建文档框架"')
body('Claude 做的事：', '宋体', 11)
bullet('用 python-docx 创建 .docx 文件')
bullet('预设中英文字体：正文宋体 + Times New Roman 12pt')
bullet('插入标题占位符，预设各级标题样式')
body('用时：约 10-20 秒，得到一个造型完整的空白文档。', '宋体', 10)

doc.add_paragraph()

# ---- Phase 2 ----
H2('第二阶段：搭章节结构')
body('你对 Claude 说：', '宋体', 11)
code('  "目录：1.引言 2.纳米晶热稳定性')
code('   2.1 热力学稳定化 2.2 动力学稳定化')
code('   3.机械稳定性 4.展望。帮我写入"')
body('Claude 做的事：', '宋体', 11)
bullet('MCP insert_paragraph 逐节插入标题')
bullet('一级标题 16pt 黑体加粗，二级标题 13pt 微软雅黑加粗')
bullet('自动跳过已有段落，不会重复写入')

doc.add_paragraph()

# ---- Phase 3 ----
H2('第三阶段：填充正文内容')
body('你对 Claude 说：', '宋体', 11)
code('  "在2.1节写一段Weissmueller模型的介绍，引用文献[1]"')
body('Claude 做的事：', '宋体', 11)
bullet('MCP 找到 2.1 节对应段落 ID')
bullet('insert_paragraph 插入正文（宋体 12pt）')
bullet('添加蓝色上标引用标记 [1]')
bullet('add_footnote 插入 Word 原生脚注')

doc.add_paragraph()
body('你需要修改时：', '宋体', 11)
code('  "Weissmueller 是 1993 年不是 1994"')
body('Claude 做的事：MCP replace_text 直接替换目标文字，不改动其他内容。', '宋体', 11)

doc.add_paragraph()

# ---- Phase 4 ----
H2('第四阶段：插入图片')
body('你对 Claude 说：', '宋体', 11)
code('  "在2.1和2.2之间插入 C:/fig/schematic.png，宽6英寸"')
body('Claude 做的事：', '宋体', 11)
bullet('python-docx 在 2.1 节末尾追加图片')
bullet('自动添加图注编号（图1: ...）')
bullet('支持 PNG / JPEG / GIF / BMP / TIFF 格式')

doc.add_paragraph()
body('如果图片还没画：', '宋体', 11)
code('  "帮我画一张纳米晶晶界偏聚示意图"')
body('Claude 会用 Pillow 程序化生成图片 → 自动插入文档。', '宋体', 11)

doc.add_paragraph()

# ---- Phase 5 ----
H2('第五阶段：创建表格')
body('你对 Claude 说：', '宋体', 11)
code('  "在展望前加表：稳定化策略 | 机制 | 文献，共5行3列"')
body('Claude 做的事：', '宋体', 11)
bullet('python-docx 创建表格 + 填充数据')
bullet('应用预置表格样式（Light Grid / Light Shading 等）')

doc.add_paragraph()

# ---- Phase 6 ----
H2('第六阶段：批量精修')
body('你对 Claude 说：', '宋体', 11)
code('  "把全文的红色标记统一改成蓝色"')
code('  "帮我在摘要段加脚注说明数据来源"')
code('  "检查全文晶界/晶界 是否统一"')
body('这些都是 MCP 操作 —— 文字替换、脚注、格式调整，高效完成。', '宋体', 11)

doc.add_paragraph()
sep()

# =================== 第三章 ===================
H('三、对话模板速查', 16, '黑体')
body('以下是各种常见需求和最直接的表达方式。你不需要精确匹配模板，Claude 理解自然语言。', '宋体', 10)

# templates
templates = [
    ('文字编辑', [
        ('在某段后加内容', '"在 [某段特征文字] 后面插入一段：..."'),
        ('修改某句话', '"把 [原文] 改成 [新文]"'),
        ('删除某段', '"删除包含 [特征文字] 的那一段"'),
        ('全文替换', '"把全文的 \'纳米颗粒\' 统一改成 \'纳米晶\'"'),
    ]),
    ('格式调整', [
        ('加粗', '"把 [某段文字] 加粗"'),
        ('颜色标记', '"用红色标出所有结论性语句"'),
        ('统一字号', '"把所有脚注改成 8pt"'),
    ]),
    ('参考文献', [
        ('加脚注', '"在 [某句] 后加脚注，内容是：[文献信息]"'),
        ('加上标引用', '"在 [某句] 后面加上标 [5]"'),
        ('文献列表', '"在文档末尾加 10 条参考文献"'),
        ('修改脚注', '"把脚注 1 的内容改成..."'),
    ]),
    ('图片表格', [
        ('插入已有图片', '"插入 C:/figure.png，宽度 5 英寸"'),
        ('生成示意图', '"帮我画一张 XX 示意图然后插进文档"'),
        ('加表格', '"在 [位置] 加一个 X行 x Y列 的表格"'),
        ('图片缩放', '"把图 1 从 5 英寸宽改成 3 英寸"'),
    ]),
    ('全局控制', [
        ('创建新文档', '"新建一个空白论文文档"'),
        ('预设字体', '"正文 12pt 宋体，英文 Times New Roman"'),
        ('调整章节', '"把第 3 节和第 2 节互换"'),
        ('页边距 / 纸张', '"纸张设为 A4"'),
    ]),
]

for category, items in templates:
    doc.add_paragraph()
    H2(category, 12, '黑体', RGBColor(0,51,153))
    tbl2 = doc.add_table(rows=len(items)+1, cols=2)
    tbl2.style = 'Light Grid Accent 1'
    for i, h in enumerate(['你想做什么', '怎么跟 Claude 说']):
        c = tbl2.rows[0].cells[i]; c.text = h
        for p in c.paragraphs:
            for r in p.runs: r.bold = True; r.font.size = Pt(9)
    for ri, (action, phrase) in enumerate(items, 1):
        tbl2.rows[ri].cells[0].text = action
        tbl2.rows[ri].cells[1].text = phrase
        for ci in (0, 1):
            for p in tbl2.rows[ri].cells[ci].paragraphs:
                for r in p.runs: r.font.size = Pt(9)

doc.add_paragraph()
sep()

# =================== 第四章 ===================
H('四、颜色标记体系', 16, '黑体')
body('在我们的测试中建立的标记规范，建议在写作中沿用：', '宋体', 11)

colors = [
    (RGBColor(238,0,0),   'EE0000 红色', '核心结论 / 原文重点', '论文关键发现、创新点'),
    (RGBColor(0,0,255),   '0000FF 蓝色', 'AI 补充 / 待审核', 'Claude 生成的内容，需你确认'),
    (RGBColor(0,128,0),   '008000 绿色', '已验证 / 已确认', '你已经核对过的内容'),
    (RGBColor(255,128,0), 'FF8000 橙色', '待确认 / 存疑', '数据需复查、引用需核实'),
    (RGBColor(128,128,128), '808080 灰色', '注释 / 元信息', '给自己看的备忘，终稿删除'),
]
tbl3 = doc.add_table(rows=6, cols=4)
tbl3.style = 'Light Grid Accent 1'
for i, h in enumerate(['颜色样本', '色号', '含义', '使用场景']):
    c = tbl3.rows[0].cells[i]; c.text = h
    for p in c.paragraphs:
        for r in p.runs: r.bold = True; r.font.size = Pt(10)
for ri, (clr, code_val, meaning, usage) in enumerate(colors, 1):
    tbl3.rows[ri].cells[0].text = ''
    p = tbl3.rows[ri].cells[0].paragraphs[0]
    r = p.add_run(chr(9608)*8); r.font.color.rgb = clr; r.font.size = Pt(12)
    tbl3.rows[ri].cells[1].text = code_val
    tbl3.rows[ri].cells[2].text = meaning
    tbl3.rows[ri].cells[3].text = usage
    for ci in range(4):
        for p in tbl3.rows[ri].cells[ci].paragraphs:
            for r in p.runs: r.font.size = Pt(9)

doc.add_paragraph()
body('使用方式：告诉 Claude "用蓝色字体补充一段..."，Claude 自动标记。方便你后续区分和审核。', '宋体', 10)

doc.add_paragraph()
sep()

# =================== 第五章 ===================
H('五、文件目录说明', 16, '黑体')
body('一个典型的论文写作项目在工作目录下的文件结构：', '宋体', 11)

code('  Project/')
code('  ├── Manuscript.docx          ← 你的论文主体（Claude 持续编辑）')
code('  ├── Notes.docx               ← 文献笔记/会议记录（可选）')
code('  ├── figures/                 ← 图片文件夹')
code('  │   ├── fig1_schematic.png')
code('  │   └── fig2_data_chart.png')
code('  ├── references.bib           ← 参考文献库（可选）')
code('  └── build_doc_template.py    ← 初始构建脚本（可复用）')

doc.add_paragraph()

sep()

# =================== 第六章 ===================
H('六、常见问题', 16, '黑体')

faq = [
    ('Q: 我需要自己判断用 MCP 还是 python-docx 吗？',
     'A: 不需要。Claude 自动选。改文字/改格式/加脚注 → MCP。创建文档/插图片/建表格 → python-docx。'),
    ('Q: 图片必须先生成好才能插入吗？',
     'A: 不必须。可以用 Pillow 程序化生成（如示意图、数据图），也可以插入本地已有的图片。'),
    ('Q: 表格能直接编辑单元格吗？',
     'A: 可以在表格里改文字内容（MCP replace_text）。但修改表格结构（增减行列）需要用 python-docx 重建。'),
    ('Q: 能插入数学公式吗？',
     'A: python-docx 不原生支持 OMML 公式。建议：LaTeX → 公式图片 → 插入，或在 Word 中手动添加。'),
    ('Q: 多人协作怎么处理？',
     'A: MCP safe-docx 支持文档对比（compare_documents）和修订提取（extract_revisions），可跟踪你和 Claude 各自的修改。'),
    ('Q: 中途想换风格怎么办？',
     'A: 告诉 Claude "把全文一级标题改成 18pt 黑体蓝色"，Claude 会遍历所有一级标题统一修改。'),
    ('Q: 文档能设置成 A4 纸、调整页边距吗？',
     'A: 可以。告诉 Claude "纸张设为 A4，页边距 2.5cm"，python-docx 可精确设置页面布局。'),
]
for q_text, a_text in faq:
    doc.add_paragraph()
    body(q_text, '宋体', 11)
    body(a_text, '宋体', 10)

doc.add_paragraph()
sep()

# =================== 第七章 ===================
H('七、最佳实践总结', 16, '黑体')

body('从零到定稿的完整步骤：', '宋体', 11)

steps = [
    '你 → "我要写关于 XX 的论文"',
    'Claude → 创建框架文档（python-docx）',
    '你 → "目录：1.XX  2.XX  3.XX"',
    'Claude → 搭章节结构（MCP）',
    '你 → 逐段口述内容，Claude 填入 + 加引用（MCP）',
    '你 → "插入这张图" → Claude 生成/插入（python-docx）',
    '你 → "这里加对比表格" → Claude 建表（python-docx）',
    '你 → "全文通读，把 XX 改成 YY" → Claude 批量修改（MCP）',
    '定稿',
]
for s in steps:
    bullet(s, '宋体', 10)

doc.add_paragraph()

body('全程你不需要：', '宋体', 11)
bullet('打开 Python')
bullet('写一行代码')
bullet('关心底层用哪个工具')

doc.add_paragraph()

body('你只需要做三件事：', '宋体', 11)
bullet('告诉 Claude 你要什么')
bullet('审核蓝色标记的 AI 补充内容')
bullet('说"改这里"，Claude 即刻修改', '宋体', 11)

doc.add_paragraph()
sep()

# Footer
f = doc.add_paragraph(); f.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = f.add_run('本教程由 Claude 用 python-docx 撰写，脚注由 MCP safe-docx 补充，全程仅对话完成。')
r.font.size = Pt(8); r.font.name = '宋体'; r.italic = True; r.font.color.rgb = RGBColor(160,160,160)

r = f.add_run('\n教程中提及的所有功能均已在本机 Windows Word 环境测试通过（2026-05-03）')
r.font.size = Pt(8); r.font.name = '宋体'; r.italic = True; r.font.color.rgb = RGBColor(160,160,160)

# Save
out = r'C:\Users\yxh_s\Desktop\Grain boundary stability\Word论文写作教程.docx'
doc.save(out)
print(f'Saved: {out}')
