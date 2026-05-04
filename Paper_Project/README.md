# 论文项目模板

基于双引擎架构（python-docx + MCP safe-docx）的 AI 辅助论文写作项目。

## 快速开始

### 环境准备

```bash
pip install python-docx Pillow
```

### 生成示例稿件

```bash
cd Program
python build_acta_manuscript.py     # Acta Materialia 格式论文
python build_comprehensive_doc.py   # 综合功能演示文档
python build_tutorial.py            # 使用教程文档
```

输出文件在 `Manuscripts/` 中。

## 双引擎架构

| 引擎 | 用途 | 何时使用 |
|------|------|---------|
| **python-docx** | 创建文档、设定样式、插入图片、生成表格 | 建框架、插图片、建表格 |
| **MCP safe-docx** | 段落编辑、脚注、评论、文本替换 | 改文字、加脚注、加评论 |

详细规则见 `CLAUDE.md`（Claude Code 自动读取）。

## 文件夹说明

| 文件夹 | 用途 |
|--------|------|
| Data/Raw | 原始数据（只读） |
| Data/Interim | 清洗中间产物 |
| Data/Final | 分析用最终数据 |
| Program/Clean | 数据清洗脚本 |
| Program/Analysis | 分析脚本（消费 Data/Final） |
| Program/temp | 临时试错脚本 |
| Program/discarded | 废弃但保留的旧脚本 |
| Results/tab | 最终表格 |
| Results/fig | 最终图形 |
| Results/temp | 探索性中间结果 |
| Manuscripts | 中文稿、英文稿 |
| Submissions | 投稿打包（自包含） |
| Tasks | 当前任务与协作记录 |

## 稿件清单

| 文件 | 说明 |
|------|------|
| `Manuscripts/Acta_style_manuscript.docx` | ★ 主稿件 — 按 Acta Materialia 规格排版 |
| `Manuscripts/教程_Word论文写作教程.docx` | 用户教程 — 如何与 Claude 协作写论文 |
| `Manuscripts/示例_综合功能测试.docx` | 功能演示 — 所有 Word 处理能力 |
| `Manuscripts/示例_图片插入测试.docx` | 图片插入测试 |
| `Manuscripts/示例_参考文献字体测试.docx` | 参考文献与字体测试 |
| `Manuscripts/示例_参考文献图片测试.docx` | 参考文献与图片测试 |

## 构建管线

```
Data/Raw → Program/Clean → Data/Interim → Data/Final → Program/Analysis → Results/ → Manuscripts/ → Submissions/
```

## 与 Claude 协作

1. **CLAUDE.md** 包含 Claude 自动指令（工具选择规则、颜色标记约定、工作流模板）
2. 当前任务状态记录在 `Tasks/current_tasks.md`
3. 正文只引用 `Results/` 中的最终图表
4. 所有代码写入 `Program/`
