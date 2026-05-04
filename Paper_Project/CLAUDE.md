# Paper Project — CLAUDE.md

## What This Is

A self-contained, shareable project for AI-assisted scientific paper writing using a validated dual-engine architecture:
- **python-docx** — structural document generation (new documents, styles, images, tables, hyperlinks)
- **MCP safe-docx** — paragraph-level editing (footnotes, comments, text replacement, track changes)
- **Claude** — natural-language orchestrator that auto-selects the right tool

No external dependencies beyond Python + python-docx + Pillow. Everything needed is in this folder.

## Tool Selection Rules (internal — user does not need to know)

| Task | Tool | Notes |
|------|------|-------|
| Create new document, set page layout, fonts, margins | **python-docx** | Write script → execute |
| Insert images (PNG/JPEG/TIFF/…) | **python-docx** | `doc.add_picture(path, width=Inches(N))` |
| Generate new tables | **python-docx** | MCP can edit text in existing tables only |
| Add hyperlinks | Both | python-docx for new docs, MCP `<a>` tags for existing |
| Insert/delete/modify paragraphs | **MCP** | `insert_paragraph`, `replace_text` |
| Add native Word footnotes | **MCP** | `add_footnote` — python-docx cannot do this |
| Add comments/annotations | **MCP** | `add_comment` |
| Track-changes comparison | **MCP** | `compare_documents`, `extract_revisions` |
| Batch find-and-replace | **MCP** | `grep` + `replace_text` |
| Bold/italic/underline/color formatting | Both | python-docx for new docs, MCP inline tags for existing |

**Golden rule**: python-docx builds the skeleton FIRST. MCP polishes SECOND. Never re-run python-docx after MCP edits — it overwrites them. If you must rebuild, re-apply all MCP edits afterwards.

## Environment

- **Python path** (Windows): `C:/Program Files/Python312/python.exe`
- **Required packages**: `python-docx`, `Pillow`
- **Install**: `python -m pip install python-docx Pillow`
- **If PyPI times out** (China): use `-i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn`

## Project Structure

```
Paper_Project/
├── CLAUDE.md                          ← Auto-read by Claude Code on entry
├── README.md                          ← Project overview for humans
├── Data/
│   ├── Raw/                           ← Original data (read-only)
│   ├── Interim/                       ← Intermediate cleaning outputs
│   └── Final/                         ← Analysis-ready data
├── Program/
│   ├── master.py                      ← ★ Master build script (single entry point)
│   ├── build_acta_manuscript.py       ← Acta Materialia manuscript generator
│   ├── build_tutorial.py              ← User tutorial document generator
│   ├── build_comprehensive_doc.py     ← Full capability test document generator
│   ├── Clean/                         ← Data cleaning scripts (consumes Data/Raw)
│   ├── Analysis/                      ← Analysis + figure/table scripts (consumes Data/Final)
│   ├── temp/                          ← Experimental / work-in-progress scripts
│   └── discarded/                     ← Deprecated but preserved scripts
├── Results/
│   ├── tab/                           ← Final tables
│   ├── fig/                           ← Final figures
│   │   ├── sample_grain_boundary.png  ← Example: GB stabilization schematic
│   │   └── sample_hall_petch.png      ← Example: Hall-Petch relationship diagram
│   └── temp/                          ← Exploratory intermediate outputs
├── Manuscripts/
│   ├── Acta_style_manuscript.docx     ← ★ Main manuscript (Acta Materialia format, English)
│   ├── 教程_Word论文写作教程.docx      ← User-facing tutorial (Chinese)
│   ├── 示例_综合功能测试.docx          ← Full capability demonstration document
│   ├── 示例_图片插入测试.docx          ← Image insertion test (4 sizes)
│   ├── 示例_参考文献字体测试.docx      ← Reference, footnote & font test
│   └── 示例_参考文献图片测试.docx      ← Reference & image combination test
├── Submissions/                       ← Self-contained submission packages
└── Tasks/
    └── current_tasks.md               ← Current task status (keep updated)
```

## Journal Formatting Rules (mandatory for all manuscripts)

These rules were validated against Acta Materialia specifications. Apply them to every manuscript build script:

### (1) Justified Alignment (两端对齐)
- All body paragraphs must use `WD_ALIGN_PARAGRAPH.JUSTIFY`
- Title page elements (title, authors, affiliations) may use `CENTER`
- Section headings may use `LEFT`
- Code: `p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY`

### (2) Hyperlinked In-Text References
- Every in-text citation marker `[N]` must be a hyperlink pointing to its reference list entry
- Use Word internal bookmarks: each reference list item gets `w:bookmarkStart` with `_RefN`
- Use anchor-based hyperlinks (`w:anchor`, NOT OPC relationships) to avoid OPC corruption
- Reference markers should be blue (#0000FF) superscript to visually distinguish them
- This enables Ctrl+Click navigation from citation to reference

### (3) Three-Line Tables (三线表)

All tables must use three-line formatting:
- Line 1 — thick (1.5 pt) above header row
- Line 2 — thin  (0.5 pt) below header row (header-data separator)
- Line 3 — thick (1.5 pt) below last data row
- No vertical lines, no horizontal lines between data rows

**Implementation principles** (validated in Word, built from OOXML ECMA-376 spec):
1. Remove `tblBorders` entirely (avoids `insideH=none` suppressing cell-level borders)
2. Every cell gets explicit `tcBorders` on all 4 sides — no inheritance, no conflict resolution
3. `val='nil'` for no-border positions, `('single','4')` thin, `('single','12')` thick
4. Call `three_line_table()` **after** filling all cell content

**Standard implementation** (copy into new build scripts):

```python
def _remove_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    for old in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(old)


def _set_tc_border(cell, top=None, bottom=None, left='nil', right='nil'):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:tcBorders')):
        tcPr.remove(old)
    tcB = OxmlElement('w:tcBorders')
    tcPr.append(tcB)

    def add_border(pos, val='nil', sz='0'):
        b = OxmlElement(f'w:{pos}')
        b.set(qn('w:val'), val)
        b.set(qn('w:sz'), str(sz))
        b.set(qn('w:space'), '0')
        b.set(qn('w:color'), '000000')
        tcB.append(b)

    if top is not None:
        add_border('top', top[0], top[1])
    else:
        add_border('top', 'nil', '0')
    if bottom is not None:
        add_border('bottom', bottom[0], bottom[1])
    else:
        add_border('bottom', 'nil', '0')
    add_border('left', left, '0')
    add_border('right', right, '0')


def three_line_table(table):
    _remove_table_borders(table)
    nrows = len(table.rows)
    if nrows == 0:
        return
    for ri, row in enumerate(table.rows):
        for cell in row.cells:
            if ri == 0 and nrows == 1:
                _set_tc_border(cell, top=('single','12'), bottom=('single','12'))
            elif ri == 0:
                _set_tc_border(cell, top=('single','12'), bottom=('single','4'))
            elif ri == 1 and ri == nrows - 1:
                _set_tc_border(cell, top=('single','4'), bottom=('single','12'))
            elif ri == 1:
                _set_tc_border(cell, top=('single','4'))
            elif ri == nrows - 1:
                _set_tc_border(cell, bottom=('single','12'))
            else:
                _set_tc_border(cell)
```

Usage: `t = doc.add_table(rows=N, cols=M); /* fill content */; three_line_table(t)`

### (4) Real Images (No Placeholders)
- Never use text placeholders like `[Figure 1: description]`
- Always embed actual images via `doc.add_picture(path, width=Inches(N))`
- Image files must exist in `Results/fig/` before building
- Use `os.path.exists()` check with fallback text only for missing files
- Caption format: `Fig. N. Description.` below the image, 10pt italic

### (5) Reference Format — Acta Materialia [N] Style
- References numbered sequentially in order of appearance
- Format: `[N] Authors, Title, Journal Volume (Year) Pages. DOI`
- All author names, full article titles required
- Journal names abbreviated per ISI standard
- Year in parentheses after journal name, not at end
- Hanging indent: `left_indent = Cm(1.27)`, `first_line_indent = Cm(-1.27)`

### (6) General Manuscript Specs
- Page: US Letter, 2.54 cm (1 inch) margins on all sides
- Font: Times New Roman 12pt throughout
- Spacing: double (2.0 line spacing)
- Abstract: not in section numbering, <300 words
- Keywords: max 5, immediately after abstract
- Sections: numbered 1., 2., … with subsections N.1, N.2, …
- Page numbers: centered in footer

## Reproducible Build Pipeline

```
Data/Raw → Program/Clean → Data/Interim → Data/Final → Program/Analysis → Results/ → Manuscripts/
```

Execute the full pipeline: `python Program/master.py` (from within Paper_Project/)

## Color-Tagging Convention

When adding content that needs user review, tag it so it's visually distinct:

| Color | Hex | Meaning |
|-------|-----|---------|
| Red | EE0000 | Core finding / original highlight |
| **Blue** | **0000FF** | **AI-generated, pending user review** ← default for AI additions |
| Green | 008000 | Verified by user |
| Orange | FF8000 | Uncertain / needs follow-up |
| Purple | 800080 | Background context / prior work |
| Gray | 808080 | Annotation / metadata (remove before final) |

For MCP insertions, prefix AI-added text with `【AI补充】` and use blue (#0000FF) text color.

## The Three Key Build Scripts

All in `Program/`. These are the best reference for how to do anything:

1. **`build_acta_manuscript.py`** — Produces a journal-submission-quality manuscript (US Letter, 1 inch margins, Times New Roman 12pt, double-spaced, numbered sections, [N] references, page numbers). This is the gold standard for formatting.

2. **`build_comprehensive_doc.py`** — Demonstrates every capability: 8 font sizes, 4 font families, 6 color tags, 3 hyperlinks, superscript references, 4 image sizes, a programmatic chart, and an 11-row capability matrix table.

3. **`build_tutorial.py`** — Multi-section tutorial document with 8 tables and full text formatting.

## Common Workflow Patterns

### Create a new manuscript
1. User says "write a paper about X, format for Journal Y"
2. Write a build script in `Program/` (use `build_acta_manuscript.py` as template)
3. Execute: `python Program/build_xxx.py`
4. Output goes to `Manuscripts/`
5. Use MCP `add_footnote` for native Word footnotes
6. Update `Tasks/current_tasks.md`

### Edit an existing manuscript
1. MCP `read_file` to get paragraph `_bk_*` IDs
2. MCP `replace_text` / `insert_paragraph` / `clear_formatting` as needed
3. MCP `save`
4. Do NOT re-run python-docx build script

### Rebuild from updated data
1. Update data in `Data/Final/`
2. Edit and re-run the build script
3. Re-apply MCP edits (they will be lost)

## Key Constraints

1. **No image support in MCP** — all images go through python-docx
2. **No equation support** — use LaTeX → image, or add manually in Word
3. **MCP edits lost on python-docx rebuild** — sequence matters
4. **Footnotes are MCP-only** — python-docx can't do native Word footnotes
5. **python-docx can't create from nothing without a script** — always write to a `.py` file first, then execute
