import os
import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

def parse_markdown_to_docx(md_content, output_path):
    """Convert markdown content to Word document."""
    doc = Document()

    # Set default font
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)

    lines = md_content.split('\n')
    i = 0
    in_table = False
    table_data = []
    in_code_block = False
    code_content = []

    while i < len(lines):
        line = lines[i]

        # Code block handling
        if line.strip().startswith('```'):
            if in_code_block:
                # End code block - add as paragraph with monospace
                if code_content:
                    p = doc.add_paragraph()
                    p.style = 'Normal'
                    run = p.add_run('\n'.join(code_content))
                    run.font.name = 'Consolas'
                    run.font.size = Pt(9)
                code_content = []
                in_code_block = False
            else:
                in_code_block = True
            i += 1
            continue

        if in_code_block:
            code_content.append(line)
            i += 1
            continue

        # Skip empty lines
        if not line.strip():
            i += 1
            continue

        # Skip horizontal rules
        if line.strip() == '---':
            i += 1
            continue

        # Table handling
        if '|' in line and not line.strip().startswith('#'):
            if not in_table:
                in_table = True
                table_data = []

            # Parse table row
            cells = [c.strip() for c in line.split('|')]
            cells = [c for c in cells if c]  # Remove empty cells

            # Skip separator rows (containing only dashes)
            if cells and not all(re.match(r'^[-:]+$', c) for c in cells):
                table_data.append(cells)

            i += 1
            continue
        elif in_table:
            # End of table - create Word table
            if table_data:
                num_cols = max(len(row) for row in table_data)
                table = doc.add_table(rows=len(table_data), cols=num_cols)
                table.style = 'Table Grid'

                for row_idx, row_data in enumerate(table_data):
                    for col_idx, cell_text in enumerate(row_data):
                        if col_idx < num_cols:
                            cell = table.rows[row_idx].cells[col_idx]
                            # Clean markdown formatting
                            clean_text = re.sub(r'\*\*([^*]+)\*\*', r'\1', cell_text)
                            clean_text = re.sub(r'\*([^*]+)\*', r'\1', clean_text)
                            clean_text = re.sub(r'`([^`]+)`', r'\1', clean_text)
                            cell.text = clean_text

                            # Bold for header row
                            if row_idx == 0:
                                for paragraph in cell.paragraphs:
                                    for run in paragraph.runs:
                                        run.bold = True

                doc.add_paragraph()  # Space after table

            in_table = False
            table_data = []
            # Don't increment i, process current line
            continue

        # Headers
        if line.startswith('# '):
            p = doc.add_heading(line[2:].strip(), level=0)
            i += 1
            continue
        elif line.startswith('## '):
            doc.add_heading(line[3:].strip(), level=1)
            i += 1
            continue
        elif line.startswith('### '):
            doc.add_heading(line[4:].strip(), level=2)
            i += 1
            continue
        elif line.startswith('#### '):
            doc.add_heading(line[5:].strip(), level=3)
            i += 1
            continue

        # Blockquotes
        if line.startswith('>'):
            text = line[1:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.5)
            run = p.add_run(text)
            run.italic = True
            i += 1
            continue

        # List items
        if line.strip().startswith('- ') or line.strip().startswith('* '):
            text = line.strip()[2:]
            # Clean markdown formatting
            text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
            text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)  # Remove links
            p = doc.add_paragraph(text, style='List Bullet')
            i += 1
            continue

        # Numbered list
        if re.match(r'^\d+\.\s', line.strip()):
            text = re.sub(r'^\d+\.\s', '', line.strip())
            text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
            text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
            p = doc.add_paragraph(text, style='List Number')
            i += 1
            continue

        # Checkbox items
        if '- [ ]' in line or '- [x]' in line:
            text = re.sub(r'- \[[x ]\]\s*', '', line.strip())
            text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
            p = doc.add_paragraph('☐ ' + text if '- [ ]' in line else '☑ ' + text)
            i += 1
            continue

        # Regular paragraph
        text = line.strip()
        # Clean markdown formatting
        text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
        text = re.sub(r'\*([^*]+)\*', r'\1', text)
        text = re.sub(r'`([^`]+)`', r'\1', text)
        text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)

        if text:
            doc.add_paragraph(text)

        i += 1

    # Handle remaining table
    if in_table and table_data:
        num_cols = max(len(row) for row in table_data)
        table = doc.add_table(rows=len(table_data), cols=num_cols)
        table.style = 'Table Grid'

        for row_idx, row_data in enumerate(table_data):
            for col_idx, cell_text in enumerate(row_data):
                if col_idx < num_cols:
                    cell = table.rows[row_idx].cells[col_idx]
                    clean_text = re.sub(r'\*\*([^*]+)\*\*', r'\1', cell_text)
                    clean_text = re.sub(r'\*([^*]+)\*', r'\1', clean_text)
                    cell.text = clean_text

    doc.save(output_path)
    print(f"Created: {output_path}")

# Files to convert
files = [
    (r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Александр Заборы\RESEARCH_SAVELEV_GROUP.md",
     r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Александр Заборы\RESEARCH_SAVELEV_GROUP.docx"),
    (r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Андрей ВХД Двери\brand-guide.md",
     r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Андрей ВХД Двери\brand-guide.docx"),
    (r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Даниил Ворота\company-analysis.md",
     r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Даниил Ворота\company-analysis.docx"),
    (r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Денис Двери Межк\research-tepliy-dom.md",
     r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Денис Двери Межк\research-tepliy-dom.docx"),
    (r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Михаил Окна\zaosalon_company_analysis.md",
     r"C:\Users\Stefa\Reposit\homeremont\EXPERT\Михаил Окна\zaosalon_company_analysis.docx"),
]

for md_path, docx_path in files:
    print(f"Converting: {md_path}")
    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()
    parse_markdown_to_docx(content, docx_path)

print("\nAll files converted successfully!")
