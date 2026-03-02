import json
import base64
import io
from docx import Document
from docx.shared import Pt, RGBColor, Emu, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def set_cell_border(cell, border_color="000000"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    
    for border_name in ['top', 'left', 'bottom', 'right']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4') 
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), border_color)
        tcBorders.append(border)

    tcPr.append(tcBorders)

def set_cell_background(cell, color):
    if not color: return
    if color.lower() == "none" or color.lower() == "auto": return
        
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color)
    tcPr.append(shd)

def apply_paragraph_data(paragraph, p_data):
    if not p_data: return

    # Paragraph Style (Heading 1, Normal, List Bullet, etc.)
    style_name = p_data.get("style")
    if style_name:
        try:
            paragraph.style = style_name
        except KeyError:
            pass  # Style doesn't exist in target document, keep default

    # Alignment
    if "alignment" in p_data:
        align_str = str(p_data["alignment"]).upper()
        if "CENTER" in align_str:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif "RIGHT" in align_str:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif "JUSTIFY" in align_str:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            
    # Spacing
    paragraph.paragraph_format.space_before = Pt(p_data.get("space_before") or 0)
    paragraph.paragraph_format.space_after = Pt(p_data.get("space_after") or 0)
    
    if p_data.get("line_spacing"):
        paragraph.paragraph_format.line_spacing = p_data["line_spacing"]

    # Indentation
    if p_data.get("left_indent"):
        paragraph.paragraph_format.left_indent = Pt(p_data["left_indent"])
    if p_data.get("right_indent"):
        paragraph.paragraph_format.right_indent = Pt(p_data["right_indent"])
    if p_data.get("first_line_indent"):
        paragraph.paragraph_format.first_line_indent = Pt(p_data["first_line_indent"])

    # Page Break Before
    if p_data.get("page_break_before"):
        paragraph.paragraph_format.page_break_before = True

    # List Numbering (bullets/numbered lists)
    num_id = p_data.get("num_id")
    ilvl = p_data.get("ilvl")
    if num_id is not None:
        pPr = paragraph._element.get_or_add_pPr()
        numPr = OxmlElement('w:numPr')
        ilvl_elem = OxmlElement('w:ilvl')
        ilvl_elem.set(qn('w:val'), str(ilvl if ilvl is not None else 0))
        numId_elem = OxmlElement('w:numId')
        numId_elem.set(qn('w:val'), str(num_id))
        numPr.append(ilvl_elem)
        numPr.append(numId_elem)
        pPr.append(numPr)

    # Runs
    if "runs" in p_data:
        for r_data in p_data["runs"]:
            text = r_data.get("text", "")
            if text is None: text = ""
            
            run = paragraph.add_run(text)
            
            if r_data.get("bold"): run.bold = True
            if r_data.get("italic"): run.italic = True
            if r_data.get("underline"): run.underline = True
            
            # Page Break
            if r_data.get("page_break"):
                run.add_break(WD_BREAK.PAGE)
            
            # Color
            color_str = r_data.get("color")
            if color_str and color_str.lower() != "none":
                try:
                    run.font.color.rgb = RGBColor.from_string(str(color_str))
                except ValueError:
                    pass

            # Size
            if r_data.get("font_size"):
                try:
                    run.font.size = Pt(float(r_data["font_size"]))
                except (ValueError, TypeError):
                    pass
                    
            # Font Name
            if r_data.get("font_name"):
                run.font.name = r_data["font_name"]

            # Image
            if "image" in r_data and r_data["image"]:
                img_info = r_data["image"]
                if "base64" in img_info:
                    try:
                        img_bytes = base64.b64decode(img_info["base64"])
                        image_stream = io.BytesIO(img_bytes)
                        
                        width = None
                        height = None
                        if img_info.get("width_emu"):
                            width = Emu(img_info["width_emu"])
                        if img_info.get("height_emu"):
                            height = Emu(img_info["height_emu"])
                            
                        run.add_picture(image_stream, width=width, height=height)
                    except Exception as e:
                        print(f"Error adding image: {e}")

def build_table(container, table_info):
    rows_data = table_info.get("data")
    if not rows_data: return
    rows_count = len(rows_data)
    
    col_widths = table_info.get("col_widths", [])
    row_heights = table_info.get("row_heights", [])
    
    # Calculate max columns from data if grid widths missing, else use grid len
    cols_count = len(col_widths) if col_widths else 0
    if cols_count == 0:
        if rows_count > 0:
            for row in rows_data:
                current_row_cols = 0
                for cell in row:
                    current_row_cols += cell.get("grid_span", 1)
                if current_row_cols > cols_count:
                    cols_count = current_row_cols
                
    if cols_count == 0: return

    table = container.add_table(rows=rows_count, cols=cols_count)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    # Apply column widths (values are in EMU from tblGrid)
    if col_widths:
        for i, width_emu in enumerate(col_widths):
            if i < cols_count and width_emu:
                for row in table.rows:
                    row.cells[i].width = Emu(width_emu)
    
    # Apply row heights (values are in twips)
    for r_idx, row in enumerate(table.rows):
        if r_idx < len(row_heights) and row_heights[r_idx]:
            row.height = Twips(row_heights[r_idx])
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    


    # Track vertical merges: active_merges[col_index] = cell (the restart cell)
    active_merges = {}

    for r_idx, row_data in enumerate(rows_data):
        row = table.rows[r_idx]
        current_col = 0
        
        for cell_info in row_data:
            if current_col >= cols_count: break
                
            cell = row.cells[current_col]
            
            # Handle Horizontal Merging (Grid Span)
            grid_span = cell_info.get("grid_span", 1)
            if grid_span > 1:
                end_col = current_col + grid_span - 1
                if end_col < cols_count:
                    cell.merge(row.cells[end_col])
            
            # Handle Vertical Merging
            v_merge = cell_info.get("v_merge")
            if v_merge == "restart":
                active_merges[current_col] = cell
            elif v_merge == "continue":
                if current_col in active_merges:
                    # Merge with the previous restart cell
                    # Note: merge() order matters. Merging A to B makes A span to B.
                    # We want the restart cell to span down to current cell.
                    restart_cell = active_merges[current_col]
                    restart_cell.merge(cell)
            else:
                # If not merging or end of merge, clear active merge for this column
                # Actually, no 'vMerge' tag means no merge.
                # If we had an active merge, this cell breaks it.
                if current_col in active_merges:
                    del active_merges[current_col]



            # Background & Content (Skip content for continue cells if needed, 
            # though empty list in JSON handles it)
            if isinstance(cell_info, dict):
                bg = cell_info.get("background_color")
                if bg:
                    set_cell_background(cell, bg)
                
                elements = cell_info.get("elements", [])
                
                # Only populate content if not a 'continue' cell (unless we want to potentially append?)
                # Usually continue cells extract empty list anyway.
                if v_merge != "continue":
                    for i, elem in enumerate(elements):
                        if i == 0 and elem["type"] == "paragraph":
                            if len(cell.paragraphs) > 0:
                                p = cell.paragraphs[0]
                                p.text = "" 
                            else:
                                p = cell.add_paragraph()
                            apply_paragraph_data(p, elem["data"])
                        else:
                            if elem["type"] == "paragraph":
                                p = cell.add_paragraph()
                                apply_paragraph_data(p, elem["data"])
                            elif elem["type"] == "table":
                                build_table(cell, elem) # Recursive
            elif isinstance(cell_info, str):
                if v_merge != "continue":
                    cell.text = cell_info
            
            current_col += grid_span

def build_container_elements(container, elements_list):
    for elem in elements_list:
        if elem["type"] == "paragraph":
            p = container.add_paragraph()
            apply_paragraph_data(p, elem["data"])
        elif elem["type"] == "table":
            build_table(container, elem)

def create_word_from_json(json_file, output_file="output.docx"):
    with open(json_file, "r") as f:
        data = json.load(f)

    doc = Document()
    
    # Sections (Header/Footer)
    sections_data = data.get("sections", [])
    for i, section_data in enumerate(sections_data):
        if i == 0:
            section = doc.sections[0]
        else:
            section = doc.add_section()
            
        # Margins/Size/Layout
        if section_data.get("left_margin"): section.left_margin = Pt(section_data["left_margin"])
        if section_data.get("right_margin"): section.right_margin = Pt(section_data["right_margin"])
        if section_data.get("top_margin"): section.top_margin = Pt(section_data["top_margin"])
        if section_data.get("bottom_margin"): section.bottom_margin = Pt(section_data["bottom_margin"])
        if section_data.get("page_width"): section.page_width = Pt(section_data["page_width"])
        if section_data.get("page_height"): section.page_height = Pt(section_data["page_height"])
        if section_data.get("header_distance"): section.header_distance = Pt(section_data["header_distance"])
        if section_data.get("footer_distance"): section.footer_distance = Pt(section_data["footer_distance"])
        if section_data.get("gutter"): section.gutter = Pt(section_data["gutter"])

        # Header
        if section_data.get("header"):
            header = section.header
            header.is_linked_to_previous = False
            elements = section_data["header"]
            for k, elem in enumerate(elements):
                if k == 0 and elem["type"] == "paragraph":
                    if len(header.paragraphs) > 0:
                        p = header.paragraphs[0]
                        p.text = ""
                    else:
                        p = header.add_paragraph()
                    apply_paragraph_data(p, elem["data"])
                else:
                    if elem["type"] == "paragraph":
                        p = header.add_paragraph()
                        apply_paragraph_data(p, elem["data"])
                    elif elem["type"] == "table":
                        build_table(header, elem)

        # Footer
        if section_data.get("footer"):
            footer = section.footer
            footer.is_linked_to_previous = False
            elements = section_data["footer"]
            for k, elem in enumerate(elements):
                if k == 0 and elem["type"] == "paragraph":
                    if len(footer.paragraphs) > 0:
                        p = footer.paragraphs[0]
                        p.text = ""
                    else:
                        p = footer.add_paragraph()
                    apply_paragraph_data(p, elem["data"])
                else:
                    if elem["type"] == "paragraph":
                        p = footer.add_paragraph()
                        apply_paragraph_data(p, elem["data"])
                    elif elem["type"] == "table":
                        build_table(footer, elem)

    # Body - remove default empty paragraph that Document() creates
    body_data = data.get("body", [])
    if doc.paragraphs:
        p = doc.paragraphs[0]._element
        p.getparent().remove(p)
    build_container_elements(doc, body_data)

    doc.save(output_file)
    print(f"Document saved as {output_file}")

if __name__ == "__main__":
    create_word_from_json("../extractor/extracted.json", "student_report.docx")
