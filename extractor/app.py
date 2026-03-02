import json
import base64
import re
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn

def get_image_from_run(run, part):
    """
    Extracts image from run using the specific part (document or header/footer part).
    """
    try:
        xml = run._element.xml
    except Exception:
        return None
        
    if 'w:drawing' not in xml and 'w:pict' not in xml:
        return None

    match = re.search(r'(embed|id)="rId(\d+)"', xml)
    if match:
        rid = f"rId{match.group(2)}"
        if rid in part.rels:
            rel = part.rels[rid]
            if "image" in rel.reltype or (rel.target_ref and "image" in rel.target_ref):
                try:
                    image_blob = rel.target_part.blob
                    encoded = base64.b64encode(image_blob).decode("utf-8")
                    filename = rel.target_ref.split("/")[-1]
                    
                    width_emu = None
                    height_emu = None
                    size_match = re.search(r'cx="(\d+)"\s+cy="(\d+)"', xml)
                    if size_match:
                        width_emu = int(size_match.group(1))
                        height_emu = int(size_match.group(2))
                    
                    is_floating = 'wp:anchor' in xml
                    
                    return {
                        "base64": encoded,
                        "filename": filename,
                        "width_emu": width_emu,
                        "height_emu": height_emu,
                        "floating": is_floating
                    }
                except Exception as e:
                    print(f"Error extracting image {rid}: {e}")
    return None

def has_page_break(run):
    """
    Checks if the run contains a hard page break.
    """
    try:
        xml = run._element.xml
        return 'w:br' in xml and 'w:type="page"' in xml
    except Exception:
        return False

def extract_run_style(run, part):
    style_data = {
        "text": run.text,
        "bold": run.bold,
        "italic": run.italic,
        "underline": run.underline,
        "font_size": run.font.size.pt if run.font.size else None,
        "font_name": run.font.name,
        "color": str(run.font.color.rgb) if run.font.color and run.font.color.rgb else None,
        "page_break": has_page_break(run)
    }
    img = get_image_from_run(run, part)
    if img:
        style_data["image"] = img
    return style_data

def extract_paragraph_data(para, part):
    # Extract list numbering properties (bullets/numbered lists)
    num_id = None
    ilvl = None
    pPr = para._element.find(qn('w:pPr'))
    if pPr is not None:
        numPr = pPr.find(qn('w:numPr'))
        if numPr is not None:
            ilvl_elem = numPr.find(qn('w:ilvl'))
            numId_elem = numPr.find(qn('w:numId'))
            if ilvl_elem is not None:
                ilvl = int(ilvl_elem.get(qn('w:val')))
            if numId_elem is not None:
                num_id = int(numId_elem.get(qn('w:val')))

    return {
        "style": para.style.name if para.style else None,
        "alignment": str(para.alignment),
        "line_spacing": para.paragraph_format.line_spacing,
        "space_before": para.paragraph_format.space_before.pt if para.paragraph_format.space_before else None,
        "space_after": para.paragraph_format.space_after.pt if para.paragraph_format.space_after else None,
        "left_indent": para.paragraph_format.left_indent.pt if para.paragraph_format.left_indent else None,
        "right_indent": para.paragraph_format.right_indent.pt if para.paragraph_format.right_indent else None,
        "first_line_indent": para.paragraph_format.first_line_indent.pt if para.paragraph_format.first_line_indent else None,
        "page_break_before": para.paragraph_format.page_break_before,
        "num_id": num_id,
        "ilvl": ilvl,
        "runs": [extract_run_style(run, part) for run in para.runs]
    }

def get_cell_background(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is not None:
        return shd.get(qn('w:fill'))
    return None

def get_grid_span(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    if tcPr is not None:
        gs = tcPr.find(qn('w:gridSpan'))
        if gs is not None:
            return int(gs.get(qn('w:val')))
    return 1

def extract_table_dimensions(table):
    # Extract Column Widths (Twips)
    col_widths = []
    if table._tbl.tblGrid is not None:
        for gridCol in table._tbl.tblGrid.gridCol_lst:
            if gridCol.w is not None:
                col_widths.append(int(gridCol.w))
    
    # Extract Row Heights (Twips)
    row_heights = []
    for row in table.rows:
        h = None
        trPr = row._tr.get_or_add_trPr()
        trHeight = trPr.find(qn('w:trHeight'))
        if trHeight is not None:
            val = trHeight.get(qn('w:val'))
            if val: h = int(val)
        row_heights.append(h)
    
    return col_widths, row_heights

def extract_elements(container, part):
    elements = []
    
    element_node = getattr(container, '_element', None)
    if element_node is None:
        element_node = getattr(container, 'element', None)
    if element_node is None:
        return []

    if element_node.tag.endswith('document'):
        element_node = element_node.body
        
    line_number = 1
    for child in element_node.iterchildren():
        if child.tag.endswith('p'):
            p = Paragraph(child, container)
            elements.append({
                "line_number": line_number,
                "type": "paragraph",
                "data": extract_paragraph_data(p, part)
            })
            line_number += 1
        elif child.tag.endswith('tbl'):
            t = Table(child, container)
            col_widths, row_heights = extract_table_dimensions(t)
            elements.append({
                "line_number": line_number,
                "type": "table",
                "col_widths": col_widths,
                "row_heights": row_heights,
                "data": extract_table_data(t, part)
            })
            line_number += 1
    return elements

def get_v_merge(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    if tcPr is not None:
        vm = tcPr.find(qn('w:vMerge'))
        if vm is not None:
            return vm.get(qn('w:val')) or "continue"
    return None

def extract_table_data(table, part):
    rows_data = []
    for row in table.rows:
        row_cells = []
        processed_tcs = set()
        
        for cell in row.cells:
            if cell._tc in processed_tcs:
                continue
            processed_tcs.add(cell._tc)
            
            v_merge = get_v_merge(cell)
            
            # Skip content for continue cells to avoid duplication
            elements = []
            if v_merge != "continue":
                elements = extract_elements(cell, part)

            cell_data = {
                "background_color": get_cell_background(cell),
                "grid_span": get_grid_span(cell),
                "v_merge": v_merge,
                "elements": elements
            }
            row_cells.append(cell_data)
        rows_data.append(row_cells)
    return rows_data

def extract_sections(doc):
    sections_data = []
    for section in doc.sections:
        data = {
            "page_width": section.page_width.pt if section.page_width else None,
            "page_height": section.page_height.pt if section.page_height else None,
            "left_margin": section.left_margin.pt if section.left_margin else None,
            "right_margin": section.right_margin.pt if section.right_margin else None,
            "top_margin": section.top_margin.pt if section.top_margin else None,
            "bottom_margin": section.bottom_margin.pt if section.bottom_margin else None,
            "header_distance": section.header_distance.pt if section.header_distance else None,
            "footer_distance": section.footer_distance.pt if section.footer_distance else None,
            "gutter": section.gutter.pt if section.gutter else None,
            "header": [],
            "footer": []
        }
        
        if section.header and not section.header.is_linked_to_previous:
            try:
                data["header"] = extract_elements(section.header, section.header.part)
            except Exception as e:
                print(f"Error extraction header: {e}")

        if section.footer and not section.footer.is_linked_to_previous:
            try:
                data["footer"] = extract_elements(section.footer, section.footer.part)
            except Exception as e:
                print(f"Error extraction footer: {e}")
                
        sections_data.append(data)
    return sections_data

def docx_to_json(input_file, output_json="output.json"):
    doc = Document(input_file)
    
    data = {
        "sections": extract_sections(doc),
        "body": extract_elements(doc, doc.part)
    }
    
    with open(output_json, "w") as f:
        json.dump(data, f, indent=4)
    print(f"Extracted JSON saved to {output_json}")

if __name__ == "__main__":
    docx_to_json("input.docx", "extracted.json")
