import json
import sys
import os
from docx import Document

def mm_to_inches(mm):
    return mm / 25.4

def check_docx(filepath, config):
    report = []
    doc = Document(filepath)

    # === 1. Check page settings ===
    section = doc.sections[0]
    margins_mm = [
        section.top_margin.mm,
        section.bottom_margin.mm,
        section.left_margin.mm,
        section.right_margin.mm,
    ]
    if not all(abs(m - config["margin_mm"]) < 0.5 for m in margins_mm):
        report.append(f"❌ Margins not set to {config['margin_mm']} mm. Found: {margins_mm}")
    else:
        report.append("✅ Margins OK")

    # === 2. Check columns ===
    if len(doc.sections) > 1:
        report.append("❌ Multiple sections detected (may indicate multiple columns or breaks)")
    else:
        sect = section._sectPr.xpath(".//w:cols")
        if sect:
            num_cols = int(sect[0].get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}num", "1"))
            if num_cols != 1:
                report.append(f"❌ Found {num_cols} columns. Should be 1.")
            else:
                report.append("✅ Single column OK")

    # === 3. Check paragraphs ===
    for i, p in enumerate(doc.paragraphs, start=1):
        style_name = p.style.name
        if style_name.lower() != config["required_style"].lower():
            report.append(f"[Paragraph {i}] ❌ Style '{style_name}', expected '{config['required_style']}'.")

        # check font
        for run in p.runs:
            font = run.font
            if font.name and font.name.lower() != config["font_name"].lower():
                report.append(f"[Paragraph {i}] ❌ Font '{font.name}' instead of '{config['font_name']}'.")
            if font.size and abs(font.size.pt - config["font_size"]) > 0.5:
                report.append(f"[Paragraph {i}] ❌ Font size {font.size.pt} pt instead of {config['font_size']} pt.")

        # check indent
        if p.paragraph_format.left_indent:
            indent_mm = p.paragraph_format.left_indent.mm
            if abs(indent_mm - config["paragraph_indent_mm"]) > 0.5:
                report.append(f"[Paragraph {i}] ❌ Indent {indent_mm:.2f} mm instead of {config['paragraph_indent_mm']} mm.")

        # check line spacing
        if p.paragraph_format.line_spacing and abs(p.paragraph_format.line_spacing - config["line_spacing"]) > 0.1:
            report.append(f"[Paragraph {i}] ❌ Line spacing {p.paragraph_format.line_spacing} instead of {config['line_spacing']}.")

        # check for autonumbering
        if p._element.xpath(".//w:numPr"):
            report.append(f"[Paragraph {i}] ❌ Autonumbered list detected.")

        # check for page/section breaks
        if any("pageBreakBefore" in r._element.xml or "sectPr" in r._element.xml for r in p.runs):
            report.append(f"[Paragraph {i}] ❌ Page or section break detected.")

    # === 4. Page numbers (not directly detectable)
    # report.append("⚠️ Page numbers cannot be fully verified via python-docx; check manually if needed.")

    return report


def main():
    if len(sys.argv) < 3:
        print("Usage: python docx_validator.py <config.json> <document.docx>")
        sys.exit(1)

    config_path = sys.argv[1]
    docx_path = sys.argv[2]

    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)

    report = check_docx(docx_path, config)

    # Print report
    print("\nValidation Report:")
    print("\n".join(report))

    # Save report
    result_path = os.path.splitext(docx_path)[0] + "_result.txt"
    with open(result_path, "w", encoding="utf-8") as f:
        f.write("\n".join(report))

    print(f"\n✅ Report saved to: {result_path}")


if __name__ == "__main__":
    main()