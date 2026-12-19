"""Builds the .docx test fixtures with python-docx.

  messy.docx   - one or more of every problem the engine checks for
  clean.docx   - an accessible document (should score >= 95)
  nocore.docx  - clean.docx with docProps/core.xml removed (and unregistered)
  skips.docx   - real headings that skip a level, localised style ids, language only
                 on the Normal style

Run: python3 tests/make_fixtures.py
"""
import io
import re
import zipfile
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image

OUT = Path(__file__).resolve().parent / "fixtures"

LOREM = (
    "Students will learn how living things are organised, how cells divide and how energy "
    "moves through an ecosystem. Each lesson builds on the last, so regular attendance and "
    "careful note taking matter. Homework is set every week and marked within five school days."
)


def png(color, size=(48, 32)):
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, "PNG")
    buf.seek(0)
    return buf


def bold_line(doc, text, size=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    if size:
        r.font.size = Pt(size)
    return p


def add_link(paragraph, url, *texts):
    """External hyperlink; several texts become several runs inside it."""
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), r_id)
    for t in texts:
        run = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "0563C1")
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rpr.append(color)
        rpr.append(u)
        run.append(rpr)
        wt = OxmlElement("w:t")
        wt.text = t
        wt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        run.append(wt)
        link.append(run)
    paragraph._p.append(link)


def set_header_row(table):
    tr_pr = table.rows[0]._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))


def strip_languages(doc):
    for lang in list(doc.styles.element.iter(qn("w:lang"))):
        lang.getparent().remove(lang)


def remove_styles(doc, names):
    root = doc.styles.element
    for s in list(root.findall(qn("w:style"))):
        name = s.find(qn("w:name"))
        if name is not None and name.get(qn("w:val")).lower() in names:
            root.remove(s)


def make_anchored(inline_run):
    """Turn the inline picture in a run into a floating (anchored) one."""
    inline = inline_run._r.find(".//" + qn("wp:inline"))
    ext = inline.find(qn("wp:extent"))
    docpr = inline.find(qn("wp:docPr"))
    graphic = inline.find(qn("a:graphic"))
    anchor = parse_xml(
        '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" '
        'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        "</wp:anchor>"
    )
    anchor.append(ext)
    anchor.append(parse_xml('<wp:effectExtent xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" l="0" t="0" r="0" b="0"/>'))
    anchor.append(parse_xml('<wp:wrapSquare xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" wrapText="bothSides"/>'))
    anchor.append(docpr)
    anchor.append(parse_xml('<wp:cNvGraphicFramePr xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/>'))
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


TEXT_BOX = """
<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
 <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
   xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
   xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
   xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
  <mc:Choice Requires="wps">
   <w:drawing>
    <wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251660288"
       behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
     <wp:simplePos x="0" y="0"/>
     <wp:positionH relativeFrom="column"><wp:posOffset>3200400</wp:posOffset></wp:positionH>
     <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
     <wp:extent cx="1828800" cy="457200"/>
     <wp:effectExtent l="0" t="0" r="0" b="0"/>
     <wp:wrapSquare wrapText="bothSides"/>
     <wp:docPr id="50" name="Text Box 50"/>
     <wp:cNvGraphicFramePr/>
     <a:graphic>
      <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
       <wps:wsp>
        <wps:cNvSpPr txBox="1"/>
        <wps:spPr>
         <a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm>
         <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </wps:spPr>
        <wps:txbx><w:txbxContent><w:p><w:r><w:t>Remember: homework is due on Friday</w:t></w:r></w:p></w:txbxContent></wps:txbx>
        <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>
       </wps:wsp>
      </a:graphicData>
     </a:graphic>
    </wp:anchor>
   </w:drawing>
  </mc:Choice>
  <mc:Fallback>
   <w:pict>
    <v:shape id="Text Box 50" o:spid="_x0000_s1026" type="#_x0000_t202"
       style="position:absolute;margin-left:252pt;margin-top:0;width:144pt;height:36pt;z-index:251660288">
     <v:textbox><w:txbxContent><w:p><w:r><w:t>Remember: homework is due on Friday</w:t></w:r></w:p></w:txbxContent></v:textbox>
    </v:shape>
   </w:pict>
  </mc:Fallback>
 </mc:AlternateContent>
</w:r>
"""


def messy():
    doc = Document()
    strip_languages(doc)
    remove_styles(doc, {"title"} | {f"heading {i}" for i in range(1, 10)})
    doc.core_properties.title = ""

    bold_line(doc, "Year 9 Science Handbook", 20)
    doc.add_paragraph("This handbook explains what students will study this year and how they will be assessed.")
    bold_line(doc, "Course objectives", 14)
    for _ in range(3):
        doc.add_paragraph(LOREM)

    # picture 1: inline, no alt text
    doc.add_paragraph().add_run().add_picture(png("red"), width=Inches(1))
    doc.add_paragraph("Figure 1 shows the structure of a plant cell.")

    bold_line(doc, "Assessment", 14)
    doc.add_paragraph(LOREM)
    # light grey text
    p = doc.add_paragraph()
    r = p.add_run("Late work loses ten percent of the available marks per day.")
    r.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)
    # three blank paragraphs
    for _ in range(3):
        doc.add_paragraph("")

    bold_line(doc, "Equipment")
    doc.add_paragraph("• Bring a scientific calculator to every lesson")
    doc.add_paragraph("• Bring a pen, a pencil and a ruler")
    doc.add_paragraph("• Keep your exercise book covered")
    doc.add_paragraph(LOREM)

    # table without a header row
    t = doc.add_table(rows=3, cols=3)
    t.style = "Table Grid"
    for i, row in enumerate([["Week", "Topic", "Test"], ["1", "Cells", "No"], ["2", "Energy", "Yes"]]):
        for j, v in enumerate(row):
            t.cell(i, j).text = v
    doc.add_paragraph(LOREM)

    # table with merged cells (it has a header row, so only the merge is a problem)
    t2 = doc.add_table(rows=3, cols=3)
    t2.style = "Table Grid"
    for i, row in enumerate([["Term", "Unit", "Hours"], ["Autumn", "Biology", "30"], ["Spring", "Chemistry", "30"]]):
        for j, v in enumerate(row):
            t2.cell(i, j).text = v
    t2.cell(1, 1).merge(t2.cell(1, 2))
    set_header_row(t2)

    # links: "click here" split over two runs, and a bare URL
    p = doc.add_paragraph("To see the exam timetable, ")
    add_link(p, "https://www.example.org/exams/exam-timetable-2025.pdf", "click", " here")
    p.add_run(".")
    p = doc.add_paragraph("Revision videos: ")
    add_link(p, "https://www.bbc.co.uk/bitesize/subjects/biology", "https://www.bbc.co.uk/bitesize/subjects/biology")

    # picture 2: floating, no alt text
    run = doc.add_paragraph().add_run()
    run.add_picture(png("blue"), width=Inches(1))
    make_anchored(run)

    # text box (DrawingML with a VML fallback)
    p = doc.add_paragraph("Key dates are shown in the box.")
    p._p.append(parse_xml(TEXT_BOX))

    # small print
    p = doc.add_paragraph()
    r = p.add_run("Printed copies are available from the school office on request.")
    r.font.size = Pt(8)
    doc.add_paragraph(LOREM)
    return doc


def clean_doc():
    doc = Document()
    # Word 2010 heading blue (4F81BD) at 13 pt fails contrast; use Word 2013's darker blue.
    for name in ("Heading 1", "Heading 2"):
        doc.styles[name].font.color.rgb = RGBColor(0x2F, 0x54, 0x96)
    doc.core_properties.title = "Year 9 Science Handbook"
    doc.add_paragraph("Year 9 Science Handbook", style="Title")
    doc.add_heading("Course objectives", level=1)
    for _ in range(3):
        doc.add_paragraph(LOREM)
    doc.add_paragraph().add_run().add_picture(png("green"), width=Inches(1))
    inline = doc.paragraphs[-1]._p.find(".//" + qn("wp:docPr"))
    inline.set("descr", "Diagram of a plant cell with the nucleus, cell wall and chloroplasts labelled")
    doc.add_heading("Assessment", level=2)
    doc.add_paragraph(LOREM)
    t = doc.add_table(rows=3, cols=2)
    t.style = "Table Grid"
    for i, row in enumerate([["Week", "Topic"], ["1", "Cells"], ["2", "Energy"]]):
        for j, v in enumerate(row):
            t.cell(i, j).text = v
    set_header_row(t)
    p = doc.add_paragraph("Find the dates in the ")
    add_link(p, "https://www.example.org/exams", "exam timetable")
    p.add_run(".")
    doc.add_heading("Equipment", level=1)
    doc.add_paragraph(LOREM)
    return doc


def skips_doc():
    doc = Document()
    doc.core_properties.title = "Heading order test"
    doc.add_heading("Introduction", level=1)
    doc.add_paragraph(LOREM)
    doc.add_heading("Details jump straight to level three", level=3)
    doc.add_paragraph(LOREM)
    doc.add_heading("Back to level two", level=2)
    doc.add_paragraph(LOREM)
    # Language only on the Normal style (not in docDefaults).
    strip_languages(doc)
    normal = doc.styles["Normal"].element
    rpr = normal.get_or_add_rPr()
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "en-GB")
    rpr.append(lang)
    return doc


def localise_heading_ids(data: bytes) -> bytes:
    """Rename Heading1..3 style ids the way a German Word does (names stay 'heading N')."""
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            content = src.read(item.filename)
            if item.filename in ("word/document.xml", "word/styles.xml"):
                text = content.decode("utf-8")
                text = re.sub(r'w:(styleId|val)="Heading([1-3])"', r'w:\1="berschrift\2"', text)
                content = text.encode("utf-8")
            dst.writestr(item, content)
    return out.getvalue()


def strip_core(data: bytes) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            if item.filename == "docProps/core.xml":
                continue
            content = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                content = re.sub(rb'<Override[^>]*PartName="/docProps/core.xml"[^>]*/>', b"", content)
            if item.filename == "_rels/.rels":
                content = re.sub(rb'<Relationship[^>]*Target="docProps/core.xml"[^>]*/>', b"", content)
            dst.writestr(item, content)
    return out.getvalue()


def save(doc, name):
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "messy.docx").write_bytes(save(messy(), "messy"))
    clean_bytes = save(clean_doc(), "clean")
    (OUT / "clean.docx").write_bytes(clean_bytes)
    (OUT / "nocore.docx").write_bytes(strip_core(clean_bytes))
    (OUT / "skips.docx").write_bytes(localise_heading_ids(save(skips_doc(), "skips")))
    print("fixtures written to", OUT)


if __name__ == "__main__":
    main()
