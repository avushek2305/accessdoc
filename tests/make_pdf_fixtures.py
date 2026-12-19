#!/usr/bin/env python3
"""Generate PDF fixtures for tests/pdf.test.mjs.

Writes into tests/fixtures/pdf/:
  untagged.pdf        12 pages of real text + one image, no tags, no title, no language, no outline
  scanned.pdf         page 1 real text, pages 2-3 image-only ("scanned"), untagged
  tagged-minimal.pdf  hand-built tagged PDF (pikepdf): H1, P, Figure without Alt, Figure with Alt,
                      a decorative image marked as Artifact; Title + XMP dc:title, Lang, DisplayDocTitle
  form.pdf            AcroForm with one text field that has a tooltip (TU) and one that does not
  locked.pdf          encrypted (empty user password) with copy + accessibility extraction disabled
  password.pdf        needs a password to open (AES-256)
  word-tagged.pdf     only if `soffice` exists: a python-docx .docx (headings, image with alt text,
                      title, language) exported by LibreOffice with "Tagged PDF" + bookmarks, 11+ pages

Needs: pip install --break-system-packages reportlab pikepdf pillow python-docx
Run:   python3 tests/make_pdf_fixtures.py
"""
import io
import os
import shutil
import subprocess
import sys
import tempfile

import pikepdf
from pikepdf import Array, Dictionary, Name, String
from PIL import Image, ImageDraw
from reportlab.lib.pagesizes import letter
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "fixtures", "pdf")
W, H = letter


def png_bytes(size=(400, 300), text="Chart", color=(30, 90, 160)):
    img = Image.new("RGB", size, "white")
    d = ImageDraw.Draw(img)
    d.rectangle([20, 20, size[0] - 20, size[1] - 20], outline=color, width=6)
    d.text((40, 40), text, fill=color)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def strip_info(path, keys=("Title", "Subject", "Author")):
    """reportlab always writes Title (untitled); remove it so 'no title' is real."""
    with pikepdf.open(path, allow_overwriting_input=True) as pdf:
        for k in keys:
            key = Name("/" + k)
            if key in pdf.docinfo:
                del pdf.docinfo[key]
        pdf.save(path)


def make_untagged():
    path = os.path.join(OUT, "untagged.pdf")
    c = canvas.Canvas(path, pagesize=letter)
    chart = ImageReader(io.BytesIO(png_bytes(text="Enrolment by year")))
    for i in range(1, 13):
        c.setFont("Helvetica-Bold", 18)
        c.drawString(72, H - 72, f"Section {i}")
        c.setFont("Helvetica", 11)
        for line in range(20):
            c.drawString(72, H - 110 - line * 16, f"Page {i}, line {line + 1}: course policy text for students.")
        if i == 2:
            c.drawImage(chart, 72, 120, width=300, height=200)
        c.showPage()
    c.save()
    strip_info(path)


def make_scanned():
    path = os.path.join(OUT, "scanned.pdf")
    c = canvas.Canvas(path, pagesize=letter)
    c.setFont("Helvetica", 12)
    c.drawString(72, H - 72, "Cover page with real, selectable text.")
    c.showPage()
    for n in (2, 3):
        img = Image.new("L", (850, 1100), 255)
        d = ImageDraw.Draw(img)
        for row in range(30):
            d.text((60, 60 + row * 32), f"Scanned page {n}: this text is only pixels, line {row + 1}", fill=0)
        buf = io.BytesIO()
        img.save(buf, "PNG")
        c.drawImage(ImageReader(io.BytesIO(buf.getvalue())), 0, 0, width=W, height=H)
        c.showPage()
    c.save()
    strip_info(path)


def make_tagged_minimal():
    path = os.path.join(OUT, "tagged-minimal.pdf")
    pdf = pikepdf.new()
    font = pdf.make_indirect(Dictionary(Type=Name.Font, Subtype=Name.Type1,
                                        BaseFont=Name.Helvetica, Encoding=Name.WinAnsiEncoding))
    raw = bytes([200, 40, 40] * 64)  # 8x8 red RGB square
    img = pikepdf.Stream(pdf, raw)
    img.Type = Name.XObject
    img.Subtype = Name.Image
    img.Width = 8
    img.Height = 8
    img.ColorSpace = Name.DeviceRGB
    img.BitsPerComponent = 8
    content = b"""
/H1 <</MCID 0>> BDC BT /F1 24 Tf 72 720 Td (Annual Report 2026) Tj ET EMC
/P <</MCID 1>> BDC BT /F1 12 Tf 72 690 Td (This is real body text in a tagged paragraph.) Tj ET EMC
/Figure <</MCID 2>> BDC q 100 0 0 100 72 500 cm /Im1 Do Q EMC
/Figure <</MCID 3>> BDC q 100 0 0 100 250 500 cm /Im1 Do Q EMC
/Artifact BMC q 468 0 0 4 72 60 cm /Im1 Do Q EMC
"""
    page = Dictionary(
        Type=Name.Page,
        MediaBox=Array([0, 0, 612, 792]),
        Contents=pikepdf.Stream(pdf, content),
        Resources=Dictionary(Font=Dictionary(F1=font), XObject=Dictionary(Im1=img)),
        StructParents=0,
    )
    pdf.pages.append(pikepdf.Page(page))
    pg = pdf.pages[0].obj

    root = pdf.make_indirect(Dictionary(Type=Name.StructTreeRoot))
    doc = pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name.Document, P=root))

    def elem(role, mcid, **extra):
        return pdf.make_indirect(Dictionary(Type=Name.StructElem, S=Name("/" + role), P=doc, Pg=pg, K=mcid, **extra))

    h1 = elem("H1", 0)
    p = elem("P", 1)
    fig_no_alt = elem("Figure", 2)
    fig_alt = elem("Figure", 3, Alt=String("Bar chart: enrolment grew 12% from 2024 to 2026"))
    doc.K = Array([h1, p, fig_no_alt, fig_alt])
    root.K = doc
    root.ParentTree = pdf.make_indirect(Dictionary(Nums=Array([0, Array([h1, p, fig_no_alt, fig_alt])])))
    root.ParentTreeNextKey = 1

    pdf.Root.StructTreeRoot = root
    pdf.Root.MarkInfo = Dictionary(Marked=True)
    pdf.Root.Lang = String("en-US")
    pdf.Root.ViewerPreferences = Dictionary(DisplayDocTitle=True)
    pdf.docinfo.Title = "Annual Report 2026"
    pdf.docinfo.Producer = "AccessDoc test fixture"
    with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
        meta["dc:title"] = "Annual Report 2026"
    pdf.save(path)


def make_form():
    path = os.path.join(OUT, "form.pdf")
    c = canvas.Canvas(path, pagesize=letter)
    c.setFont("Helvetica", 12)
    c.drawString(72, H - 72, "Application form")
    c.drawString(72, H - 110, "Full name:")
    c.acroForm.textfield(name="fullName", tooltip="Full name", x=160, y=H - 118, width=250, height=20)
    c.drawString(72, H - 150, "Student ID:")
    c.acroForm.textfield(name="studentId", x=160, y=H - 158, width=250, height=20)
    c.showPage()
    c.save()
    # reportlab writes the field name as TU when no tooltip is given; drop it to model a real gap.
    with pikepdf.open(path, allow_overwriting_input=True) as pdf:
        for f in pdf.Root.AcroForm.Fields:
            if str(f.get("/T", "")) == "studentId" and "/TU" in f:
                del f["/TU"]
        pdf.save(path)


def make_locked():
    path = os.path.join(OUT, "locked.pdf")
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=letter)
    c.setFont("Helvetica", 12)
    c.drawString(72, H - 72, "Locked notice with real text.")
    c.showPage()
    c.save()
    buf.seek(0)
    with pikepdf.open(buf) as pdf:
        perms = pikepdf.Permissions(accessibility=False, extract=False)
        # qpdf ignores accessibility=False for R>=4 (PDF 2.0 deprecates the bit), so use RC4-128 (R3).
        enc = pikepdf.Encryption(owner="owner-secret", user="", R=3, aes=False, metadata=False, allow=perms)
        pdf.save(path, encryption=enc)
    # Needs a password just to open (user password set): the checker must say so, not crash.
    buf.seek(0)
    with pikepdf.open(buf) as pdf:
        pdf.save(os.path.join(OUT, "password.pdf"), encryption=pikepdf.Encryption(owner="o", user="secret", R=6))


def make_word_tagged():
    soffice = shutil.which("soffice")
    if not soffice:
        print("soffice not found: skipping word-tagged.pdf")
        return
    try:
        import docx
        from docx.enum.text import WD_BREAK
        from docx.oxml.ns import qn
        from docx.shared import Inches
    except ImportError:
        print("python-docx not installed: skipping word-tagged.pdf")
        return
    d = docx.Document()
    d.core_properties.title = "Student Handbook 2026"
    rpr = d.styles["Normal"].element.get_or_add_rPr()
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = rpr.makeelement(qn("w:lang"), {})
        rpr.append(lang)
    lang.set(qn("w:val"), "en-US")
    d.add_heading("Student Handbook 2026", level=1)
    with tempfile.TemporaryDirectory() as tmp:
        png = os.path.join(tmp, "chart.png")
        with open(png, "wb") as fh:
            fh.write(png_bytes(text="Campus map"))
        for i in range(1, 12):
            d.add_heading(f"Chapter {i}", level=2)
            for j in range(3):
                d.add_paragraph(f"Chapter {i} paragraph {j + 1}. Policies, deadlines and support services for students.")
            if i == 1:
                d.add_picture(png, width=Inches(3))
                docpr = d.inline_shapes[-1]._inline.docPr
                docpr.set("descr", "Campus map showing the library, labs and student centre")
            if i < 11:
                d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        src = os.path.join(tmp, "word-tagged.docx")
        d.save(src)
        flt = ('pdf:writer_pdf_Export:{"UseTaggedPDF":{"type":"boolean","value":"true"},'
               '"ExportBookmarks":{"type":"boolean","value":"true"}}')
        subprocess.run([soffice, "--headless", "--convert-to", flt, "--outdir", tmp, src],
                       check=True, capture_output=True, timeout=180)
        shutil.copy(os.path.join(tmp, "word-tagged.pdf"), os.path.join(OUT, "word-tagged.pdf"))


def main():
    os.makedirs(OUT, exist_ok=True)
    make_untagged()
    make_scanned()
    make_tagged_minimal()
    make_form()
    make_locked()
    make_word_tagged()
    for name in sorted(os.listdir(OUT)):
        print(f"{name}: {os.path.getsize(os.path.join(OUT, name))} bytes")


if __name__ == "__main__":
    sys.exit(main())
