#!/usr/bin/env python3
"""Builds the layout test fixtures in test/fixtures/ (python-docx + lxml)."""
import os, sys, copy
import docx
from docx.shared import Pt, Inches
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "..", "test", "fixtures")
os.makedirs(OUT, exist_ok=True)
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

def el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items(): e.set(qn("w:" + k), str(v))
    return e

def ppr_insert(p, child):
    """Insert child into pPr in schema order."""
    order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]
    pPr = p._p.get_or_add_pPr()
    name = etree.QName(child).localname
    idx = order.index(name)
    for c in pPr:
        n = etree.QName(c).localname
        if n in order and order.index(n) > idx:
            c.addprevious(child); return child
    pPr.append(child); return child

def tabs(p, *stops):
    t = el("w:tabs")
    for val, pos, leader in stops:
        a = {"val": val, "pos": pos}
        if leader: a["leader"] = leader
        t.append(el("w:tab", **a))
    ppr_insert(p, t)

LOREM = ("Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. "
         "Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat. ")

# ---------------------------------------------------------------- tabs, borders, shading, RTL, drop cap
d = docx.Document()
d.add_heading("Contents", 1)
for title, page in [("Introduction", "1"), ("Definitions and interpretation", "2"), ("Confidential information", "4"), ("Term and termination", "12")]:
    p = d.add_paragraph(title + "\t" + page)
    tabs(p, ("right", 9360, "dot"))
p = d.add_paragraph("Signature:\t\tDate:\t")
tabs(p, ("left", 4320, "underscore"), ("left", 5040, None), ("right", 9360, "underscore"))
p = d.add_paragraph("Amount\t1234.56")
tabs(p, ("decimal", 6000, "hyphen"))
p = d.add_paragraph("Centered\tMIDDLE")
tabs(p, ("center", 4680, None))
d.add_paragraph("Default\tstops\tevery\thalf inch")
d.add_heading("Borders and shading", 1)
for i, txt in enumerate(["Boxed group first paragraph.", "Boxed group second paragraph.", "Boxed group third paragraph."]):
    p = d.add_paragraph(txt)
    b = el("w:pBdr")
    for side in ["top", "left", "bottom", "right", "between"]:
        b.append(el("w:" + side, val="single", sz=8, space=4, color="1F4E79"))
    ppr_insert(p, b)
    ppr_insert(p, el("w:shd", val="clear", color="auto", fill="DDEEFF"))
p = d.add_paragraph("A heading style rule with a thick bottom border")
b = el("w:pBdr"); b.append(el("w:bottom", val="thick", sz=12, space=1, color="C00000")); ppr_insert(p, b)
p = d.add_paragraph("Shaded only paragraph with a yellow background.")
ppr_insert(p, el("w:shd", val="clear", color="auto", fill="FFF2CC"))
d.add_heading("Right to left", 1)
p = d.add_paragraph()
ppr_insert(p, el("w:bidi"))
r = p.add_run("هذا نص عربي من اليمين إلى اليسار")
rpr = r._r.get_or_add_rPr(); rpr.append(el("w:rtl"))
p = d.add_paragraph()
ppr_insert(p, el("w:bidi"))
r = p.add_run("עברית מימין לשמאל")
r._r.get_or_add_rPr().append(el("w:rtl"))
d.add_heading("Drop cap", 1)
p = d.add_paragraph()
ppr_insert(p, el("w:framePr", dropCap="drop", lines=3, wrap="around", vAnchor="text", hAnchor="text"))
r = p.add_run("O"); r.font.size = Pt(33)
d.add_paragraph("nce upon a time " + LOREM * 2)
d.add_heading("Fonts", 1)
p = d.add_paragraph(); r = p.add_run("宋体 SimSun 中文"); r._r.get_or_add_rPr().append(el("w:rFonts", ascii="SimSun", hAnsi="SimSun", eastAsia="宋体"))
p = d.add_paragraph(); r = p.add_run("微软雅黑 YaHei 中文"); r._r.get_or_add_rPr().append(el("w:rFonts", ascii="Microsoft YaHei", hAnsi="Microsoft YaHei", eastAsia="微软雅黑"))
p = d.add_paragraph(); r = p.add_run("Cambria and Courier New"); r.font.name = "Cambria"
d.save(os.path.join(OUT, "layout_fidelity.docx"))

# ---------------------------------------------------------------- sections, breaks, headers, footers, watermark
d = docx.Document()
s0 = d.sections[0]
s0.page_width, s0.page_height = Inches(8.5), Inches(11)
s0.different_first_page_header_footer = True
d.settings.odd_and_even_pages_header_footer = True
s0.first_page_header.paragraphs[0].text = "FIRST PAGE HEADER"
s0.header.paragraphs[0].text = "ODD HEADER"
s0.even_page_header.paragraphs[0].text = "EVEN HEADER"
def page_footer(footer, label):
    p = footer.paragraphs[0]
    p.add_run(label + " Page ")
    for instr in ["PAGE", None, "NUMPAGES"]:
        if instr is None:
            p.add_run(" of "); continue
        r = p.add_run(); r._r.append(el("w:fldChar", fldCharType="begin"))
        r = p.add_run(); it = OxmlElement("w:instrText"); it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); it.text = f" {instr} "; r._r.append(it)
        r = p.add_run(); r._r.append(el("w:fldChar", fldCharType="separate"))
        p.add_run("1")
        r = p.add_run(); r._r.append(el("w:fldChar", fldCharType="end"))
page_footer(s0.footer, "ODD")
page_footer(s0.even_page_footer, "EVEN")
page_footer(s0.first_page_footer, "FIRST")
# text watermark (WordArt) in the default header, as Word writes it
VML = ('<w:r xmlns:w="%s" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:pict>'
       '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" path="m@7,l@8,m@5,21600l@6,21600e"><v:path textpathok="t" o:connecttype="custom"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
       '<v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s1025" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:412.4pt;height:247.45pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="silver" stroked="f">'
       '<v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r>') % W
s0.header.paragraphs[0]._p.append(etree.fromstring(VML))
d.add_heading("Section one", 1)
for i in range(3): d.add_paragraph(LOREM * 3)
p = d.add_paragraph("Before the break run. ")
r = p.add_run(); r._r.append(el("w:br", type="page"))
p.add_run("AFTER_PAGE_BREAK_RUN continues on a new page.")
p = d.add_paragraph("PAGE_BREAK_BEFORE paragraph starts a page.")
ppr_insert(p, el("w:pageBreakBefore"))
d.add_paragraph("LONG_PARAGRAPH " + LOREM * 30)
d.add_heading("Keep with next heading", 2)
for i in range(4): d.add_paragraph("Widow and orphan text. " + LOREM * 2)
# section 2: landscape, two columns
s1 = d.add_section(WD_SECTION.NEW_PAGE)
s1.orientation = WD_ORIENT.LANDSCAPE
s1.page_width, s1.page_height = Inches(11), Inches(8.5)
cols = s1._sectPr.find(qn("w:cols"))
if cols is None:
    cols = el("w:cols"); s1._sectPr.append(cols)
cols.set(qn("w:num"), "2"); cols.set(qn("w:space"), "720")
d.add_paragraph("LANDSCAPE_SECTION two columns. " + LOREM * 6)
d.add_paragraph("Second paragraph in the two column section. " + LOREM * 4)
# section 3: A4 portrait, vertically centered
s2 = d.add_section(WD_SECTION.NEW_PAGE)
s2.orientation = WD_ORIENT.PORTRAIT
s2.page_width, s2.page_height = Inches(8.27), Inches(11.69)
s2._sectPr.find(qn("w:cols")).attrib.pop(qn("w:num"), None)
va = el("w:vAlign", val="center")
# vAlign goes after cols in schema order
s2._sectPr.find(qn("w:cols")).addnext(va)
d.add_paragraph("CENTERED_A4_SECTION title page text.")
d.save(os.path.join(OUT, "layout_sections.docx"))
print("fixtures written to", os.path.abspath(OUT))
