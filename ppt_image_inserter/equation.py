"""Typeset equations in slide text (FF 2026-12-05: "also: it should use actual equation"): a PowerPoint math object
(OMML inside a14:m) with a stacked fraction, and the plain-text form the slide-text checks read.

python-pptx's paragraph.text skips math objects, so approved_text.deck_strings and text_lint read slide text through
frame_text(), which writes a fraction as "(numerator) / (denominator)".
"""
from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _math_run(text, size_pt):
    """Upright normal-text math run (m:nor keeps its spaces), in Cambria Math at size_pt."""
    r = etree.Element(f"{{{M}}}r")
    etree.SubElement(etree.SubElement(r, f"{{{M}}}rPr"), f"{{{M}}}nor")
    rpr = etree.SubElement(r, f"{{{A}}}rPr", lang="en-US", sz=str(int(round(size_pt * 100))), i="0")
    etree.SubElement(rpr, f"{{{A}}}latin", typeface="Cambria Math")
    t = etree.SubElement(r, f"{{{M}}}t")
    t.text = text
    if text != text.strip():
        t.set(XML_SPACE, "preserve")
    return r


def add_fraction(paragraph, lhs, num, den, size_pt):
    """Append the equation 'lhs = num / den' (num stacked over den) to a python-pptx paragraph, left-aligned. A math
    object does not wrap: check in PowerPoint that it fits its box."""
    p = paragraph._p
    p.get_or_add_pPr()   # pPr must come first in the paragraph, before the math object
    m = etree.SubElement(p, f"{{{A14}}}m", nsmap={"a14": A14})
    para = etree.SubElement(m, f"{{{M}}}oMathPara", nsmap={"m": M})
    etree.SubElement(etree.SubElement(para, f"{{{M}}}oMathParaPr"), f"{{{M}}}jc").set(f"{{{M}}}val", "left")
    om = etree.SubElement(para, f"{{{M}}}oMath")
    om.append(_math_run(f"{lhs} = ", size_pt))
    f = etree.SubElement(om, f"{{{M}}}f")
    etree.SubElement(f, f"{{{M}}}num").append(_math_run(num, size_pt))
    etree.SubElement(f, f"{{{M}}}den").append(_math_run(den, size_pt))
    etree.SubElement(p, f"{{{A}}}endParaRPr", lang="en-US", sz=str(int(round(size_pt * 100))))


def _math_text(el):
    tag = etree.QName(el).localname
    if tag == "t":
        return el.text or ""
    if tag == "f":
        num = "".join(_math_text(c) for c in el.find(f"{{{M}}}num"))
        den = "".join(_math_text(c) for c in el.find(f"{{{M}}}den"))
        return f"({num.strip()}) / ({den.strip()})"
    if tag in ("rPr", "fPr", "oMathParaPr", "ctrlPr"):
        return ""
    return "".join(_math_text(c) for c in el)


def paragraph_text(p):
    """Text of one a:p element: runs, fields and line breaks ("\v") as python-pptx gives them, plus each math object
    in plain form ("lhs = (num) / (den)")."""
    out = []
    for child in p:
        tag = etree.QName(child).localname
        if tag in ("r", "fld"):
            t = child.find(f"{{{A}}}t")
            out.append(t.text or "" if t is not None else "")
        elif tag == "br":
            out.append("\v")
        elif tag == "m" and etree.QName(child).namespace == A14:
            out.append(_math_text(child))
    return "".join(out)


def frame_text(text_frame):
    """A text frame's text with math objects included, paragraphs joined by newlines."""
    return "\n".join(paragraph_text(p._p) for p in text_frame.paragraphs)
