# -*- coding: utf-8 -*-
"""Tests for point 2 (OMML equations) and point 3 (images)."""
import base64
import io
import sys
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

sys.path.insert(0, "/home/claude")
import word_to_wiki as w2w  # noqa: E402

M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def omml(inner, para=False):
    body = "<m:oMath %s>%s</m:oMath>" % (M, inner)
    if para:
        return parse_xml("<m:oMathPara %s>%s</m:oMathPara>" % (M, body))
    return parse_xml(body)


def run(text):
    return "<m:r><m:t>%s</m:t></m:r>" % text


FRACTION = "<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>" % (run("a"), run("b"))

QUADRATIC = (
    run("x") + run("=") +
    "<m:f><m:num>" +
    run("-b") + run("\u00b1") +
    "<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e>"
    "<m:sSup><m:e>" + run("b") + "</m:e><m:sup>" + run("2") + "</m:sup></m:sSup>"
    + run("-4ac") + "</m:e></m:rad>"
    "</m:num><m:den>" + run("2a") + "</m:den></m:f>"
)

SUMMATION = (
    "<m:nary><m:naryPr><m:chr m:val=\"\u2211\"/></m:naryPr>"
    "<m:sub>" + run("i=1") + "</m:sub>"
    "<m:sup>" + run("n") + "</m:sup>"
    "<m:e><m:sSub><m:e>" + run("x") + "</m:e><m:sub>" + run("i")
    + "</m:sub></m:sSub></m:e></m:nary>"
)

INTEGRAL = (
    "<m:nary><m:naryPr><m:chr m:val=\"\u222b\"/></m:naryPr>"
    "<m:sub>" + run("0") + "</m:sub><m:sup>" + run("\u221e") + "</m:sup>"
    "<m:e>" + run("f(x)dx") + "</m:e></m:nary>"
)

MATRIX = (
    "<m:d><m:e><m:m>"
    "<m:mr><m:e>" + run("1") + "</m:e><m:e>" + run("2") + "</m:e></m:mr>"
    "<m:mr><m:e>" + run("3") + "</m:e><m:e>" + run("4") + "</m:e></m:mr>"
    "</m:m></m:e></m:d>"
)

GREEK = run("\u03c3") + run("=") + "<m:rad><m:radPr><m:degHide m:val=\"1\"/>" \
        "</m:radPr><m:deg/><m:e>" + run("\u03c3") + run("\u00b2") + "</m:e></m:rad>"

LIMIT = (
    "<m:func><m:fName><m:limLow><m:e>" + run("lim") + "</m:e>"
    "<m:lim>" + run("n\u2192\u221e") + "</m:lim></m:limLow></m:fName>"
    "<m:e>" + run("a") + "</m:e></m:func>"
)

# 1x1 transparent PNG
PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmM"
    "IQAAAABJRU5ErkJggg=="
)

doc = Document()
doc.add_heading("هاوکێشە و وێنە", level=1)

p = doc.add_paragraph("کەسری سادە: ")
p._p.append(omml(FRACTION))
p.add_run(" لە ناو ڕستەدا.")

p = doc.add_paragraph("فۆرمولی دووجا:")
doc.add_paragraph()._p.append(omml(QUADRATIC, para=True))

doc.add_paragraph("کۆکردنەوە و ئینتیگراڵ:")
p = doc.add_paragraph()
p._p.append(omml(SUMMATION))
p.add_run("  و  ")
p._p.append(omml(INTEGRAL))

p = doc.add_paragraph("ماتریکس: ")
p._p.append(omml(MATRIX))

p = doc.add_paragraph("گریکی: ")
p._p.append(omml(GREEK))

p = doc.add_paragraph("سنوور: ")
p._p.append(omml(LIMIT))

# ---------------------------------------------------------------- image + caption
doc.add_paragraph("وێنەی خوارەوە ئەنجامەکان نیشان دەدات:")
pic_par = doc.add_paragraph()
pic_par.add_run().add_picture(io.BytesIO(PNG), width=2743200)  # 3 inches
for doc_pr in pic_par._p.iter(
        "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
    doc_pr.set("descr", "دیاگرامی ڕێژەی سەرکەوتن بەپێی بەش")

cap = doc.add_paragraph("وێنەی ١: ڕێژەی سەرکەوتن")
cap.style = doc.styles["Caption"]

doc.add_paragraph("دوای وێنەکە دەقی ئاسایی بەردەوامە.")
doc.save("/home/claude/math.docx")

# ------------------------------------------------------------------------ run
result = w2w.WordToWikiConverter(
    Path("/home/claude/math.docx"),
    w2w.ConversionOptions(image_mode="link"),
).convert()

print(result.wikitext)
print("-" * 62)
print("stats:", {k: v for k, v in result.stats.items() if v})
print("images:", result.images)
for warning in result.warnings:
    print("warn:", warning[:90])

text = result.wikitext
checks = [
    ("inline math", "<math>\\frac{a}{b}</math>" in text),
    ("display math", '<math display="block">' in text),
    ("sqrt", "\\sqrt" in text),
    ("sum with limits", "\\sum_{i=1}^n" in text),
    ("integral", "\\int_0^{\\infty}" in text),
    ("matrix", "\\begin{matrix} 1 & 2 \\\\ 3 & 4 \\end{matrix}" in text),
    ("delimiters", "\\left(" in text and "\\right)" in text),
    ("greek sigma", "\\sigma" in text),
    ("limit", "\\lim_{" in text),
    ("image alt", "alt=دیاگرامی ڕێژەی سەرکەوتن بەپێی بەش" in text),
    ("image width", "|288px|" in text),
    ("caption attached", "|وێنەی ١: ڕێژەی سەرکەوتن]]" in text),
    ("no empty caption slot", "|]]" not in text),
    ("manifest", len(result.images) == 1 and result.images[0]["file"]),
    ("math counted", result.stats.get("math") == 7),
]
bad = [name for name, ok in checks if not ok]
for name, ok in checks:
    print("  %-22s %s" % (name, "ok" if ok else "FAIL"))
assert not bad, bad
print("\nMATH + IMAGE TEST OK")
