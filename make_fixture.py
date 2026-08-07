#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Create a rich .docx fixture (incl. real footnotes) to test word_to_wiki.py."""
import shutil
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = Path("/home/claude/test_paper.docx")

doc = Document()

doc.add_heading("لێکۆڵینەوەیەک لەسەر پەرەپێدانی نەرمەکاڵای ئۆفلاین", level=1)

p = doc.add_paragraph()
p.add_run("ئەم توێژینەوەیە ")
p.add_run("گرنگی").bold = True
p.add_run(" و ")
p.add_run("کاریگەری").italic = True
r = p.add_run(" سیستەمە ئۆفلاینەکان دەخاتەڕوو [1]. هەروەها بەراوردێک کراوە "
              "لەگەڵ توێژینەوەی پێشوو (Ahmed, 2019) و (Salih & Karim, 2021, p. 45).")

doc.add_heading("ڕێبازی توێژینەوە", level=2)
doc.add_paragraph("داتاکان لە ماوەی ساڵی ٢٠٢٤ کۆکرانەوە [2,3]. "
                  "بەکارهێنانی Python گرنگ بوو (Hama et al., 2020).")

doc.add_heading("ئامرازەکان", level=3)
doc.add_paragraph("FastAPI", style="List Bullet")
doc.add_paragraph("PySide6", style="List Bullet")
doc.add_paragraph("SQLite", style="List Bullet")
doc.add_paragraph("قۆناغی یەکەم", style="List Number")
doc.add_paragraph("قۆناغی دووەم", style="List Number")

# quote
q = doc.add_paragraph("زانیاری هێزە.")
try:
    q.style = doc.styles["Quote"]
except KeyError:
    pass

# caption + table with merged cells
cap = doc.add_paragraph("خشتەی ١: ئەنجامەکانی تاقیکردنەوە")
try:
    cap.style = doc.styles["Caption"]
except KeyError:
    pass

table = doc.add_table(rows=3, cols=3)
table.style = "Table Grid"
hdr = table.rows[0].cells
for i, t in enumerate(["ناو", "ژمارە", "ڕێژە"]):
    hdr[i].text = ""
    run = hdr[i].paragraphs[0].add_run(t)
    run.bold = True
table.rows[1].cells[0].text = "A"
table.rows[1].cells[1].text = "10"
table.rows[1].cells[2].text = "50%"
table.rows[2].cells[0].text = "B | test"
table.rows[2].cells[1].text = "20"
table.rows[2].cells[2].text = "50%"
# horizontal merge in row 2 (cols 1-2)
table.rows[2].cells[1].merge(table.rows[2].cells[2])
# vertical merge column 0 rows 1-2
table.rows[1].cells[0].merge(table.rows[2].cells[0])

doc.add_heading("ئەنجام", level=2)
doc.add_paragraph("* ئەمە پەرەگرافێکە کە بە ستێرە دەستپێدەکات و دەبێت escape بکرێت.")
doc.add_paragraph("دەقێک کە <tag> و {{template}} و ''دوو کۆما'' ی تێدایە.")

# hyperlink
para = doc.add_paragraph("سەرچاوەی سەرهێڵ: ")
part = doc.part
r_id = part.relate_to("https://ckb.wikipedia.org/",
                      "http://schemas.openxmlformats.org/officeDocument/2006/"
                      "relationships/hyperlink", is_external=True)
hl = OxmlElement("w:hyperlink")
hl.set(qn("r:id"), r_id)
new_run = OxmlElement("w:r")
rpr = OxmlElement("w:rPr")
new_run.append(rpr)
t = OxmlElement("w:t")
t.text = "ویکیپیدیای کوردی"
new_run.append(t)
hl.append(new_run)
para._p.append(hl)

# superscript numeric citation
sp = doc.add_paragraph("زانیارییەکی زیادە")
sup = sp.add_run("4")
sup.font.superscript = True
sp.add_run(" لە توێژینەوەکاندا هاتووە.")

# footnote reference (manual XML) — id 2
fp = doc.add_paragraph("ئەم ڕستەیە پەراوێزێکی هەیە")
fr = OxmlElement("w:r")
frpr = OxmlElement("w:rPr")
va = OxmlElement("w:vertAlign")
va.set(qn("w:val"), "superscript")
frpr.append(va)
fr.append(frpr)
ref = OxmlElement("w:footnoteReference")
ref.set(qn("w:id"), "2")
fr.append(ref)
fp._p.append(fr)
fp.add_run(" و درێژە دەدات.")

doc.add_heading("سەرچاوەکان", level=2)
doc.add_paragraph("1. Ahmed, S. (2019). Offline-first systems. Journal of SPU, 5(2), 10-25.")
doc.add_paragraph("2. Salih, A. & Karim, R. (2021). Kurdish NLP tools. Sulaimani Press.")
doc.add_paragraph("3. Hama, K., Ali, B., & Omar, D. (2020). Python for research. TechBooks.")
doc.add_paragraph("4. Qaradaghy, M. (2023). Printing automation. SPU Review, 1(1), 1-9.")

doc.save(str(OUT))

# ---- inject real footnotes.xml -------------------------------------------- #
FOOTNOTES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
 <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
 <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
 <w:footnote w:id="2"><w:p><w:r><w:t xml:space="preserve">2. بڕوانە: Qaradaghy, M. (2023). </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Printing automation</w:t></w:r><w:r><w:t>, لاپەڕە 4.</w:t></w:r></w:p></w:footnote>
</w:footnotes>
"""

CT_OVERRIDE = ('<Override PartName="/word/footnotes.xml" ContentType='
               '"application/vnd.openxmlformats-officedocument.'
               'wordprocessingml.footnotes+xml"/>')
DOC_REL = ('<Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org'
           '/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>')

tmp = OUT.with_suffix(".tmp.docx")
with zipfile.ZipFile(OUT) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
    for item in src.infolist():
        data = src.read(item.filename)
        if item.filename == "[Content_Types].xml":
            data = data.decode("utf-8").replace("</Types>", CT_OVERRIDE + "</Types>").encode()
        elif item.filename == "word/_rels/document.xml.rels":
            data = data.decode("utf-8").replace("</Relationships>",
                                                DOC_REL + "</Relationships>").encode()
        dst.writestr(item, data)
    dst.writestr("word/footnotes.xml", FOOTNOTES)
shutil.move(str(tmp), str(OUT))
print("created", OUT)
