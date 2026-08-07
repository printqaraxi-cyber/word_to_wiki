# -*- coding: utf-8 -*-
"""Kurdish-specific test: Arabic-Indic digits, ی/ي variants, RTL refs."""
import sys
from pathlib import Path
from docx import Document
sys.path.insert(0, "/home/claude")
import word_to_wiki as w2w

doc = Document()
doc.add_heading("پوختە", level=1)
doc.add_paragraph("توێژینەوەکە پشت بە داتای فەرمی دەبەستێت [٢] و [١,٣] "
                  "هەروەها (قەرەداغی، ٢٠٢٣) ئاماژەی پێکردووە.")
doc.add_heading("سه‌رچاوه‌كان", level=2)   # note: Arabic kaf + ZWNJ variants
doc.add_paragraph("١. عەلی، ئارام. (٢٠٢٠). زانستی داتا. سلێمانی: چاپخانەی زانکۆ.")
doc.add_paragraph("٢. محەمەد، شیلان. (٢٠٢١). فێربوونی ئامێر. هەولێر.")
doc.add_paragraph("٣. قەرەداغی، م. (٢٠٢٣). ئۆتۆماتیکی چاپخانە. SPU.")
doc.save("/home/claude/ckb.docx")

res = w2w.WordToWikiConverter(Path("/home/claude/ckb.docx")).convert()
print(res.wikitext)
print("stats:", {k: v for k, v in res.stats.items() if v})
assert res.stats.get("numeric_citations") == 3, res.stats
assert res.stats.get("apa_citations") == 1, res.stats
assert "سه‌رچاوه‌كان" not in res.wikitext  # old list removed
print("CKB TEST OK")
