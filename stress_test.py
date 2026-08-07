# -*- coding: utf-8 -*-
"""Stress + edge-case tests for word_to_wiki.py."""
import subprocess
import sys
import time
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

sys.path.insert(0, "/home/claude")
import word_to_wiki as w2w  # noqa: E402

BIG = Path("/home/claude/big_paper.docx")

# --------------------------------------------------------------------- big doc
if not BIG.exists():
    doc = Document()
    doc.add_heading("توێژینەوەی گەورە", level=1)
    # ~45 words/paragraph, 20 paragraphs/page  -> 150 pages ≈ 3000 paragraphs
    for chapter in range(1, 31):
        doc.add_heading("بەشی %d" % chapter, level=2)
        for section in range(1, 4):
            doc.add_heading("لق %d.%d" % (chapter, section), level=3)
            for para in range(30):
                p = doc.add_paragraph()
                p.add_run("ئەمە پەرەگرافی ژمارە %d ـە لە لقی %d. " % (para, section))
                p.add_run("گرنگ").bold = True
                p.add_run(" و ")
                p.add_run("جیاواز").italic = True
                p.add_run(" لەگەڵ ئاماژە [%d] و (Ahmed, 2019) دەقێکی زۆر درێژ "
                          "بۆ تاقیکردنەوەی خێرایی پرۆسێسکردن لە فایلە "
                          "گەورەکاندا بەکاردەهێنرێت." % ((para % 4) + 1))
            table = doc.add_table(rows=4, cols=4)
            table.style = "Table Grid"
            for r in range(4):
                for c in range(4):
                    table.rows[r].cells[c].text = "خانە %d-%d" % (r, c)
    doc.add_heading("سەرچاوەکان", level=2)
    for i in range(1, 5):
        doc.add_paragraph("%d. Author %d (2019). Title %d. Publisher." % (i, i, i))
    doc.save(str(BIG))

size_mb = BIG.stat().st_size / 1024 / 1024
start = time.time()
converter = w2w.WordToWikiConverter(BIG, w2w.ConversionOptions())
result = converter.convert()
elapsed = time.time() - start
print("BIG DOC: %.2f MB source | %d paragraphs | %.2f s | %.2f MB wikitext"
      % (size_mb, result.stats["source_paragraphs"], elapsed,
         result.size_bytes / 1024 / 1024))
print("  stats:", {k: v for k, v in result.stats.items() if v})

# --------------------------------------------------------------------- split
parts = w2w.split_wikitext(result.wikitext, max_bytes=500_000)
print("SPLIT: %d parts, sizes = %s"
      % (len(parts), [len(p.encode()) for p in parts]))
assert all(w2w.REF_TEMPLATE in p for p in parts), "each part needs a ref list"
assert all(len(p.encode()) <= 600_000 for p in parts)
assert w2w.split_wikitext("small", 1000) == ["small"]

# --------------------------------------------------------------------- errors
for bad, label in [("/home/claude/nope.docx", "missing"),
                   ("/home/claude/fake.doc", "old .doc"),
                   ("/home/claude/broken.docx", "corrupted")]:
    Path("/home/claude/fake.doc").write_text("x")
    Path("/home/claude/broken.docx").write_bytes(b"not a zip at all")
    try:
        w2w.WordToWikiConverter(Path(bad))
        print("ERROR-CASE %-10s : NO EXCEPTION (bad!)" % label)
    except w2w.DocxError as exc:
        print("ERROR-CASE %-10s : ok -> %s" % (label, str(exc)[:60]))

# --------------------------------------------------------------------- helpers
assert w2w.expand_number_list("1,3-5") == [1, 3, 4, 5]
assert w2w.expand_number_list("٢-٤") == [2, 3, 4]
assert w2w.looks_like_apa("Ahmed, 2019")
assert w2w.looks_like_apa("Salih & Karim, 2021, p. 45")
assert not w2w.looks_like_apa("2020")
assert not w2w.looks_like_apa("see the results of the very long experiment "
                              "conducted in the year 2019 by our team here")
assert w2w.escape_line_start("| x").startswith("<nowiki/>")
print("HELPERS: ok")

# --------------------------------------------------------------------- no biblio
doc = Document()
doc.add_paragraph("دەقێکی سادە بێ سەرچاوە [7] و بێ سەردێڕ.")
doc.save("/home/claude/plain.docx")
res = w2w.WordToWikiConverter(Path("/home/claude/plain.docx")).convert()
assert "[7]" in res.wikitext, "unresolved numbers must stay untouched"
assert len(res.warnings) >= 2
print("NO-BIBLIO: ok ->", len(res.warnings), "warnings")

# --------------------------------------------------------------------- zotero field
doc = Document()
p = doc.add_paragraph("ئەنجامەکان وا نیشان دەدەن ")
run = p.add_run()
begin = OxmlElement("w:fldChar"); begin.set(qn("w:fldCharType"), "begin")
run._r.append(begin)
run2 = p.add_run()
instr = OxmlElement("w:instrText")
instr.text = ' ADDIN ZOTERO_ITEM CSL_CITATION {"plainCitation":"(Mohammed, 2022)"} '
run2._r.append(instr)
run3 = p.add_run()
sep = OxmlElement("w:fldChar"); sep.set(qn("w:fldCharType"), "separate")
run3._r.append(sep)
p.add_run("(Mohammed, 2022)")
run5 = p.add_run()
end = OxmlElement("w:fldChar"); end.set(qn("w:fldCharType"), "end")
run5._r.append(end)
p.add_run(" بە ڕوونی.")
doc.save("/home/claude/zotero.docx")
res = w2w.WordToWikiConverter(Path("/home/claude/zotero.docx")).convert()
assert "<ref" in res.wikitext and "Mohammed, 2022" in res.wikitext
print("ZOTERO FIELD: ok ->", res.wikitext.splitlines()[0][:110])

# --------------------------------------------------------------------- CLI
out = subprocess.run([sys.executable, "/home/claude/word_to_wiki.py",
                      "-i", "/home/claude/test_paper.docx",
                      "-o", "/tmp/cli.txt", "--split", "--max-page-bytes", "800",
                      "--category", "توێژینەوە", "--report", "/tmp/rep.json", "-q"],
                     capture_output=True, text=True)
print("CLI split rc=%s files=%s" % (out.returncode,
                                    sorted(p.name for p in Path("/tmp").glob("cli*"))))
out = subprocess.run([sys.executable, "/home/claude/word_to_wiki.py",
                      "-i", "/home/claude/test_paper.docx", "--publish",
                      "--title", "Test", "--dry-run", "-q"],
                     capture_output=True, text=True)
print("CLI publish-without-pywikibot rc=%s -> %s"
      % (out.returncode, out.stderr.strip().splitlines()[-1][:80]))
print("\nALL TESTS DONE")

# ------------------------------------------------------- refs survive a split
import re as _re
_D = _re.compile(r'<ref\s+name="([^"]+)"\s*>')
_U = _re.compile(r'<ref\s+name="([^"]+)"\s*/\s*>')
for _i, _p in enumerate(w2w.split_wikitext(result.wikitext, 300_000), 1):
    _orphans = set(_U.findall(_p)) - set(_D.findall(_p))
    assert not _orphans, "part %d cites undefined refs: %s" % (_i, _orphans)
print("SELF-CONTAINED REFS: ok")
