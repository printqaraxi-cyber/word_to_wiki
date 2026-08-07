# -*- coding: utf-8 -*-
"""
Test suite for ``word_to_wiki.py``.

Run with:
    pip install pytest python-docx
    pytest -v test_word_to_wiki.py
"""
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import word_to_wiki as w2w


# --------------------------------------------------------------------------- #
#  Fixtures
# --------------------------------------------------------------------------- #
def _add_footnotes_part(path: Path, xml_body: str) -> None:
    """Inject a real ``word/footnotes.xml`` part into an existing .docx."""
    import shutil
    import zipfile

    footnotes = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/'
        'wordprocessingml/2006/main">'
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/>'
        "</w:r></w:p></w:footnote>" + xml_body + "</w:footnotes>"
    )
    ctype = ('<Override PartName="/word/footnotes.xml" ContentType='
             '"application/vnd.openxmlformats-officedocument.'
             'wordprocessingml.footnotes+xml"/>')
    rel = ('<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/'
           'officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>')
    tmp = path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(path) as src, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.decode().replace("</Types>", ctype + "</Types>").encode()
            elif item.filename == "word/_rels/document.xml.rels":
                data = data.decode().replace("</Relationships>",
                                             rel + "</Relationships>").encode()
            dst.writestr(item, data)
        dst.writestr("word/footnotes.xml", footnotes)
    shutil.move(str(tmp), str(path))


@pytest.fixture()
def make_docx(tmp_path):
    """Return a factory that saves a Document and gives back its path."""
    counter = {"n": 0}

    def factory(build, name=None, footnotes_xml=None):
        counter["n"] += 1
        doc = Document()
        build(doc)
        path = tmp_path / (name or "doc%d.docx" % counter["n"])
        doc.save(str(path))
        if footnotes_xml:
            _add_footnotes_part(path, footnotes_xml)
        return path

    return factory


def convert(path, **options):
    return w2w.WordToWikiConverter(Path(path),
                                   w2w.ConversionOptions(**options)).convert()


# --------------------------------------------------------------------------- #
#  1. Text helpers
# --------------------------------------------------------------------------- #
def test_to_ascii_digits():
    assert w2w.to_ascii_digits("٢٠٢٣ و ۱۹۹۹") == "2023 و 1999"


def test_to_ascii_digits_is_length_preserving():
    src = "ژمارە ٤٥٦"
    assert len(w2w.to_ascii_digits(src)) == len(src)


def test_collapse_space():
    assert w2w.collapse_space("  a \t\n b  ") == "a \n b".replace("\n", "\n")


def test_normalise_ckb_letter_variants():
    assert w2w.normalise_ckb("سه‌رچاوه‌كان") == w2w.normalise_ckb("سەرچاوەکان")


def test_strip_wiki_markup():
    assert w2w.strip_wiki_markup("'''a''' <ref>x</ref>") == "a x"


def test_sanitise_ref_name():
    assert w2w.sanitise_ref_name("ڕ f-1", 3) == "f-13"


# --------------------------------------------------------------------------- #
#  2. Escaping
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("raw,expected", [
    ("<b>", "&lt;b&gt;"),
    ("{{tpl}}", "&#123;&#123;tpl&#125;&#125;"),
    ("[[link]]", "&#91;&#91;link&#93;&#93;"),
    ("''x''", "&#39;&#39;x&#39;&#39;"),
    ("~~~~", "&#126;&#126;&#126;&#126;"),
    ("&nbsp;", "&amp;nbsp;"),
    ("A & B", "A & B"),
])
def test_escape_inline(raw, expected):
    assert w2w.escape_inline(raw) == expected


@pytest.mark.parametrize("line", ["* x", "# x", "| x", "= x", "; x", "! x", "---- x"])
def test_escape_line_start(line):
    assert w2w.escape_line_start(line).startswith("<nowiki/>")


def test_escape_line_start_leaves_normal_text():
    assert w2w.escape_line_start("ڕستەیەکی ئاسایی") == "ڕستەیەکی ئاسایی"


def test_escape_cell_pipe():
    assert w2w.escape_cell("a|b") == "a&#124;b"


# --------------------------------------------------------------------------- #
#  3. Tokens and styling
# --------------------------------------------------------------------------- #
def test_render_bold_italic():
    tokens = [w2w.Token(text="a", bold=True), w2w.Token(text="b", italic=True)]
    expected = "%sa%s%sb%s" % ("'" * 3, "'" * 3, "'" * 2, "'" * 2)
    assert w2w.render_tokens(tokens) == expected


def test_adjacent_same_style_is_merged():
    tokens = [w2w.Token(text="ab", bold=True), w2w.Token(text="cd", bold=True)]
    assert w2w.render_tokens(tokens) == "'''abcd'''"


def test_bold_italic_together():
    assert w2w.render_tokens([w2w.Token(text="x", bold=True, italic=True)]) \
        == "'''''x'''''"


def test_style_markers_do_not_swallow_spaces():
    assert w2w.render_tokens([w2w.Token(text=" x ", bold=True)]) == " '''x''' "


def test_raw_tokens_are_untouched():
    tokens = [w2w.Token(text="a"), w2w.Token(text="<ref>1</ref>", raw=True)]
    assert w2w.render_tokens(tokens) == "a<ref>1</ref>"


def test_superscript_and_underline():
    assert w2w.render_tokens([w2w.Token(text="2", sup=True)]) == "<sup>2</sup>"
    assert w2w.render_tokens([w2w.Token(text="u", underline=True)]) == "<u>u</u>"


# --------------------------------------------------------------------------- #
#  4. Reference registry
# --------------------------------------------------------------------------- #
def test_registry_creates_named_ref():
    reg = w2w.RefRegistry()
    assert reg.tag("Ahmed 2019", prefix="r") == '<ref name="r1">Ahmed 2019</ref>'


def test_registry_reuses_identical_text():
    reg = w2w.RefRegistry()
    reg.tag("Ahmed 2019", prefix="r")
    assert reg.tag("Ahmed  2019", prefix="a") == '<ref name="r1" />'
    assert reg.total == 1 and reg.reused == 1


def test_registry_ignores_empty_text():
    assert w2w.RefRegistry().tag("   ") == ""


# --------------------------------------------------------------------------- #
#  5. Citation helpers
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("body,expected", [
    ("1", [1]),
    ("1,2", [1, 2]),
    ("1-3", [1, 2, 3]),
    ("1, 3-5", [1, 3, 4, 5]),
    ("٢-٤", [2, 3, 4]),
    ("abc", []),
])
def test_expand_number_list(body, expected):
    assert w2w.expand_number_list(body) == expected


@pytest.mark.parametrize("body", [
    "Ahmed, 2019",
    "Salih & Karim, 2021, p. 45",
    "Hama et al., 2020",
    "قەرەداغی، ٢٠٢٣",
    "Smith 2018",
])
def test_looks_like_apa_accepts(body):
    assert w2w.looks_like_apa(body)


@pytest.mark.parametrize("body", [
    "2020",
    "see figure 3",
    "the study was carried out during the whole academic year of 2019 here",
])
def test_looks_like_apa_rejects(body):
    assert not w2w.looks_like_apa(body)


def test_bibliography_author_year_lookup():
    biblio = w2w.Bibliography(entries=["Ahmed, S. (2019). Offline systems. SPU."])
    assert biblio.find_author_year("Ahmed, 2019").startswith("Ahmed")
    assert biblio.find_author_year("Ahmed, 1990") is None


# --------------------------------------------------------------------------- #
#  6. Headings
# --------------------------------------------------------------------------- #
def test_heading_levels(make_docx):
    def build(doc):
        doc.add_heading("یەک", level=1)
        doc.add_heading("دوو", level=2)
        doc.add_heading("سێ", level=3)
    text = convert(make_docx(build)).wikitext
    assert "== یەک ==" in text
    assert "=== دوو ===" in text
    assert "==== سێ ====" in text


def test_heading_offset_zero(make_docx):
    def build(doc):
        doc.add_heading("سەرەکی", level=1)
    text = convert(make_docx(build), heading_offset=0).wikitext
    assert "= سەرەکی =" in text


def test_heading_autonumber_is_stripped(make_docx):
    def build(doc):
        doc.add_heading("2.1 ڕێبازەکان", level=2)
    assert "=== ڕێبازەکان ===" in convert(make_docx(build)).wikitext


# --------------------------------------------------------------------------- #
#  7. Inline formatting end-to-end
# --------------------------------------------------------------------------- #
def test_bold_and_italic_runs(make_docx):
    def build(doc):
        p = doc.add_paragraph()
        p.add_run("ئاسایی ")
        p.add_run("بۆڵد").bold = True
        p.add_run(" و ")
        p.add_run("ئیتالیک").italic = True
    text = convert(make_docx(build)).wikitext
    assert "'''بۆڵد'''" in text and "''ئیتالیک''" in text


def test_external_hyperlink(make_docx):
    def build(doc):
        para = doc.add_paragraph("لینک: ")
        rid = doc.part.relate_to(
            "https://example.org/",
            "http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships/hyperlink", is_external=True)
        hl = OxmlElement("w:hyperlink")
        hl.set(qn("r:id"), rid)
        run = OxmlElement("w:r")
        node = OxmlElement("w:t")
        node.text = "نموونە"
        run.append(node)
        hl.append(run)
        para._p.append(hl)
    assert "[https://example.org/ نموونە]" in convert(make_docx(build)).wikitext


# --------------------------------------------------------------------------- #
#  8. Lists
# --------------------------------------------------------------------------- #
def test_bullet_and_number_lists(make_docx):
    def build(doc):
        doc.add_paragraph("یەک", style="List Bullet")
        doc.add_paragraph("دوو", style="List Bullet")
        doc.add_paragraph("سێ", style="List Number")
    text = convert(make_docx(build)).wikitext
    assert "* یەک" in text and "* دوو" in text and "# سێ" in text


def test_nested_bullet_level(make_docx):
    def build(doc):
        doc.add_paragraph("سەرەوە", style="List Bullet")
        doc.add_paragraph("ژێرەوە", style="List Bullet 2")
    assert "** ژێرەوە" in convert(make_docx(build)).wikitext


def test_blank_line_between_different_list_types(make_docx):
    def build(doc):
        doc.add_paragraph("a", style="List Bullet")
        doc.add_paragraph("b", style="List Number")
    lines = convert(make_docx(build)).wikitext.splitlines()
    assert "" in lines[lines.index("* a"):lines.index("# b")]


# --------------------------------------------------------------------------- #
#  9. Tables
# --------------------------------------------------------------------------- #
def _simple_table(doc, rows=2, cols=2):
    table = doc.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"
    for r in range(rows):
        for c in range(cols):
            table.rows[r].cells[c].text = "x%d%d" % (r, c)
    return table


def test_wikitable_structure(make_docx):
    text = convert(make_docx(lambda d: _simple_table(d))).wikitext
    assert '{| class="wikitable"' in text
    assert text.count("|-") == 2
    assert text.rstrip().endswith("{{سەرچاوەکان}}")
    assert "|}" in text


def test_table_colspan(make_docx):
    def build(doc):
        table = _simple_table(doc, rows=2, cols=3)
        table.rows[1].cells[0].merge(table.rows[1].cells[1])
    assert 'colspan="2"' in convert(make_docx(build)).wikitext


def test_table_rowspan(make_docx):
    def build(doc):
        table = _simple_table(doc, rows=3, cols=2)
        table.rows[0].cells[0].merge(table.rows[1].cells[0])
    assert 'rowspan="2"' in convert(make_docx(build)).wikitext


def test_table_header_row_uses_bang(make_docx):
    def build(doc):
        table = doc.add_table(rows=2, cols=2)
        for cell, title in zip(table.rows[0].cells, ["ناو", "نرخ"]):
            cell.paragraphs[0].add_run(title).bold = True
        table.rows[1].cells[0].text = "a"
        table.rows[1].cells[1].text = "b"
    text = convert(make_docx(build)).wikitext
    assert "! ناو" in text and "! نرخ" in text


def test_table_cell_pipe_is_escaped(make_docx):
    def build(doc):
        table = doc.add_table(rows=1, cols=1)
        table.rows[0].cells[0].text = "a|b"
    assert "&#124;" in convert(make_docx(build)).wikitext


def test_table_caption(make_docx):
    def build(doc):
        cap = doc.add_paragraph("خشتەی ١: ئەنجام")
        cap.style = doc.styles["Caption"]
        _simple_table(doc)
    assert "|+ خشتەی ١: ئەنجام" in convert(make_docx(build)).wikitext


# --------------------------------------------------------------------------- #
#  10. Citations end-to-end
# --------------------------------------------------------------------------- #
def _paper(doc, body):
    doc.add_paragraph(body)
    doc.add_heading("سەرچاوەکان", level=2)
    doc.add_paragraph("1. Ahmed, S. (2019). Offline systems. SPU Press.")
    doc.add_paragraph("2. Salih, A. (2021). Kurdish NLP. Sulaimani.")


def test_numeric_citation_becomes_ref(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "ئەنجامەکان [1] وا دەڵێن."))).wikitext
    assert '<ref name="r1">Ahmed, S. (2019). Offline systems. SPU Press.</ref>' in text


def test_numeric_range_creates_two_refs(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "بڕوانە [1-2]."))).wikitext
    assert text.count("<ref name=") == 2


def test_unknown_number_is_left_alone(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "بڕوانە [9]."))).wikitext
    assert "[9]" in text


def test_apa_citation_resolves_to_full_entry(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "وەک (Ahmed, 2019) دەڵێت."))).wikitext
    assert "Offline systems" in text and "(Ahmed, 2019)" not in text


def test_numeric_and_apa_share_one_ref(make_docx):
    text = convert(make_docx(
        lambda d: _paper(d, "یەکەم [1] و دووەم (Ahmed, 2019)."))).wikitext
    assert text.count('<ref name="r1">') == 1
    assert '<ref name="r1" />' in text


def test_apa_can_be_disabled(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "وەک (Ahmed, 2019).")),
                   apa_citations=False).wikitext
    assert "(Ahmed, 2019)" in text


def test_bibliography_section_is_removed(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "دەق [1]."))).wikitext
    assert text.count("== سەرچاوەکان ==") == 1
    assert "2. Salih" not in text
    assert "\nSalih, A. (2021). Kurdish NLP. Sulaimani." not in text


def test_keep_bibliography_option(make_docx):
    text = convert(make_docx(lambda d: _paper(d, "دەق [1].")),
                   keep_bibliography=True).wikitext
    assert "لیستی سەرچاوە بنەڕەتییەکان" in text


def test_superscript_number_becomes_ref(make_docx):
    def build(doc):
        p = doc.add_paragraph("زانیاری")
        p.add_run("2").font.superscript = True
        doc.add_heading("سەرچاوەکان", level=2)
        doc.add_paragraph("1. A (2019). X.")
        doc.add_paragraph("2. B (2020). Y.")
    assert "B (2020). Y." in convert(make_docx(build)).wikitext


def test_footnote_becomes_ref(make_docx):
    footnote = ('<w:footnote w:id="2"><w:p><w:r><w:t>پەراوێزی تاقیکردنەوە</w:t>'
                "</w:r></w:p></w:footnote>")

    def build(doc):
        p = doc.add_paragraph("ڕستە")
        run = OxmlElement("w:r")
        ref = OxmlElement("w:footnoteReference")
        ref.set(qn("w:id"), "2")
        run.append(ref)
        p._p.append(run)

    text = convert(make_docx(build, footnotes_xml=footnote)).wikitext
    assert "پەراوێزی تاقیکردنەوە" in text and "<ref name=" in text


def test_zotero_field_citation(make_docx):
    def build(doc):
        p = doc.add_paragraph("ئەنجام ")
        for kind, payload in (("begin", None), ("instr", None),
                              ("separate", None), ("text", "(Ali, 2022)"),
                              ("end", None)):
            run = p.add_run("" if kind != "text" else payload)
            if kind in ("begin", "separate", "end"):
                node = OxmlElement("w:fldChar")
                node.set(qn("w:fldCharType"), kind)
                run._r.append(node)
            elif kind == "instr":
                node = OxmlElement("w:instrText")
                node.text = ' ADDIN ZOTERO_ITEM CSL_CITATION {"x":1} '
                run._r.append(node)
    text = convert(make_docx(build)).wikitext
    assert "<ref" in text and "(Ali, 2022)" in text


# --------------------------------------------------------------------------- #
#  11. Document assembly
# --------------------------------------------------------------------------- #
def test_reference_section_appended(make_docx):
    text = convert(make_docx(lambda d: d.add_paragraph("دەق"))).wikitext
    assert text.rstrip().endswith("== سەرچاوەکان ==\n{{سەرچاوەکان}}")


def test_reference_section_can_be_disabled(make_docx):
    text = convert(make_docx(lambda d: d.add_paragraph("دەق")),
                   add_reference_section=False).wikitext
    assert "{{سەرچاوەکان}}" not in text


def test_categories_are_appended(make_docx):
    text = convert(make_docx(lambda d: d.add_paragraph("دەق")),
                   categories=["زانست", "کوردستان"]).wikitext
    assert "[[پۆل:زانست]]" in text and "[[پۆل:کوردستان]]" in text


def test_empty_paragraphs_are_dropped(make_docx):
    def build(doc):
        doc.add_paragraph("یەک")
        doc.add_paragraph("")
        doc.add_paragraph("   ")
        doc.add_paragraph("دوو")
    assert "\n\n\n" not in convert(make_docx(build)).wikitext


def test_blockquote_style(make_docx):
    def build(doc):
        p = doc.add_paragraph("وتەیەک")
        p.style = doc.styles["Quote"]
    assert "<blockquote>وتەیەک</blockquote>" in convert(make_docx(build)).wikitext


def test_warning_when_no_headings(make_docx):
    result = convert(make_docx(lambda d: d.add_paragraph("دەق")))
    assert any("Heading" in warning for warning in result.warnings)


# --------------------------------------------------------------------------- #
#  12. Splitting
# --------------------------------------------------------------------------- #
def test_small_text_is_not_split():
    assert w2w.split_wikitext("کورت", 10_000) == ["کورت"]


def test_split_at_top_level_sections():
    text = "\n\n".join("== بەش %d ==\n%s" % (i, "دەق " * 400) for i in range(1, 6))
    parts = w2w.split_wikitext(text, 8_000)
    assert len(parts) > 1
    assert all(len(p.encode()) <= 8_000 for p in parts)


def test_split_goes_deeper_when_needed():
    text = "== تاک ==\n" + "\n\n".join(
        "=== لق %d ===\n%s" % (i, "دەق " * 300) for i in range(1, 8))
    parts = w2w.split_wikitext(text, 6_000)
    assert len(parts) > 1
    assert all(len(p.encode()) <= 6_000 for p in parts)


def test_every_split_part_has_reference_list():
    text = "\n\n".join("== بەش %d ==\n%s" % (i, "دەق " * 400) for i in range(1, 6))
    assert all(w2w.REF_TEMPLATE in part for part in w2w.split_wikitext(text, 8_000))


# --------------------------------------------------------------------------- #
#  13. Error handling
# --------------------------------------------------------------------------- #
def test_missing_file(tmp_path):
    with pytest.raises(w2w.DocxError):
        w2w.WordToWikiConverter(tmp_path / "nope.docx")


def test_old_doc_format(tmp_path):
    path = tmp_path / "old.doc"
    path.write_text("x")
    with pytest.raises(w2w.DocxError):
        w2w.WordToWikiConverter(path)


def test_corrupted_docx(tmp_path):
    path = tmp_path / "bad.docx"
    path.write_bytes(b"definitely not a zip file")
    with pytest.raises(w2w.DocxError):
        w2w.WordToWikiConverter(path)


def test_empty_file(tmp_path):
    path = tmp_path / "empty.docx"
    path.write_bytes(b"")
    with pytest.raises(w2w.DocxError):
        w2w.WordToWikiConverter(path)


def test_directory_instead_of_file(tmp_path):
    with pytest.raises(w2w.DocxError):
        w2w.WordToWikiConverter(tmp_path)


# --------------------------------------------------------------------------- #
#  14. CLI
# --------------------------------------------------------------------------- #
def test_cli_writes_file(make_docx, tmp_path):
    source = make_docx(lambda d: d.add_heading("ناونیشان", level=1))
    out = tmp_path / "result.txt"
    assert w2w.main(["-i", str(source), "-o", str(out), "-q"]) == 0
    assert "== ناونیشان ==" in out.read_text(encoding="utf-8")


def test_cli_publish_requires_title(make_docx, tmp_path):
    source = make_docx(lambda d: d.add_paragraph("دەق"))
    code = w2w.main(["-i", str(source), "-o", str(tmp_path / "o.txt"),
                     "--publish", "-q"])
    assert code == 2


def test_cli_split_creates_multiple_files(make_docx, tmp_path):
    def build(doc):
        for i in range(1, 6):
            doc.add_heading("بەشی %d" % i, level=1)
            doc.add_paragraph("دەق " * 300)
    source = make_docx(build)
    out = tmp_path / "big.txt"
    assert w2w.main(["-i", str(source), "-o", str(out), "--split",
                     "--max-page-bytes", "6000", "-q"]) == 0
    assert len(list(tmp_path.glob("big_part*.txt"))) > 1


def test_cli_report_json(make_docx, tmp_path):
    import json
    source = make_docx(lambda d: d.add_heading("ناو", level=1))
    report = tmp_path / "r.json"
    w2w.main(["-i", str(source), "-o", str(tmp_path / "o.txt"),
              "--report", str(report), "-q"])
    data = json.loads(report.read_text(encoding="utf-8"))
    assert data["stats"]["headings"] == 1 and data["bytes"] > 0


def test_default_output_path(make_docx):
    source = make_docx(lambda d: d.add_paragraph("دەق"))
    assert w2w.main(["-i", str(source), "-q"]) == 0
    assert source.with_suffix(".txt").exists()


# --------------------------------------------------------------------------- #
#  15. Images
# --------------------------------------------------------------------------- #
def _docx_with_image(tmp_path):
    png = (b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00"
           b"\x01\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc"
           b"\x00\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82")
    image = tmp_path / "dot.png"
    image.write_bytes(png)
    doc = Document()
    doc.add_paragraph("پێش وێنە")
    doc.add_picture(str(image))
    path = tmp_path / "img.docx"
    doc.save(str(path))
    return path


def test_image_comment_mode(tmp_path):
    text = convert(_docx_with_image(tmp_path), image_mode="comment").wikitext
    assert "<!--" in text and "پەڕگە" in text


def test_image_link_mode(tmp_path):
    text = convert(_docx_with_image(tmp_path), image_mode="link").wikitext
    assert "[[پەڕگە:" in text and "thumb" in text


def test_image_ignore_mode(tmp_path):
    text = convert(_docx_with_image(tmp_path), image_mode="ignore").wikitext
    assert "پەڕگە" not in text


def test_extract_media(tmp_path):
    package = w2w.DocxPackage(_docx_with_image(tmp_path))
    files = package.extract_media(tmp_path / "media")
    assert files and files[0].exists()


# --------------------------------------------------------------------------- #
#  16. Performance guard
# --------------------------------------------------------------------------- #

def test_large_document_performance(tmp_path):
    import time
    doc = Document()
    for chapter in range(40):
        doc.add_heading("بەشی %d" % chapter, level=1)
        for _ in range(60):
            doc.add_paragraph("دەقێکی نموونەیی بۆ تاقیکردنەوەی خێرایی. " * 4)
    path = tmp_path / "large.docx"
    doc.save(str(path))

    start = time.time()
    result = convert(path)
    elapsed = time.time() - start
    assert result.stats["source_paragraphs"] >= 2_400
    assert elapsed < 30, "conversion is too slow: %.1fs" % elapsed


# --------------------------------------------------------------------------- #
#  Equations (OMML -> LaTeX) and images
# --------------------------------------------------------------------------- #
_M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def _mrun(text):
    return "<m:r><m:t>%s</m:t></m:r>" % text


def _latex(inner):
    from docx.oxml import parse_xml
    element = parse_xml("<m:oMath %s>%s</m:oMath>" % (_M, inner))
    return w2w.OmmlConverter().convert(element)


def test_omml_fraction_always_braces():
    assert _latex("<m:f><m:num>%s</m:num><m:den>%s</m:den></m:f>"
                  % (_mrun("a"), _mrun("b"))) == r"\frac{a}{b}"


def test_omml_scripts():
    assert _latex("<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>"
                  % (_mrun("x"), _mrun("2"))) == "x^2"
    assert _latex("<m:sSubSup><m:e>%s</m:e><m:sub>%s</m:sub>"
                  "<m:sup>%s</m:sup></m:sSubSup>"
                  % (_mrun("a"), _mrun("i"), _mrun("n"))) == "a_i^n"


def test_omml_radical_with_degree():
    body = ("<m:rad><m:deg>%s</m:deg><m:e>%s</m:e></m:rad>"
            % (_mrun("3"), _mrun("x")))
    assert _latex(body) == r"\sqrt[3]{x}"


def test_omml_nary_limits():
    body = ('<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr>'
            "<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
            % (_mrun("i=1"), _mrun("n"), _mrun("x")))
    assert _latex(body) == r"\sum_{i=1}^n x"


def test_omml_delimiters_and_matrix():
    matrix = ("<m:m><m:mr><m:e>%s</m:e><m:e>%s</m:e></m:mr>"
              "<m:mr><m:e>%s</m:e><m:e>%s</m:e></m:mr></m:m>"
              % (_mrun("1"), _mrun("2"), _mrun("3"), _mrun("4")))
    out = _latex("<m:d><m:e>%s</m:e></m:d>" % matrix)
    assert out.startswith(r"\left(") and out.endswith(r"\right)")
    assert r"\begin{matrix} 1 & 2 \\ 3 & 4 \end{matrix}" in out


def test_omml_delimiter_without_e_wrapper():
    """Word can omit m:e; the group must still keep its content."""
    out = _latex("<m:d><m:m><m:mr><m:e>%s</m:e></m:mr></m:m></m:d>"
                 % _mrun("7"))
    assert "7" in out


def test_omml_greek_and_operators():
    assert _latex(_mrun("\u03b1\u2264\u03b2")).replace(" ", "") == r"\alpha\leq\beta"


def test_omml_latex_specials_are_escaped():
    assert "%" not in _latex(_mrun("50%")).replace(r"\%", "")


def test_omml_rtl_text_is_wrapped():
    stats = {}
    out = w2w._math_text("\u0698\u0645\u0627\u0631\u06d5", stats=stats)
    assert out.startswith(r"\text{") and stats["math_rtl"] == 1


def test_omml_unknown_element_keeps_text():
    assert "z" in _latex("<m:unknownThing>%s</m:unknownThing>" % _mrun("z"))


def test_image_caption_attaches_to_preceding_image():
    blocks = [w2w.Block(kind="para",
                        text="[[%s:a.png|thumb|300px|]]" % w2w.FILE_NS_CKB)]
    assert w2w._attach_image_caption(blocks, "\u0648\u06ce\u0646\u06d5\u06cc \u0661")
    assert blocks[0].text.endswith("|\u0648\u06ce\u0646\u06d5\u06cc \u0661]]")


def test_image_caption_ignores_normal_paragraph():
    blocks = [w2w.Block(kind="para", text="\u062f\u06d5\u0642")]
    assert not w2w._attach_image_caption(blocks, "\u0646\u0627\u0648\u0646\u06cc\u0634\u0627\u0646")
