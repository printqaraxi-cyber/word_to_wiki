#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
word_to_wiki.py
===============

Convert academic Microsoft Word documents (``.docx``) into standard Wikipedia
wikitext, with first-class support for the Kurdish Sorani Wikipedia
(``ckb.wikipedia.org``).

Main features
-------------
* **Headings** - Word ``Heading 1..6`` styles *and* ``w:outlineLvl`` are mapped
  to ``== ... ==`` / ``=== ... ===`` ... (Heading 1 -> level 2, because level 1
  is reserved for the page title on Wikipedia).
* **Inline formatting** - bold -> ``'''bold'''``, italic -> ``''italic''``,
  underline -> ``<u>``, superscript/subscript -> ``<sup>``/``<sub>``.
* **Footnotes and endnotes** - extracted from ``word/footnotes.xml`` /
  ``word/endnotes.xml`` (python-docx does not expose them) and converted to
  ``<ref name="...">text</ref>``. Repeated notes reuse the same named ref.
* **Academic citations**
  - Vancouver style: ``[1]``, ``[1,2]``, ``[1-3]`` and superscript numbers.
  - APA style: ``(Smith, 2020)``, ``(Smith & Ali, 2020, p. 15)``,
    ``(Ahmed et al., 2019)``.
  - Reference-manager field codes (Zotero / Mendeley / EndNote ``ADDIN``).
  The bibliography at the end of the paper is parsed first, so a numeric or
  author-year citation is replaced by the *full* reference text.
* **Tables** - full ``{| class="wikitable" ... |}`` output including
  ``colspan`` (``w:gridSpan``), ``rowspan`` (``w:vMerge``), header rows and
  captions.
* **Lists** - multi-level bullet / numbered lists -> ``*``, ``#``, ``**`` ...
* **Hyperlinks, images, page breaks, block quotes** are handled too.
* **References section** - ``== سەرچاوەکان ==`` + ``{{سەرچاوەکان}}`` appended
  automatically.
* **Two-stage output** - always writes a local ``.txt`` for human review, and
  optionally publishes to a wiki page with ``pywikibot``.
* **Large documents** - streaming/element-based parsing, no quadratic string
  concatenation, progress logging, and automatic splitting of pages that
  exceed the MediaWiki article size limit.

Dependencies
------------
    pip install python-docx lxml
    pip install pywikibot        # only needed for --publish

Quick start
-----------
    python word_to_wiki.py -i paper.docx -o paper.txt
    python word_to_wiki.py -i paper.docx --publish --title "بەکارهێنەر:Qaradaghy/تاقیکردنەوە"

Author: built for Qaradaghy (SPU, Sulaymaniyah) - MIT licensed.
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, Iterator, List, Optional, Sequence, Tuple

# --------------------------------------------------------------------------- #
#  Hard dependencies
# --------------------------------------------------------------------------- #
try:
    from docx import Document
    from docx.oxml.ns import qn
    from lxml import etree
except ImportError as exc:  # pragma: no cover - environment problem
    sys.stderr.write(
        "\n[!] پێویستە پاکێجەکان دابمەزرێنیت / Missing dependency: %s\n"
        "    pip install python-docx lxml\n\n" % exc
    )
    raise SystemExit(2)


LOG = logging.getLogger("word_to_wiki")

# MediaWiki refuses to save pages larger than 2 MiB of wikitext.
MAX_PAGE_BYTES = 2_000_000

# The legacy VML namespace is not registered by python-docx, so it is spelled out.
VML_NS = "urn:schemas-microsoft-com:vml"
VML_IMAGEDATA = "{%s}imagedata" % VML_NS

# Default Kurdish Sorani strings.
REF_SECTION_TITLE = "سەرچاوەکان"
REF_TEMPLATE = "{{سەرچاوەکان}}"
FILE_NS_CKB = "پەڕگە"


# --------------------------------------------------------------------------- #
#  Small text helpers
# --------------------------------------------------------------------------- #
_ARABIC_INDIC = "٠١٢٣٤٥٦٧٨٩"
_EXT_ARABIC_INDIC = "۰۱۲۳۴۵۶۷۸۹"
_DIGIT_MAP = {ord(c): str(i) for i, c in enumerate(_ARABIC_INDIC)}
_DIGIT_MAP.update({ord(c): str(i) for i, c in enumerate(_EXT_ARABIC_INDIC)})

# Unify the many Unicode variants used for Kurdish/Arabic letters so that
# heading detection works no matter which keyboard produced the file.
_CKB_NORMALISE = {
    ord("ي"): "ی", ord("ﻱ"): "ی", ord("ى"): "ی",
    ord("ك"): "ک", ord("ﻙ"): "ک",
    ord("ه‌"[0]): "ه",           # HEH (kept, the ZWNJ is stripped separately)
    ord("\u200c"): "",           # ZWNJ
    ord("\u200f"): "", ord("\u200e"): "",   # RLM / LRM
    ord("\u064a"): "ی",
}


def to_ascii_digits(text: str) -> str:
    """Convert Arabic-Indic digits to ASCII digits."""
    return text.translate(_DIGIT_MAP)


def normalise_ckb(text: str) -> str:
    """Normalise Kurdish/Arabic letter variants and whitespace for matching."""
    text = text.translate(_CKB_NORMALISE)
    text = text.replace("ە", "ه")
    return collapse_space(text).lower()


def collapse_space(text: str) -> str:
    """Collapse every run of whitespace into a single space and strip."""
    return re.sub(r"[ \t\r\f\v\u00a0]+", " ", text).strip()


def strip_wiki_markup(text: str) -> str:
    """Rough plain-text version of a wikitext snippet (used for ref keys)."""
    text = re.sub(r"</?[^>]+>", "", text)
    text = text.replace("'''", "").replace("''", "")
    return collapse_space(text)


def sanitise_ref_name(base: str, index: int) -> str:
    """Build a safe (ASCII) ``<ref name="...">`` identifier."""
    base = re.sub(r"[^A-Za-z0-9_-]", "", base) or "ref"
    return "%s%d" % (base, index)


# --------------------------------------------------------------------------- #
#  Wikitext escaping
# --------------------------------------------------------------------------- #
_ENTITY_RE = re.compile(r"&(?=[#A-Za-z]\w{0,8};)")
_APOS_RE = re.compile(r"'{2,}")
_LINE_START_UNSAFE = ("*", "#", ":", ";", "=", "|", "!", " ")


def escape_inline(text: str) -> str:
    """Escape characters that would otherwise be interpreted as wikitext."""
    if not text:
        return ""
    text = _ENTITY_RE.sub("&amp;", text)
    text = text.replace("<", "&lt;").replace(">", "&gt;")
    text = _APOS_RE.sub(lambda m: "&#39;" * len(m.group(0)), text)
    text = text.replace("[[", "&#91;&#91;").replace("]]", "&#93;&#93;")
    text = text.replace("{{", "&#123;&#123;").replace("}}", "&#125;&#125;")
    text = text.replace("~~~~", "&#126;&#126;&#126;&#126;")
    return text


def escape_line_start(line: str) -> str:
    """Prefix ``<nowiki/>`` when a paragraph accidentally starts with markup."""
    if not line:
        return line
    if line.startswith("----") or line[0] in _LINE_START_UNSAFE:
        return "<nowiki/>" + line.lstrip(" ")
    return line


def escape_cell(text: str) -> str:
    """Escape a pipe character so it cannot break a wikitable row."""
    return text.replace("|", "&#124;")


# --------------------------------------------------------------------------- #
#  Tokens produced by the inline parser
# --------------------------------------------------------------------------- #
@dataclass
class Token:
    """A styled piece of inline content."""

    text: str = ""
    bold: bool = False
    italic: bool = False
    underline: bool = False
    sup: bool = False
    sub: bool = False
    raw: bool = False        # already wikitext -> never escaped / never styled

    @property
    def style(self) -> Tuple[bool, bool, bool, bool, bool]:
        return (self.bold, self.italic, self.underline, self.sup, self.sub)


def apply_style(text: str, style: Tuple[bool, bool, bool, bool, bool]) -> str:
    """Wrap ``text`` with the wikitext/HTML markup described by ``style``."""
    if not any(style):
        return text
    bold, italic, underline, sup, sub = style
    core = text.strip()
    if not core:
        return text
    lead = text[: len(text) - len(text.lstrip())]
    trail = text[len(text.rstrip()):]
    if bold and italic:
        core = "'''''%s'''''" % core
    elif bold:
        core = "'''%s'''" % core
    elif italic:
        core = "''%s''" % core
    if underline:
        core = "<u>%s</u>" % core
    if sup:
        core = "<sup>%s</sup>" % core
    elif sub:
        core = "<sub>%s</sub>" % core
    return lead + core + trail


def render_tokens(tokens: Sequence[Token]) -> str:
    """Merge adjacent tokens that share a style and render them to wikitext."""
    out: List[str] = []
    buf: List[str] = []
    style: Optional[Tuple[bool, bool, bool, bool, bool]] = None

    def flush() -> None:
        nonlocal buf, style
        if buf:
            out.append(apply_style("".join(buf), style or (False,) * 5))
        buf = []
        style = None

    for tok in tokens:
        if tok.raw:
            flush()
            out.append(tok.text)
            continue
        if not tok.text:
            continue
        if style is None or tok.style == style:
            style = tok.style
            buf.append(tok.text)
        else:
            flush()
            style = tok.style
            buf.append(tok.text)
    flush()
    return "".join(out)


# --------------------------------------------------------------------------- #
#  Reference registry (named refs + de-duplication)
# --------------------------------------------------------------------------- #
class RefRegistry:
    """Create ``<ref>`` tags, reusing a named ref when the text repeats."""

    def __init__(self) -> None:
        self._by_text: Dict[str, str] = {}
        self._used_names: set = set()
        self._counter = 0
        self.total = 0
        self.reused = 0

    def tag(self, text: str, prefix: str = "n") -> str:
        """Return a ``<ref>`` (first use) or ``<ref name=".." />`` (reuse).

        De-duplication is done on the *rendered text*, so the very same source
        cited once as ``[1]`` and once as ``(Ahmed, 2019)`` shares one ref.
        """
        body = collapse_space(text)
        if not body:
            return ""
        lookup = normalise_ckb(strip_wiki_markup(body))
        if lookup in self._by_text:
            self.reused += 1
            return '<ref name="%s" />' % self._by_text[lookup]
        self._counter += 1
        name = sanitise_ref_name(prefix, self._counter)
        while name in self._used_names:
            self._counter += 1
            name = sanitise_ref_name(prefix, self._counter)
        self._used_names.add(name)
        self._by_text[lookup] = name
        self.total += 1
        return '<ref name="%s">%s</ref>' % (name, body)


# --------------------------------------------------------------------------- #
#  DOCX package access (the parts python-docx does not expose)
# --------------------------------------------------------------------------- #
class DocxPackage:
    """Thin wrapper giving raw access to every XML part of a .docx file."""

    def __init__(self, path: Path) -> None:
        self.path = Path(path)
        self._validate()
        try:
            self.document = Document(str(self.path))
        except Exception as exc:  # corrupted / not a real docx
            raise DocxError(
                "نەتوانرا فایلی Word بکرێتەوە (لەوانەیە تێکچووبێت): %s" % exc
            ) from exc
        self._parts: Dict[str, bytes] = {}
        try:
            with zipfile.ZipFile(str(self.path)) as zf:
                self._names = zf.namelist()
                for name in (
                    "word/footnotes.xml",
                    "word/endnotes.xml",
                    "word/styles.xml",
                    "word/numbering.xml",
                    "word/_rels/document.xml.rels",
                    "word/_rels/footnotes.xml.rels",
                    "word/_rels/endnotes.xml.rels",
                ):
                    if name in self._names:
                        self._parts[name] = zf.read(name)
        except zipfile.BadZipFile as exc:
            raise DocxError("فایلەکە فایلێکی .docx ی دروست نییە: %s" % exc) from exc

    # -- validation -------------------------------------------------------- #
    def _validate(self) -> None:
        if not self.path.exists():
            raise DocxError("فایل نەدۆزرایەوە: %s" % self.path)
        if not self.path.is_file():
            raise DocxError("ئەمە فایل نییە: %s" % self.path)
        if self.path.suffix.lower() == ".doc":
            raise DocxError(
                "فۆرماتی کۆنی .doc پشتگیری ناکرێت. سەرەتا بیگۆڕە بۆ .docx "
                "(Word: Save As -> .docx، یان: libreoffice --convert-to docx file.doc)"
            )
        if self.path.suffix.lower() not in (".docx", ".docm"):
            raise DocxError("پێویستە فایلەکە .docx بێت، نەک %s" % self.path.suffix)
        if self.path.stat().st_size == 0:
            raise DocxError("فایلەکە بەتاڵە: %s" % self.path)

    # -- parts ------------------------------------------------------------- #
    def xml(self, part_name: str) -> Optional[etree._Element]:
        blob = self._parts.get(part_name)
        if not blob:
            return None
        try:
            return etree.fromstring(blob)
        except etree.XMLSyntaxError as exc:
            LOG.warning("بەشی %s تێکچووە و پشتگوێ خرا (%s)", part_name, exc)
            return None

    def rels(self, part_name: str) -> Dict[str, Tuple[str, bool]]:
        """Return ``{rId: (target, is_external)}`` for a relationships part."""
        root = self.xml(part_name)
        result: Dict[str, Tuple[str, bool]] = {}
        if root is None:
            return result
        for rel in root:
            rid = rel.get("Id")
            target = rel.get("Target") or ""
            external = (rel.get("TargetMode") or "").lower() == "external"
            if rid:
                result[rid] = (target, external)
        return result

    def media_names(self) -> List[str]:
        return [n for n in self._names if n.startswith("word/media/")]

    def extract_media(self, dest: Path) -> List[Path]:
        """Extract every embedded image to ``dest``; returns written paths."""
        written: List[Path] = []
        names = self.media_names()
        if not names:
            return written
        dest.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(str(self.path)) as zf:
            for name in names:
                out = dest / Path(name).name
                out.write_bytes(zf.read(name))
                written.append(out)
        return written


class DocxError(Exception):
    """Raised for any problem with the source document."""


# --------------------------------------------------------------------------- #
#  Styles + numbering indexes
# --------------------------------------------------------------------------- #
_HEADING_NAME_RE = re.compile(
    r"^(?:heading|titre|título|titolo|überschrift|заголовок|başlık|"
    r"عنوان|سەردێڕ|رأس)\s*[- ]?\s*([1-9])$",
    re.IGNORECASE,
)
_HEADING_ID_RE = re.compile(r"^heading\s*([1-9])$", re.IGNORECASE)


_LIST_STYLE_RE = re.compile(r"^list\s*(bullet|number|paragraph)?\s*(\d)?$", re.I)


class StyleIndex:
    """Maps ``styleId`` -> style name, heading level and list/numbering data."""

    def __init__(self, package: DocxPackage) -> None:
        self.names: Dict[str, str] = {}
        self.based_on: Dict[str, str] = {}
        self.style_num: Dict[str, Tuple[Optional[str], Optional[int]]] = {}
        root = package.xml("word/styles.xml")
        if root is None:
            return
        for style in root.findall(qn("w:style")):
            sid = style.get(qn("w:styleId"))
            if not sid:
                continue
            name_el = style.find(qn("w:name"))
            self.names[sid] = (name_el.get(qn("w:val"))
                               if name_el is not None else sid) or sid
            based = style.find(qn("w:basedOn"))
            if based is not None and based.get(qn("w:val")):
                self.based_on[sid] = based.get(qn("w:val"))
            ppr = style.find(qn("w:pPr"))
            if ppr is None:
                continue
            num_pr = ppr.find(qn("w:numPr"))
            if num_pr is None:
                continue
            num_id_el = num_pr.find(qn("w:numId"))
            ilvl_el = num_pr.find(qn("w:ilvl"))
            num_id = num_id_el.get(qn("w:val")) if num_id_el is not None else None
            ilvl = None
            if ilvl_el is not None:
                try:
                    ilvl = int(ilvl_el.get(qn("w:val"), "0"))
                except (TypeError, ValueError):
                    ilvl = None
            self.style_num[sid] = (num_id, ilvl)

    def numbering_of(self, style_id: Optional[str]
                     ) -> Optional[Tuple[Optional[str], Optional[int]]]:
        """Follow the ``basedOn`` chain looking for a ``w:numPr`` definition."""
        seen: set = set()
        current = style_id
        while current and current not in seen:
            seen.add(current)
            if current in self.style_num:
                return self.style_num[current]
            current = self.based_on.get(current)
        return None

    def list_kind(self, style_id: Optional[str]) -> Optional[Tuple[bool, int]]:
        """Recognise built-in ``List Bullet 2`` / ``List Number 3`` styles."""
        name = collapse_space(self.name_of(style_id))
        match = _LIST_STYLE_RE.match(name)
        if not match:
            return None
        kind = (match.group(1) or "").lower()
        level = int(match.group(2)) - 1 if match.group(2) else 0
        if kind == "paragraph":
            return None      # plain indented text unless it carries a numPr
        return (kind == "number", max(0, level))

    def name_of(self, style_id: Optional[str]) -> str:
        if not style_id:
            return ""
        return self.names.get(style_id, style_id)

    def heading_level(self, style_id: Optional[str]) -> Optional[int]:
        """Return 1..9 when the style is a heading style, else ``None``."""
        if not style_id:
            return None
        match = _HEADING_ID_RE.match(style_id.replace(" ", ""))
        if match:
            return int(match.group(1))
        name = self.name_of(style_id)
        match = _HEADING_NAME_RE.match(collapse_space(name))
        if match:
            return int(match.group(1))
        return None

    def is_toc(self, style_id: Optional[str]) -> bool:
        name = collapse_space(self.name_of(style_id)).lower()
        return bool(re.match(r"^toc\s*\d?$", name) or name in ("toc heading",))

    def is_caption(self, style_id: Optional[str]) -> bool:
        return collapse_space(self.name_of(style_id)).lower() in ("caption", "شرح")

    def is_quote(self, style_id: Optional[str]) -> bool:
        name = collapse_space(self.name_of(style_id)).lower()
        return "quote" in name and "char" not in name


class NumberingIndex:
    """Resolves ``numId``/``ilvl`` to bullet vs. ordered list."""

    def __init__(self, package: DocxPackage) -> None:
        self._num_to_abstract: Dict[str, str] = {}
        self._abstract_fmt: Dict[str, Dict[int, str]] = {}
        root = package.xml("word/numbering.xml")
        if root is None:
            return
        for abstract in root.findall(qn("w:abstractNum")):
            aid = abstract.get(qn("w:abstractNumId"))
            levels: Dict[int, str] = {}
            for lvl in abstract.findall(qn("w:lvl")):
                try:
                    ilvl = int(lvl.get(qn("w:ilvl"), "0"))
                except (TypeError, ValueError):
                    continue
                fmt_el = lvl.find(qn("w:numFmt"))
                levels[ilvl] = (fmt_el.get(qn("w:val")) if fmt_el is not None else "decimal")
            if aid:
                self._abstract_fmt[aid] = levels
        for num in root.findall(qn("w:num")):
            nid = num.get(qn("w:numId"))
            abstract_el = num.find(qn("w:abstractNumId"))
            if nid and abstract_el is not None:
                self._num_to_abstract[nid] = abstract_el.get(qn("w:val")) or ""

    def known(self, num_id: Optional[str]) -> bool:
        """``True`` when numbering.xml really describes this ``numId``."""
        aid = self._num_to_abstract.get(num_id or "")
        return bool(aid) and bool(self._abstract_fmt.get(aid))

    def is_ordered(self, num_id: Optional[str], ilvl: int) -> bool:
        """``True`` -> numbered list (``#``), ``False`` -> bullet list (``*``)."""
        aid = self._num_to_abstract.get(num_id or "")
        fmt = self._abstract_fmt.get(aid or "", {}).get(ilvl, "")
        if not fmt:
            return False
        return fmt.lower() not in ("bullet", "none")


# --------------------------------------------------------------------------- #
#  Bibliography (reference list at the end of the paper)
# --------------------------------------------------------------------------- #
_REF_HEADING_WORDS = [
    "references", "reference", "bibliography", "works cited", "citations",
    "source", "sources", "literature cited", "کاynakça", "kaynakca",
    "سەرچاوەکان", "سەرچاوه‌کان", "سەرچاوە", "سه‌رچاوه‌کان", "لیستی سەرچاوەکان",
    "پەراوێز", "پەراوێزەکان", "ژێدەرەکان", "چاوکانی", "çavkanî", "cavkani",
    "المصادر", "المراجع", "قائمة المراجع", "قائمة المصادر", "مصادر", "مراجع",
]
_REF_HEADING_NORM = {normalise_ckb(w) for w in _REF_HEADING_WORDS}
_LEADING_NUM_RE = re.compile(r"^\s*[\[\(]?\s*(\d{1,3})\s*[\]\)\.\-–—:]\s*")
_YEAR_RE = re.compile(r"(?:19|20)\d{2}")


@dataclass
class Bibliography:
    """The parsed reference list, indexed by number and by author/year."""

    by_number: Dict[int, str] = field(default_factory=dict)
    entries: List[str] = field(default_factory=list)
    skip_indices: set = field(default_factory=set)
    heading_found: bool = False

    def find_author_year(self, citation_body: str) -> Optional[str]:
        """Match ``Smith, 2020`` against a full bibliography entry."""
        norm_cit = normalise_ckb(to_ascii_digits(citation_body))
        years = _YEAR_RE.findall(norm_cit)
        if not years:
            return None
        year = years[0]
        # First "word" of the citation is normally the leading author surname.
        head = re.split(r"[,،;&]| et al| و ", norm_cit)[0].strip()
        head = re.sub(r"^(see|بڕوانە|ببینە)\s+", "", head).strip()
        if len(head) < 3:
            return None
        for entry in self.entries:
            norm_entry = normalise_ckb(to_ascii_digits(entry))
            if year in norm_entry and head in norm_entry:
                return entry
        return None


def _plain_text(element: etree._Element) -> str:
    """Concatenate every ``w:t`` inside an element."""
    parts = [node.text or "" for node in element.iter(qn("w:t"))]
    return collapse_space("".join(parts))


def _pstyle_of(paragraph: etree._Element) -> Optional[str]:
    ppr = paragraph.find(qn("w:pPr"))
    if ppr is None:
        return None
    pstyle = ppr.find(qn("w:pStyle"))
    return pstyle.get(qn("w:val")) if pstyle is not None else None


def _outline_level(paragraph: etree._Element) -> Optional[int]:
    ppr = paragraph.find(qn("w:pPr"))
    if ppr is None:
        return None
    outline = ppr.find(qn("w:outlineLvl"))
    if outline is None:
        return None
    try:
        value = int(outline.get(qn("w:val"), ""))
    except (TypeError, ValueError):
        return None
    return value + 1 if 0 <= value <= 8 else None


def detect_bibliography(body: etree._Element, styles: StyleIndex) -> Bibliography:
    """Locate the reference list and return its entries (also marks it to skip)."""
    biblio = Bibliography()
    children = list(body)
    start = -1
    start_level = 2

    for idx, child in enumerate(children):
        if child.tag != qn("w:p"):
            continue
        text = _plain_text(child)
        if not text or len(text) > 60:
            continue
        level = styles.heading_level(_pstyle_of(child)) or _outline_level(child)
        norm = normalise_ckb(re.sub(r"^[\d\.\s\-]*", "", text)).rstrip(":.")
        if norm in _REF_HEADING_NORM:
            # A heading style is a strong signal; a short bold/standalone line
            # with an exact match is accepted as well.
            start = idx
            start_level = level or 2
            biblio.heading_found = bool(level)
            break

    if start < 0:
        return biblio

    biblio.skip_indices.add(start)
    auto_number = 0
    for offset, child in enumerate(children[start + 1:], start=start + 1):
        if child.tag == qn("w:tbl"):
            break
        if child.tag != qn("w:p"):
            continue
        level = styles.heading_level(_pstyle_of(child)) or _outline_level(child)
        if level and level <= start_level:
            break  # a new section started -> bibliography finished
        text = _plain_text(child)
        biblio.skip_indices.add(offset)
        if not text:
            continue
        # Match on an ASCII-digit copy (offsets stay valid) but keep the
        # original wording, so ٢٠٢١ is not rewritten as 2021.
        match = _LEADING_NUM_RE.match(to_ascii_digits(text))
        if match:
            number = int(match.group(1))
            entry = text[match.end():].strip()
        else:
            auto_number += 1
            number = auto_number
            entry = text
        if not entry:
            continue
        biblio.by_number.setdefault(number, entry)
        biblio.entries.append(entry)
        auto_number = max(auto_number, number)

    LOG.info("لیستی سەرچاوەکان دۆزرایەوە: %d ئایتم", len(biblio.entries))
    return biblio


# --------------------------------------------------------------------------- #
#  Citation rules (Vancouver + APA + reference-manager fields)
# --------------------------------------------------------------------------- #
_NUMERIC_CITE_RE = re.compile(r"\[\s*(\d{1,3}(?:\s*[,،;\-–—]\s*\d{1,3})*)\s*\]")
_SUP_NUMERIC_RE = re.compile(r"^\s*\d{1,3}(?:\s*[,،;\-–—]\s*\d{1,3})*\s*$")
_APA_RE = re.compile(
    r"\((?P<body>[^()\n]{3,240}?(?:19|20)\d{2}[a-z]?"
    r"(?:\s*[,،;]\s*(?:pp?\.|p\s|ص\.?|ل\.?|لاپەڕە)\s*[\d\-–—,\s]+)?)\)"
)
_APA_AUTHOR_RE = re.compile(r"[^\W\d_]{2,}", re.UNICODE)


def expand_number_list(body: str) -> List[int]:
    """``"1,3-5"`` -> ``[1, 3, 4, 5]``."""
    numbers: List[int] = []
    body = to_ascii_digits(body)
    for chunk in re.split(r"[,،;]", body):
        chunk = chunk.strip()
        if not chunk:
            continue
        range_match = re.match(r"^(\d{1,3})\s*[\-–—]\s*(\d{1,3})$", chunk)
        if range_match:
            first, last = int(range_match.group(1)), int(range_match.group(2))
            if 0 < first <= last <= first + 200:
                numbers.extend(range(first, last + 1))
            continue
        if chunk.isdigit():
            numbers.append(int(chunk))
    return numbers


def looks_like_apa(body: str) -> bool:
    """Heuristic filter so ``(2020)`` or ``(see Figure 3)`` are not converted.

    A real APA parenthetical is short and holds an author before the year,
    normally separated by a comma or an ampersand. Long free text inside
    brackets that merely happens to contain a year is left untouched.
    """
    body = collapse_space(to_ascii_digits(body))
    if len(body) < 6:
        return False
    year_match = _YEAR_RE.search(body)
    if not year_match:
        return False
    before = body[: year_match.start()]
    authors = _APA_AUTHOR_RE.findall(before)
    if not authors or max(len(a) for a in authors) < 2:
        return False
    words = before.split()
    if len(words) > 8:               # that is a sentence, not a citation
        return False
    has_separator = bool(re.search(r"[,،;&]|\bet al\b|\bو\b", before))
    return has_separator or len(words) <= 3


class CitationConverter:
    """Turns citation strings inside a token stream into ``<ref>`` tags."""

    def __init__(
        self,
        biblio: Bibliography,
        registry: RefRegistry,
        numeric: bool = True,
        apa: bool = True,
    ) -> None:
        self.biblio = biblio
        self.registry = registry
        self.numeric = numeric
        self.apa = apa
        self.numeric_hits = 0
        self.apa_hits = 0
        self.unresolved: set = set()

    # -- public ------------------------------------------------------------ #
    def convert(self, tokens: Sequence[Token]) -> List[Token]:
        """Return a new token list with citations replaced by raw ref tokens."""
        out: List[Token] = []
        for tok in tokens:
            if tok.raw or not tok.text:
                out.append(tok)
                continue
            if tok.sup and self.numeric and _SUP_NUMERIC_RE.match(tok.text):
                ref = self._numeric_refs(tok.text)
                if ref:
                    out.append(Token(text=ref, raw=True))
                    continue
            pieces = self._split_text(tok)
            out.extend(pieces)
        return out

    # -- internals --------------------------------------------------------- #
    def _split_text(self, tok: Token) -> List[Token]:
        parts: List[Token] = [tok]
        if self.numeric:
            parts = self._apply(parts, _NUMERIC_CITE_RE, self._numeric_replacement)
        if self.apa:
            parts = self._apply(parts, _APA_RE, self._apa_replacement)
        return parts

    @staticmethod
    def _clone(tok: Token, text: str) -> Token:
        return Token(
            text=text,
            bold=tok.bold,
            italic=tok.italic,
            underline=tok.underline,
            sup=tok.sup,
            sub=tok.sub,
        )

    def _apply(self, tokens: List[Token], pattern, replacer) -> List[Token]:
        """Run ``pattern`` over each token, replacing matches with ref tokens.

        Matching happens on a copy where Arabic-Indic digits (٠١٢…) are mapped
        to ASCII. That mapping is character-for-character, so every offset is
        still valid for the original text and Kurdish documents that use
        ٢٠١٩ or [٣] are handled exactly like Latin ones.
        """
        result: List[Token] = []
        for tok in tokens:
            if tok.raw or not tok.text:
                result.append(tok)
                continue
            haystack = to_ascii_digits(tok.text)
            cursor = 0
            for match in pattern.finditer(haystack):
                replacement = replacer(match, tok.text)
                if replacement is None:
                    continue
                if match.start() > cursor:
                    result.append(self._clone(tok, tok.text[cursor:match.start()]))
                result.append(Token(text=replacement, raw=True))
                cursor = match.end()
            if cursor < len(tok.text):
                result.append(self._clone(tok, tok.text[cursor:]))
        return result

    def _numeric_replacement(self, match: "re.Match",
                             original: str) -> Optional[str]:
        return self._numeric_refs(match.group(1))

    def _numeric_refs(self, body: str) -> Optional[str]:
        numbers = expand_number_list(body)
        if not numbers:
            return None
        tags: List[str] = []
        for number in numbers:
            entry = self.biblio.by_number.get(number)
            if not entry:
                self.unresolved.add(number)
                return None  # keep the original text - a bare number helps nobody
            tags.append(self.registry.tag(escape_inline(entry), prefix="r"))
        self.numeric_hits += len(tags)
        return "".join(tags)

    def _apa_replacement(self, match: "re.Match",
                         original: str) -> Optional[str]:
        body = collapse_space(match.group("body"))
        if not looks_like_apa(body):
            return None
        # Show the author/year exactly as the author typed it when no full
        # bibliography entry could be matched.
        shown = collapse_space(original[match.start("body"):match.end("body")])
        entry = self.biblio.find_author_year(body)
        text = entry if entry else shown
        self.apa_hits += 1
        return self.registry.tag(escape_inline(text), prefix="a")


# --------------------------------------------------------------------------- #
#  Office Math (OMML) -> LaTeX, and drawing namespaces
# --------------------------------------------------------------------------- #
_MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_OLE_NS = "urn:schemas-microsoft-com:office:office"
_OLE_OBJECT = "{%s}OLEObject" % _OLE_NS
_MATH_T = "{%s}t" % _MATH_NS
_EMU_PER_INCH = 914400.0

# Characters that mean something special to LaTeX and must be neutralised.
_LATEX_ESCAPES = {
    "\\": "\\backslash ", "{": "\\{", "}": "\\}", "$": "\\$", "&": "\\&",
    "#": "\\#", "%": "\\%", "_": "\\_", "^": "\\hat{ }", "~": "\\sim ",
}

_MATH_SYMBOLS = {
    "\u03b1": "\\alpha", "\u03b2": "\\beta", "\u03b3": "\\gamma",
    "\u03b4": "\\delta", "\u03b5": "\\epsilon", "\u03b6": "\\zeta",
    "\u03b7": "\\eta", "\u03b8": "\\theta", "\u03b9": "\\iota",
    "\u03ba": "\\kappa", "\u03bb": "\\lambda", "\u03bc": "\\mu",
    "\u03bd": "\\nu", "\u03be": "\\xi", "\u03c0": "\\pi", "\u03c1": "\\rho",
    "\u03c3": "\\sigma", "\u03c4": "\\tau", "\u03c5": "\\upsilon",
    "\u03c6": "\\phi", "\u03c7": "\\chi", "\u03c8": "\\psi",
    "\u03c9": "\\omega", "\u0393": "\\Gamma", "\u0394": "\\Delta",
    "\u0398": "\\Theta", "\u039b": "\\Lambda", "\u039e": "\\Xi",
    "\u03a0": "\\Pi", "\u03a3": "\\Sigma", "\u03a6": "\\Phi",
    "\u03a8": "\\Psi", "\u03a9": "\\Omega",
    "\u221e": "\\infty", "\u00b1": "\\pm", "\u2213": "\\mp",
    "\u00d7": "\\times", "\u00f7": "\\div", "\u22c5": "\\cdot",
    "\u2264": "\\leq", "\u2265": "\\geq", "\u2260": "\\neq",
    "\u2248": "\\approx", "\u2261": "\\equiv", "\u223c": "\\sim",
    "\u2192": "\\to", "\u2190": "\\leftarrow", "\u21d2": "\\Rightarrow",
    "\u21d4": "\\Leftrightarrow", "\u2208": "\\in", "\u2209": "\\notin",
    "\u2282": "\\subset", "\u2286": "\\subseteq", "\u222a": "\\cup",
    "\u2229": "\\cap", "\u2200": "\\forall", "\u2203": "\\exists",
    "\u2205": "\\emptyset", "\u2202": "\\partial", "\u2207": "\\nabla",
    "\u2220": "\\angle", "\u2225": "\\|", "\u2026": "\\ldots",
    "\u22ef": "\\cdots", "\u22ee": "\\vdots", "\u221d": "\\propto",
    "\u2234": "\\therefore", "\u00b0": "^\\circ", "\u2032": "'",
    "\u211d": "\\mathbb{R}", "\u2115": "\\mathbb{N}", "\u2124": "\\mathbb{Z}",
    "\u211a": "\\mathbb{Q}", "\u2102": "\\mathbb{C}",
    "\u00b2": "^2", "\u00b3": "^3", "\u00b9": "^1",
    "\u00bd": "\\frac{1}{2}", "\u00bc": "\\frac{1}{4}",
    "\u00be": "\\frac{3}{4}", "\u2044": "/", "\u00ac": "\\neg",
    "\u2227": "\\wedge", "\u2228": "\\vee", "\u2295": "\\oplus",
    "\u2297": "\\otimes", "\u22a5": "\\perp", "\u2245": "\\cong",
    "\u226a": "\\ll", "\u226b": "\\gg", "\u2237": "::",
}

_NARY_OPS = {
    "\u2211": "\\sum", "\u220f": "\\prod", "\u2210": "\\coprod",
    "\u222b": "\\int", "\u222c": "\\iint", "\u222d": "\\iiint",
    "\u222e": "\\oint", "\u22c3": "\\bigcup", "\u22c2": "\\bigcap",
    "\u22c0": "\\bigwedge", "\u22c1": "\\bigvee",
}

_ACCENTS = {
    "\u0302": "\\hat", "\u0303": "\\tilde", "\u0304": "\\bar",
    "\u0305": "\\bar", "\u0307": "\\dot", "\u0308": "\\ddot",
    "\u0301": "\\acute", "\u0300": "\\grave", "\u0306": "\\breve",
    "\u030c": "\\check", "\u20d7": "\\vec", "\u20d1": "\\vec",
}

_DELIMS = {
    "(": "(", ")": ")", "[": "[", "]": "]", "{": "\\{", "}": "\\}",
    "|": "|", "\u2016": "\\|", "\u27e8": "\\langle", "\u27e9": "\\rangle",
    "\u230a": "\\lfloor", "\u230b": "\\rfloor", "\u2308": "\\lceil",
    "\u2309": "\\rceil", "": ".",
}

_ARABIC_LETTER_RE = re.compile(r"[\u0600-\u06ff\u0750-\u077f\u08a0-\u08ff]")


def _latex_brace(text: str) -> str:
    """Wrap ``text`` in braces so it can safely follow ``^``, ``_`` or ``\\frac``."""
    text = text.strip()
    if not text:
        return "{}"
    if len(text) == 1 and text not in "\\{}^_&%$#":
        return text
    return "{%s}" % text


def _latex_group(text: str) -> str:
    """Always brace: ``\\frac``, ``\\sqrt`` and friends need real groups."""
    return "{%s}" % text.strip()


def _math_text(text: str, literal: bool = False,
               stats: Optional[Dict[str, int]] = None) -> str:
    """Convert the characters of one math run into LaTeX."""
    if literal:
        return "\\text{%s}" % text.replace("{", "").replace("}", "")
    pieces: List[str] = []
    has_rtl = False
    for char in text:
        if char in _MATH_SYMBOLS:
            pieces.append(_MATH_SYMBOLS[char] + " ")
        elif char in _NARY_OPS:
            pieces.append(_NARY_OPS[char] + " ")
        elif char in _LATEX_ESCAPES:
            pieces.append(_LATEX_ESCAPES[char])
        else:
            if _ARABIC_LETTER_RE.match(char):
                has_rtl = True
            pieces.append(char)
    result = "".join(pieces)
    if has_rtl:
        if stats is not None:
            stats["math_rtl"] = stats.get("math_rtl", 0) + 1
        result = "\\text{%s}" % result
    return result


class OmmlConverter:
    """Translate a Word ``m:oMath`` element into LaTeX.

    Only the constructs Word can actually produce are handled: fractions,
    scripts, radicals, n-ary operators, delimiters, functions, limits,
    accents, bars, group characters, matrices and equation arrays. Anything
    unknown falls through to its children, so no content is ever lost - in the
    worst case the equation degrades to its plain text.
    """

    _FUNCS = frozenset({
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos",
        "arctan", "sinh", "cosh", "tanh", "coth", "log", "ln", "lg", "exp",
        "det", "dim", "gcd", "hom", "ker", "deg", "arg", "max", "min",
        "sup", "inf", "lim",
    })

    def __init__(self, stats: Optional[Dict[str, int]] = None) -> None:
        self.stats = stats if stats is not None else {}

    # -- public ------------------------------------------------------------ #
    def convert(self, element: etree._Element) -> str:
        """Return the LaTeX body (without the ``<math>`` wrapper)."""
        latex = collapse_space(self._seq(element))
        if not latex:
            latex = collapse_space(self.plain_text(element))
        return latex

    def plain_text(self, element: etree._Element) -> str:
        """Fallback: the raw text of every math run."""
        return "".join(node.text or "" for node in element.iter(_MATH_T))

    # -- tree helpers ------------------------------------------------------ #
    @staticmethod
    def _name(element: etree._Element) -> str:
        tag = element.tag
        if not isinstance(tag, str):
            return ""
        return tag.rsplit("}", 1)[-1]

    def _child(self, element: etree._Element,
               name: str) -> Optional[etree._Element]:
        for child in element:
            if self._name(child) == name:
                return child
        return None

    def _children(self, element: etree._Element,
                  name: str) -> List[etree._Element]:
        return [c for c in element if self._name(c) == name]

    def _arg(self, element: etree._Element, name: str) -> str:
        child = self._child(element, name)
        return self._seq(child) if child is not None else ""

    def _val(self, element: etree._Element, prop: str, key: str,
             default: str = "") -> str:
        holder = self._child(element, prop)
        if holder is None:
            return default
        node = self._child(holder, key)
        if node is None:
            return default
        return node.get("{%s}val" % _MATH_NS) or default

    def _flag(self, element: etree._Element, prop: str, key: str) -> bool:
        holder = self._child(element, prop)
        if holder is None:
            return False
        node = self._child(holder, key)
        if node is None:
            return False
        value = (node.get("{%s}val" % _MATH_NS) or "1").lower()
        return value not in ("0", "false", "off", "none")

    # -- dispatch ---------------------------------------------------------- #
    def _seq(self, element: etree._Element) -> str:
        return "".join(self._one(child) for child in element)

    def _one(self, element: etree._Element) -> str:
        name = self._name(element)
        if not name:
            return ""
        handler = getattr(self, "_h_" + name, None)
        if handler is not None:
            return handler(element)
        if name.endswith("Pr"):
            return ""
        return self._seq(element)

    # -- element handlers -------------------------------------------------- #
    def _h_r(self, element: etree._Element) -> str:
        text = "".join(node.text or "" for node in element.iter(_MATH_T))
        if not text:
            return ""
        return _math_text(text, self._flag(element, "rPr", "nor"), self.stats)

    def _h_f(self, element: etree._Element) -> str:
        num = self._arg(element, "num")
        den = self._arg(element, "den")
        kind = self._val(element, "fPr", "type")
        if kind == "lin":
            return "%s/%s" % (_latex_group(num), _latex_group(den))
        if kind == "noBar":
            return "{%s \\atop %s}" % (num, den)
        if kind == "skw":
            return "{}^%s/_%s" % (_latex_group(num), _latex_group(den))
        return "\\frac%s%s" % (_latex_group(num), _latex_group(den))

    def _h_sSup(self, element: etree._Element) -> str:
        return "%s^%s" % (_latex_brace(self._arg(element, "e")),
                          _latex_brace(self._arg(element, "sup")))

    def _h_sSub(self, element: etree._Element) -> str:
        return "%s_%s" % (_latex_brace(self._arg(element, "e")),
                          _latex_brace(self._arg(element, "sub")))

    def _h_sSubSup(self, element: etree._Element) -> str:
        return "%s_%s^%s" % (_latex_brace(self._arg(element, "e")),
                             _latex_brace(self._arg(element, "sub")),
                             _latex_brace(self._arg(element, "sup")))

    def _h_sPre(self, element: etree._Element) -> str:
        return "{}_%s^%s%s" % (_latex_brace(self._arg(element, "sub")),
                               _latex_brace(self._arg(element, "sup")),
                               _latex_brace(self._arg(element, "e")))

    def _h_rad(self, element: etree._Element) -> str:
        body = _latex_group(self._arg(element, "e"))
        if self._flag(element, "radPr", "degHide"):
            return "\\sqrt%s" % body
        degree = self._arg(element, "deg").strip()
        if degree:
            return "\\sqrt[%s]%s" % (degree, body)
        return "\\sqrt%s" % body

    def _h_nary(self, element: etree._Element) -> str:
        symbol = self._val(element, "naryPr", "chr", "\u2211")
        out = _NARY_OPS.get(symbol) or _MATH_SYMBOLS.get(symbol) or "\\sum"
        if not self._flag(element, "naryPr", "subHide"):
            lower = self._arg(element, "sub").strip()
            if lower:
                out += "_%s" % _latex_brace(lower)
        if not self._flag(element, "naryPr", "supHide"):
            upper = self._arg(element, "sup").strip()
            if upper:
                out += "^%s" % _latex_brace(upper)
        body = self._arg(element, "e").strip()
        return ("%s %s" % (out, body)).strip()

    def _h_d(self, element: etree._Element) -> str:
        begin = _DELIMS.get(self._val(element, "dPr", "begChr", "("), "(")
        end = _DELIMS.get(self._val(element, "dPr", "endChr", ")"), ")")
        raw_sep = self._val(element, "dPr", "sepChr", "|")
        separator = _DELIMS.get(raw_sep, raw_sep) or ","
        parts = [self._seq(node).strip()
                 for node in self._children(element, "e")]
        parts = [p for p in parts if p]
        if not parts:
            # Word sometimes omits the m:e wrapper around a bare matrix.
            inner = collapse_space(
                "".join(self._one(node) for node in element
                        if not self._name(node).endswith("Pr")))
            parts = [inner] if inner else []
        body = (" %s " % separator).join(parts) if len(parts) > 1 else \
            (parts[0] if parts else "")
        return "\\left%s %s \\right%s" % (begin, body, end)

    def _h_func(self, element: etree._Element) -> str:
        name = self._arg(element, "fName").strip()
        body = self._arg(element, "e").strip()
        bare = name.lstrip("\\")
        if bare in self._FUNCS:
            name = "\\" + bare
        elif name and not name.startswith("\\"):
            name = "\\operatorname{%s}" % name
        return ("%s %s" % (name, body)).strip()

    def _h_limLow(self, element: etree._Element) -> str:
        base = self._arg(element, "e").strip()
        limit = self._arg(element, "lim").strip()
        bare = base.lstrip("\\")
        if bare in self._FUNCS:
            return "\\%s_%s" % (bare, _latex_brace(limit))
        return "\\underset%s%s" % (_latex_group(limit), _latex_group(base))

    def _h_limUpp(self, element: etree._Element) -> str:
        return "\\overset%s%s" % (
            _latex_group(self._arg(element, "lim")),
            _latex_group(self._arg(element, "e")),
        )

    def _h_acc(self, element: etree._Element) -> str:
        symbol = self._val(element, "accPr", "chr", "\u0302")
        return "%s%s" % (_ACCENTS.get(symbol, "\\hat"),
                         _latex_group(self._arg(element, "e")))

    def _h_bar(self, element: etree._Element) -> str:
        position = self._val(element, "barPr", "pos", "bot")
        command = "\\underline" if position == "bot" else "\\overline"
        return "%s%s" % (command, _latex_group(self._arg(element, "e")))

    def _h_groupChr(self, element: etree._Element) -> str:
        symbol = self._val(element, "groupChrPr", "chr", "\u23df")
        position = self._val(element, "groupChrPr", "pos", "bot")
        top = symbol == "\u23de" or position == "top"
        command = "\\overbrace" if top else "\\underbrace"
        return "%s%s" % (command, _latex_group(self._arg(element, "e")))

    def _h_m(self, element: etree._Element) -> str:
        rows: List[str] = []
        for row in self._children(element, "mr"):
            cells = [self._seq(cell).strip()
                     for cell in self._children(row, "e")]
            rows.append(" & ".join(cells))
        if not rows:
            return ""
        return "\\begin{matrix} %s \\end{matrix}" % " \\\\ ".join(rows)

    def _h_eqArr(self, element: etree._Element) -> str:
        rows = [self._seq(node).strip()
                for node in self._children(element, "e")]
        rows = [row for row in rows if row]
        if len(rows) < 2:
            return rows[0] if rows else ""
        return "\\begin{array}{l} %s \\end{array}" % " \\\\ ".join(rows)

    def _h_box(self, element: etree._Element) -> str:
        return self._arg(element, "e")

    _h_borderBox = _h_box
    _h_phant = _h_box


# --------------------------------------------------------------------------- #
#  Inline parser: runs, fields, footnotes, hyperlinks, images, equations
# --------------------------------------------------------------------------- #
_FIELD_CITATION_RE = re.compile(
    r"ADDIN\s+(?:ZOTERO_ITEM|CSL_CITATION|Mendeley|EN\.CITE|REFMGR)", re.IGNORECASE
)
_PLAIN_CITATION_RE = re.compile(r'"plainCitation"\s*:\s*"((?:[^"\\]|\\.)*)"')


@dataclass
class FieldContext:
    """State of a Word field (``{ ADDIN ... }``) while it is being parsed."""

    instruction: str = ""
    in_result: bool = False
    tokens: List[Token] = field(default_factory=list)


class InlineParser:
    """Converts a ``w:p`` element into a list of :class:`Token` objects."""

    def __init__(
        self,
        rels: Dict[str, Tuple[str, bool]],
        notes: Optional["NoteIndex"] = None,
        registry: Optional[RefRegistry] = None,
        image_mode: str = "comment",
        stats: Optional[Dict[str, int]] = None,
    ) -> None:
        self.rels = rels
        self.notes = notes
        self.registry = registry or RefRegistry()
        self.image_mode = image_mode
        self.stats = stats if stats is not None else {}
        self.omml = OmmlConverter(self.stats)
        self.images: List[Dict[str, str]] = []

    # -- public ------------------------------------------------------------ #
    def parse(self, paragraph: etree._Element) -> List[Token]:
        sinks: List[List[Token]] = [[]]
        fields: List[FieldContext] = []
        self._walk(paragraph, sinks, fields, link=None)
        while len(sinks) > 1:            # unterminated field -> flush safely
            tokens = sinks.pop()
            sinks[-1].extend(tokens)
            if fields:
                fields.pop()
        return sinks[0]

    # -- traversal --------------------------------------------------------- #
    def _walk(
        self,
        element: etree._Element,
        sinks: List[List[Token]],
        fields: List[FieldContext],
        link: Optional[Tuple[str, bool]],
    ) -> None:
        for child in element:
            tag = child.tag
            if tag == qn("w:r"):
                self._run(child, sinks, fields, link)
            elif tag == qn("w:hyperlink"):
                rid = child.get(qn("r:id"))
                anchor = child.get(qn("w:anchor"))
                target = self._resolve_link(rid, anchor)
                inner: List[Token] = []
                sinks.append(inner)
                self._walk(child, sinks, fields, link=target)
                sinks.pop()
                sinks[-1].extend(self._wrap_link(inner, target))
            elif tag in (qn("w:ins"), qn("w:smartTag"), qn("w:sdtContent"),
                         qn("w:moveTo"), qn("w:bdo"), qn("w:dir")):
                self._walk(child, sinks, fields, link)
            elif tag == qn("w:sdt"):
                content = child.find(qn("w:sdtContent"))
                if content is not None:
                    self._walk(content, sinks, fields, link)
            elif tag == qn("w:fldSimple"):
                instruction = child.get(qn("w:instr")) or ""
                fields.append(FieldContext(instruction=instruction, in_result=True))
                sinks.append([])
                self._walk(child, sinks, fields, link)
                tokens = sinks.pop()
                ctx = fields.pop()
                ctx.tokens = tokens
                sinks[-1].extend(self._finish_field(ctx))
            elif tag == qn("m:oMathPara"):
                markup = self._math(child, display=True)
                if markup:
                    sinks[-1].append(Token(text=markup, raw=True))
            elif tag == qn("m:oMath"):
                markup = self._math(child, display=False)
                if markup:
                    sinks[-1].append(Token(text=markup, raw=True))
            elif tag in (qn("w:del"), qn("w:moveFrom"), qn("w:proofErr"),
                         qn("w:bookmarkStart"), qn("w:bookmarkEnd"),
                         qn("w:commentRangeStart"), qn("w:commentRangeEnd"),
                         qn("w:pPr")):
                continue

    def _run(
        self,
        run: etree._Element,
        sinks: List[List[Token]],
        fields: List[FieldContext],
        link: Optional[Tuple[str, bool]],
    ) -> None:
        bold, italic, underline, sup, sub = self._run_style(run)
        for child in run:
            tag = child.tag
            if tag == qn("w:t"):
                text = child.text or ""
                if text:
                    sinks[-1].append(Token(
                        text=escape_inline(text), bold=bold, italic=italic,
                        underline=underline, sup=sup, sub=sub))
            elif tag == qn("w:instrText"):
                if fields:
                    fields[-1].instruction += child.text or ""
            elif tag == qn("w:fldChar"):
                kind = child.get(qn("w:fldCharType"))
                if kind == "begin":
                    fields.append(FieldContext())
                    sinks.append([])
                elif kind == "separate":
                    if fields:
                        fields[-1].in_result = True
                        sinks[-1].clear()
                elif kind == "end" and fields:
                    tokens = sinks.pop()
                    ctx = fields.pop()
                    ctx.tokens = tokens
                    sinks[-1].extend(self._finish_field(ctx))
            elif tag in (qn("w:tab"),):
                sinks[-1].append(Token(text=" "))
            elif tag in (qn("w:br"), qn("w:cr")):
                if child.get(qn("w:type")) == "page":
                    continue
                sinks[-1].append(Token(text="<br />", raw=True))
            elif tag == qn("w:noBreakHyphen"):
                sinks[-1].append(Token(text="-"))
            elif tag == qn("w:softHyphen"):
                continue
            elif tag == qn("w:sym"):
                code = child.get(qn("w:char"))
                if code:
                    try:
                        sinks[-1].append(Token(text=escape_inline(chr(int(code, 16)))))
                    except ValueError:
                        pass
            elif tag == qn("w:footnoteReference"):
                self._note_ref(child, sinks, "footnote")
            elif tag == qn("w:endnoteReference"):
                self._note_ref(child, sinks, "endnote")
            elif tag in (qn("w:drawing"), qn("w:pict"), qn("w:object")):
                markup = self._image(child)
                if markup:
                    sinks[-1].append(Token(text=markup, raw=True))
            elif tag == qn("m:oMathPara"):
                markup = self._math(child, display=True)
                if markup:
                    sinks[-1].append(Token(text=markup, raw=True))
            elif tag == qn("m:oMath"):
                markup = self._math(child, display=False)
                if markup:
                    sinks[-1].append(Token(text=markup, raw=True))

    # -- helpers ----------------------------------------------------------- #
    @staticmethod
    def _run_style(run: etree._Element) -> Tuple[bool, bool, bool, bool, bool]:
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            return (False, False, False, False, False)

        def on(tag: str) -> bool:
            el = rpr.find(qn(tag))
            if el is None:
                return False
            val = (el.get(qn("w:val")) or "true").lower()
            return val not in ("0", "false", "off", "none")

        vert = rpr.find(qn("w:vertAlign"))
        align = vert.get(qn("w:val")) if vert is not None else None
        return (on("w:b") or on("w:bCs"),
                on("w:i") or on("w:iCs"),
                on("w:u"),
                align == "superscript",
                align == "subscript")

    def _note_ref(self, element: etree._Element, sinks: List[List[Token]],
                  kind: str) -> None:
        if self.notes is None:
            return
        note_id = element.get(qn("w:id"))
        text = self.notes.text_for(kind, note_id)
        if not text:
            return
        prefix = "f" if kind == "footnote" else "e"
        tag = self.registry.tag(text, prefix=prefix)
        if tag:
            sinks[-1].append(Token(text=tag, raw=True))
            self.stats["notes"] = self.stats.get("notes", 0) + 1

    def _resolve_link(self, rid: Optional[str],
                      anchor: Optional[str]) -> Optional[Tuple[str, bool]]:
        if rid and rid in self.rels:
            target, external = self.rels[rid]
            if anchor:
                target = "%s#%s" % (target, anchor)
            return (target, external)
        if anchor:
            return ("#" + anchor, False)
        return None

    @staticmethod
    def _wrap_link(tokens: List[Token],
                   target: Optional[Tuple[str, bool]]) -> List[Token]:
        label = render_tokens(tokens)
        if not label.strip():
            return tokens
        if not target:
            return tokens
        url, external = target
        if external and re.match(r"^(https?|ftp)://", url):
            plain = strip_wiki_markup(label)
            url = url.replace(" ", "%20")
            if plain == url:
                return [Token(text=url, raw=True)]
            return [Token(text="[%s %s]" % (url, label), raw=True)]
        if url.startswith("mailto:"):
            return [Token(text="[%s %s]" % (url, label), raw=True)]
        return tokens  # internal bookmark -> keep the plain text

    def _math(self, element: etree._Element, display: bool = False) -> str:
        """Render one OMML element as a MediaWiki ``<math>`` tag."""
        latex = self.omml.convert(element)
        if not latex:
            return ""
        self.stats["math"] = self.stats.get("math", 0) + 1
        if display:
            self.stats["math_block"] = self.stats.get("math_block", 0) + 1
            return '<math display="block">%s</math>' % latex
        return "<math>%s</math>" % latex

    @staticmethod
    def _image_alt(element: etree._Element) -> str:
        """Alt text from ``wp:docPr``/``pic:cNvPr`` - Word's own description."""
        generic = re.compile(
            r"^(picture|image|shape|graphic|diagram|\u0648\u06ce\u0646\u06d5)"
            r"[\s_\-]*\d*$", re.IGNORECASE)
        for tag in ("{%s}docPr" % _WP_NS, "{%s}cNvPr" % _PIC_NS):
            for node in element.iter(tag):
                for attribute in ("descr", "title", "name"):
                    value = collapse_space(node.get(attribute) or "")
                    if value and not generic.match(value):
                        return escape_inline(value)
        return ""

    @staticmethod
    def _image_width(element: etree._Element) -> int:
        """Displayed width in pixels, clamped to something sane for a thumb."""
        for tag in ("{%s}extent" % _WP_NS, "{%s}ext" % _PIC_NS):
            for node in element.iter(tag):
                raw = node.get("cx")
                if raw and raw.isdigit() and int(raw) > 0:
                    pixels = int(round(int(raw) / _EMU_PER_INCH * 96))
                    return max(120, min(600, pixels))
        return 0

    def _image(self, element: etree._Element) -> str:
        if self.image_mode == "ignore":
            return ""

        # An old Equation.3 / MathType object is not a picture at all.
        for ole in element.iter(_OLE_OBJECT):
            prog = ole.get("ProgID") or "Equation"
            if "Equation" in prog or "MathType" in prog:
                self.stats["math_ole"] = self.stats.get("math_ole", 0) + 1
                return ("<!-- \u0647\u0627\u0648\u06a9\u06ce\u0634\u06d5\u06cc"
                        " \u06a9\u06c6\u0646\u06cc OLE (%s) \u0644\u06ce\u0631"
                        "\u06d5 \u0628\u0648\u0648 \u2014 \u0646\u0627\u062a"
                        "\u0648\u0627\u0646\u0631\u06ce\u062a \u062e\u06c6"
                        "\u06a9\u0627\u0631 \u0628\u06af\u06c6\u0631\u062f"
                        "\u0631\u06ce\u062a. \u0644\u06d5 Word \u062f\u0627 "
                        "\u0628\u06d5 Insert > Equation \u062f\u0648\u0648"
                        "\u0628\u0627\u0631\u06d5 \u0628\u06cc\u0646\u0648"
                        "\u0648\u0633\u06d5\u0648\u06d5\u060c \u06cc\u0627\u0646"
                        " \u0644\u06ce\u0631\u06d5 \u0628\u06d5 \u062f\u06d5"
                        "\u0633\u062a\u06cc <math>...</math> \u0628\u0646\u0648"
                        "\u0648\u0633\u06d5. -->" % prog)

        rid = None
        for blip in element.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
            if rid:
                break
        if rid is None:
            for data in element.iter(VML_IMAGEDATA):
                rid = data.get(qn("r:id"))
                if rid:
                    break

        name = "wene"
        if rid and rid in self.rels:
            name = Path(self.rels[rid][0]).name
        alt = self._image_alt(element)
        width = self._image_width(element)

        self.stats["images"] = self.stats.get("images", 0) + 1
        self.images.append({"file": name, "alt": alt,
                            "width": str(width) if width else ""})

        parts = ["%s:%s" % (FILE_NS_CKB, name), "thumb"]
        if width:
            parts.append("%dpx" % width)
        if alt:
            parts.append("alt=%s" % alt)
        parts.append(alt)          # caption; replaced by a Caption paragraph
        link = "[[%s]]" % "|".join(parts)

        if self.image_mode == "link":
            return link
        return ("<!-- \u0648\u06ce\u0646\u06d5 \u0644\u06d5 \u0641\u0627\u06cc"
                "\u0644\u06cc Word: %s \u2014 \u0633\u06d5\u0631\u06d5\u062a"
                "\u0627 \u0628\u06c6 Commons \u0626\u06d5\u067e\u0644\u06c6"
                "\u062f \u0628\u06a9\u0631\u06ce\u062a\u060c \u067e\u0627\u0634"
                "\u0627\u0646 \u0626\u06d5\u0645 \u062f\u06ce\u0695\u06d5 "
                "\u0628\u06a9\u06d5\u0631\u06d5\u0648\u06d5: %s -->"
                % (name, link))

    def _finish_field(self, ctx: FieldContext) -> List[Token]:
        instruction = collapse_space(ctx.instruction)
        text = render_tokens(ctx.tokens).strip()
        if _FIELD_CITATION_RE.search(instruction) or "CITATION" in instruction.upper():
            if not text:
                match = _PLAIN_CITATION_RE.search(ctx.instruction)
                if match:
                    text = escape_inline(collapse_space(
                        match.group(1).encode().decode("unicode_escape", "ignore")))
            if text:
                self.stats["field_citations"] = self.stats.get("field_citations", 0) + 1
                return [Token(text=self.registry.tag(text, prefix="c"), raw=True)]
            return []
        if instruction.upper().startswith("HYPERLINK"):
            match = re.search(r'HYPERLINK\s+"([^"]+)"', instruction, re.IGNORECASE)
            if match and text:
                return [Token(text="[%s %s]" % (match.group(1).replace(" ", "%20"),
                                                text), raw=True)]
        if re.match(r"^(TOC|PAGEREF|INDEX|XE)\b", instruction, re.IGNORECASE):
            return []
        return ctx.tokens


# --------------------------------------------------------------------------- #
#  Footnotes / endnotes
# --------------------------------------------------------------------------- #
class NoteIndex:
    """Extracts footnote and endnote texts and converts them to wikitext."""

    def __init__(self, package: DocxPackage, image_mode: str = "ignore") -> None:
        self.footnotes: Dict[str, str] = {}
        self.endnotes: Dict[str, str] = {}
        self._load(package, "footnote", "word/footnotes.xml",
                   "word/_rels/footnotes.xml.rels", image_mode)
        self._load(package, "endnote", "word/endnotes.xml",
                   "word/_rels/endnotes.xml.rels", image_mode)

    def _load(self, package: DocxPackage, kind: str, part: str, rels_part: str,
              image_mode: str) -> None:
        root = package.xml(part)
        if root is None:
            return
        parser = InlineParser(package.rels(rels_part), notes=None,
                              registry=RefRegistry(), image_mode=image_mode)
        container = self.footnotes if kind == "footnote" else self.endnotes
        tag = qn("w:footnote") if kind == "footnote" else qn("w:endnote")
        for note in root.findall(tag):
            note_type = note.get(qn("w:type"))
            if note_type in ("separator", "continuationSeparator",
                             "continuationNotice"):
                continue
            note_id = note.get(qn("w:id"))
            if note_id is None:
                continue
            chunks: List[str] = []
            for paragraph in note.findall(qn("w:p")):
                text = render_tokens(parser.parse(paragraph)).strip()
                # Word often repeats the note number at the start of the note.
                text = re.sub(r"^[\d\u0660-\u0669]{1,3}[\.\)\-–\s]\s*", "", text)
                if text:
                    chunks.append(text)
            body = collapse_space(" ".join(chunks))
            if body:
                container[note_id] = body
        LOG.info("%s: %d دانە", kind, len(container))

    def text_for(self, kind: str, note_id: Optional[str]) -> str:
        if note_id is None:
            return ""
        source = self.footnotes if kind == "footnote" else self.endnotes
        return source.get(note_id, "")

    @property
    def count(self) -> int:
        return len(self.footnotes) + len(self.endnotes)


# --------------------------------------------------------------------------- #
#  Block model
# --------------------------------------------------------------------------- #
@dataclass
class Block:
    """One rendered block of wikitext plus the metadata needed for layout."""

    kind: str                 # heading | para | list | quote | table | break
    text: str = ""
    level: int = 0            # heading level, or list depth
    ordered: bool = False     # for list items


class TableRenderer:
    """Renders a ``w:tbl`` element as a wikitable, with colspan and rowspan."""

    def __init__(self, parser: InlineParser, citations: CitationConverter,
                 styles: StyleIndex, numbering: NumberingIndex) -> None:
        self.parser = parser
        self.citations = citations
        self.styles = styles
        self.numbering = numbering

    def render(self, tbl: etree._Element, caption: str = "", depth: int = 0) -> str:
        rows = tbl.findall(qn("w:tr"))
        if not rows:
            return ""
        grid = self._build_grid(rows)
        lines: List[str] = ['{| class="wikitable"']
        if caption:
            lines.append("|+ " + escape_cell(caption))
        for row_index, (tr, cells) in enumerate(zip(rows, grid)):
            lines.append("|-")
            header = self._is_header_row(tr, row_index, cells)
            marker = "!" if header else "|"
            for cell in cells:
                attrs: List[str] = []
                if cell["colspan"] > 1:
                    attrs.append('colspan="%d"' % cell["colspan"])
                if cell["rowspan"] > 1:
                    attrs.append('rowspan="%d"' % cell["rowspan"])
                content = self._cell_content(cell["el"], depth)
                if header:
                    content = self._unbold(content)
                prefix = marker + (" " + " ".join(attrs) + " |" if attrs else "")
                if "\n" in content:
                    lines.append(prefix if attrs else marker)
                    lines.append(content)
                else:
                    lines.append("%s %s" % (prefix, content))
        lines.append("|}")
        return "\n".join(lines)

    # -- internals --------------------------------------------------------- #
    @staticmethod
    def _unbold(text: str) -> str:
        """Header cells are bold already, so drop the redundant markup."""
        stripped = text.strip()
        if stripped.startswith("'''") and stripped.endswith("'''") and len(stripped) > 6:
            inner = stripped[3:-3]
            if "'''" not in inner:
                return inner
        return text

    @staticmethod
    def _build_grid(rows: List[etree._Element]) -> List[List[dict]]:
        grid: List[List[dict]] = []
        origins: Dict[int, dict] = {}
        for tr in rows:
            column = 0
            row_cells: List[dict] = []
            for tc in tr.findall(qn("w:tc")):
                tc_pr = tc.find(qn("w:tcPr"))
                span, vmerge = 1, None
                if tc_pr is not None:
                    grid_span = tc_pr.find(qn("w:gridSpan"))
                    if grid_span is not None:
                        try:
                            span = max(1, int(grid_span.get(qn("w:val"), "1")))
                        except ValueError:
                            span = 1
                    merge = tc_pr.find(qn("w:vMerge"))
                    if merge is not None:
                        vmerge = merge.get(qn("w:val")) or "continue"
                if vmerge == "continue":
                    origin = origins.get(column)
                    if origin is not None:
                        origin["rowspan"] += 1
                        column += span
                        continue
                    vmerge = "restart"   # orphan continuation -> treat as new
                cell = {"el": tc, "colspan": span, "rowspan": 1, "col": column}
                if vmerge == "restart":
                    origins[column] = cell
                else:
                    origins.pop(column, None)
                row_cells.append(cell)
                column += span
            grid.append(row_cells)
        return grid

    @staticmethod
    def _is_header_row(tr: etree._Element, index: int, cells: List[dict]) -> bool:
        tr_pr = tr.find(qn("w:trPr"))
        if tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None:
            return True
        if index != 0:
            return False
        bold_cells = 0
        filled_cells = 0
        for cell in cells:
            text = _plain_text(cell["el"])
            if not text:
                continue
            filled_cells += 1
            for run in cell["el"].iter(qn("w:r")):
                rpr = run.find(qn("w:rPr"))
                if rpr is not None and (rpr.find(qn("w:b")) is not None
                                        or rpr.find(qn("w:bCs")) is not None):
                    bold_cells += 1
                    break
        return filled_cells > 0 and bold_cells == filled_cells

    def _cell_content(self, tc: etree._Element, depth: int) -> str:
        parts: List[str] = []
        for child in tc:
            if child.tag == qn("w:p"):
                tokens = self.citations.convert(self.parser.parse(child))
                text = render_tokens(tokens).strip()
                if text:
                    parts.append(escape_cell(text))
            elif child.tag == qn("w:tbl") and depth < 3:
                nested = self.render(child, depth=depth + 1)
                if nested:
                    parts.append("\n" + nested)
        if not parts:
            return ""
        joined = "<br />".join(p for p in parts if not p.startswith("\n"))
        nested_tables = [p for p in parts if p.startswith("\n")]
        return (joined + "".join(nested_tables)).strip()


# --------------------------------------------------------------------------- #
#  Converter configuration + result
# --------------------------------------------------------------------------- #
_IMAGE_ONLY_RE = re.compile(r"^\[\[%s:[^\[\]\n]*\]\]$" % FILE_NS_CKB)


def _attach_image_caption(blocks: List["Block"], caption: str) -> bool:
    """Move a Caption paragraph into the image link that precedes it."""
    if not blocks or blocks[-1].kind != "para":
        return False
    text = blocks[-1].text.strip()
    if not _IMAGE_ONLY_RE.match(text):
        return False
    head, _, _ = text[2:-2].rpartition("|")
    if not head:
        return False
    blocks[-1] = Block(kind="para", text="[[%s|%s]]" % (head, caption))
    return True


@dataclass
class ConversionOptions:
    """Every knob of the conversion pipeline."""

    heading_offset: int = 1          # Word "Heading 1" -> "== ... =="
    numeric_citations: bool = True
    apa_citations: bool = True
    keep_bibliography: bool = False  # keep the original list as plain wikitext
    add_reference_section: bool = True
    image_mode: str = "comment"      # comment | link | ignore
    keep_toc: bool = False
    categories: Sequence[str] = ()
    max_page_bytes: int = MAX_PAGE_BYTES


@dataclass
class ConversionResult:
    """The generated wikitext plus statistics for the report."""

    wikitext: str = ""
    stats: Dict[str, int] = field(default_factory=dict)
    warnings: List[str] = field(default_factory=list)
    images: List[Dict[str, str]] = field(default_factory=list)

    @property
    def size_bytes(self) -> int:
        return len(self.wikitext.encode("utf-8"))


# --------------------------------------------------------------------------- #
#  The converter
# --------------------------------------------------------------------------- #
class WordToWikiConverter:
    """Convert one ``.docx`` file into Wikipedia wikitext."""

    PROGRESS_STEP = 500

    def __init__(self, path: Path, options: Optional[ConversionOptions] = None) -> None:
        self.options = options or ConversionOptions()
        self.package = DocxPackage(Path(path))
        self.styles = StyleIndex(self.package)
        self.numbering = NumberingIndex(self.package)
        self.registry = RefRegistry()
        self.stats: Dict[str, int] = {}
        self.warnings: List[str] = []
        self.notes = NoteIndex(self.package, image_mode="ignore")
        self.parser = InlineParser(
            rels=self.package.rels("word/_rels/document.xml.rels"),
            notes=self.notes,
            registry=self.registry,
            image_mode=self.options.image_mode,
            stats=self.stats,
        )
        self.biblio = Bibliography()
        self.citations: Optional[CitationConverter] = None

    # -- main entry point -------------------------------------------------- #
    def convert(self) -> ConversionResult:
        body = self.package.document.element.body
        self.biblio = detect_bibliography(body, self.styles)
        self.citations = CitationConverter(
            self.biblio, self.registry,
            numeric=self.options.numeric_citations,
            apa=self.options.apa_citations,
        )
        tables = TableRenderer(self.parser, self.citations, self.styles,
                               self.numbering)

        blocks: List[Block] = []
        pending_caption = ""
        processed = 0

        for position, child in enumerate(body):
            if child.tag == qn("w:p"):
                processed += 1
                if processed % self.PROGRESS_STEP == 0:
                    LOG.info("...%d پەرەگراف پرۆسێس کرا", processed)
                if (position in self.biblio.skip_indices
                        and not self.options.keep_bibliography):
                    continue
                style_id = _pstyle_of(child)
                if self.styles.is_toc(style_id) and not self.options.keep_toc:
                    continue
                if self.styles.is_caption(style_id):
                    caption = render_tokens(
                        self.citations.convert(self.parser.parse(child))).strip()
                    if caption:
                        # In Word a figure caption follows its picture,
                        # while a table caption precedes its table.
                        if _attach_image_caption(blocks, caption):
                            continue
                        pending_caption = caption
                        blocks.append(Block(kind="caption", text=caption))
                    continue
                block = self._paragraph_block(child, style_id)
                if block is not None:
                    blocks.append(block)
            elif child.tag == qn("w:tbl"):
                caption = pending_caption
                pending_caption = ""
                if caption and blocks and blocks[-1].kind == "caption":
                    blocks.pop()
                markup = tables.render(child, caption=caption)
                if markup:
                    blocks.append(Block(kind="table", text=markup))
                    self.stats["tables"] = self.stats.get("tables", 0) + 1

        if self.options.keep_bibliography and self.biblio.entries:
            blocks.extend(self._bibliography_blocks())

        wikitext = self._assemble(blocks)
        self._finalise_stats(processed)
        return ConversionResult(wikitext=wikitext, stats=self.stats,
                                warnings=self.warnings,
                                images=list(self.parser.images))

    # -- paragraphs -------------------------------------------------------- #
    def _paragraph_block(self, paragraph: etree._Element,
                         style_id: Optional[str]) -> Optional[Block]:
        tokens = self.parser.parse(paragraph)
        tokens = self.citations.convert(tokens)
        text = render_tokens(tokens).strip()

        if not text:
            return None

        level = self.styles.heading_level(style_id) or _outline_level(paragraph)
        if level:
            level = min(6, level + self.options.heading_offset)
            title = re.sub(r"^[\d\u0660-\u0669]+(?:[\.\-][\d\u0660-\u0669]+)*[\.\)]?\s+",
                           "", strip_wiki_markup(text)).strip() or text
            self.stats["headings"] = self.stats.get("headings", 0) + 1
            return Block(kind="heading", text=title, level=level)

        list_info = self._list_info(paragraph, style_id)
        if list_info is not None:
            ordered, ilvl = list_info
            self.stats["list_items"] = self.stats.get("list_items", 0) + 1
            return Block(kind="list", text=text, level=min(ilvl, 5),
                         ordered=ordered)

        if self.styles.is_quote(style_id):
            return Block(kind="quote", text=text)

        self.stats["paragraphs"] = self.stats.get("paragraphs", 0) + 1
        return Block(kind="para", text=text)

    def _list_info(self, paragraph: etree._Element,
                   style_id: Optional[str]) -> Optional[Tuple[bool, int]]:
        """Decide whether a paragraph is a list item, and of which kind.

        Word stores list membership either directly on the paragraph
        (``w:pPr/w:numPr``) or - for the built-in ``List Bullet`` /
        ``List Number`` styles - only inside the style definition. Both cases
        are resolved here, so bullets survive either way.
        """
        num_id: Optional[str] = None
        ilvl: Optional[int] = None
        direct = self._num_pr(paragraph)
        if direct is not None:
            num_id, ilvl = direct

        if num_id is None:
            from_style = self.styles.numbering_of(style_id)
            if from_style is not None:
                num_id = from_style[0]
                if ilvl is None:
                    ilvl = from_style[1]

        by_name = self.styles.list_kind(style_id)
        if num_id is None:
            return by_name

        level = ilvl if ilvl is not None else (by_name[1] if by_name else 0)
        if self.numbering.known(num_id):
            ordered = self.numbering.is_ordered(num_id, level)
        else:
            ordered = by_name[0] if by_name else False
        return (ordered, max(0, level))

    @staticmethod
    def _num_pr(paragraph: etree._Element) -> Optional[Tuple[str, Optional[int]]]:
        ppr = paragraph.find(qn("w:pPr"))
        if ppr is None:
            return None
        num_pr = ppr.find(qn("w:numPr"))
        if num_pr is None:
            return None
        num_id_el = num_pr.find(qn("w:numId"))
        ilvl_el = num_pr.find(qn("w:ilvl"))
        num_id = num_id_el.get(qn("w:val")) if num_id_el is not None else None
        if not num_id or num_id == "0":
            return None
        ilvl: Optional[int] = None
        if ilvl_el is not None:
            try:
                ilvl = max(0, int(ilvl_el.get(qn("w:val"), "0")))
            except (TypeError, ValueError):
                ilvl = None
        return (num_id, ilvl)

    def _bibliography_blocks(self) -> List[Block]:
        blocks = [Block(kind="heading",
                        text="لیستی سەرچاوە بنەڕەتییەکان",
                        level=2)]
        for entry in self.biblio.entries:
            blocks.append(Block(kind="list", text=escape_inline(entry),
                                level=0, ordered=True))
        return blocks

    # -- assembly ---------------------------------------------------------- #
    def _assemble(self, blocks: Sequence[Block]) -> str:
        lines: List[str] = []
        previous_kind = ""
        previous_marker = ""
        for block in blocks:
            if block.kind == "heading":
                if lines and lines[-1] != "":
                    lines.append("")
                marker = "=" * block.level
                lines.append("%s %s %s" % (marker, block.text.strip(), marker))
                lines.append("")
            elif block.kind == "list":
                marker = ("#" if block.ordered else "*") * (block.level + 1)
                changed_type = (previous_kind == "list"
                                and previous_marker[:1] != marker[:1])
                if (previous_kind != "list" or changed_type) and lines and lines[-1] != "":
                    lines.append("")
                lines.append("%s %s" % (marker, block.text))
                previous_marker = marker
            elif block.kind == "table":
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append(block.text)
                lines.append("")
            elif block.kind == "quote":
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append("<blockquote>%s</blockquote>" % block.text)
                lines.append("")
            elif block.kind == "caption":
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append("''%s''" % strip_wiki_markup(block.text))
                lines.append("")
            else:  # normal paragraph
                if previous_kind == "list":
                    lines.append("")
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append(escape_line_start(block.text))
                lines.append("")
            previous_kind = block.kind

        text = "\n".join(lines)
        text = re.sub(r"\n{3,}", "\n\n", text).strip()
        # An image with no caption keeps a trailing empty slot: drop it.
        text = re.sub(r"(\[\[%s:[^\[\]\n]*?)\|\]\]" % FILE_NS_CKB,
                      r"\1]]", text)

        if self.options.add_reference_section:
            text += "\n\n== %s ==\n%s\n" % (REF_SECTION_TITLE, REF_TEMPLATE)
        for category in self.options.categories:
            category = category.strip()
            if category:
                text += "\n[[پۆل:%s]]" % category
        return text.strip() + "\n"

    def _finalise_stats(self, paragraph_count: int) -> None:
        self.stats["source_paragraphs"] = paragraph_count
        self.stats["refs"] = self.registry.total
        self.stats["refs_reused"] = self.registry.reused
        self.stats["footnotes_endnotes"] = self.notes.count
        self.stats["bibliography_entries"] = len(self.biblio.entries)
        if self.citations:
            self.stats["numeric_citations"] = self.citations.numeric_hits
            self.stats["apa_citations"] = self.citations.apa_hits
            if self.citations.unresolved:
                self.warnings.append(
                    "ئەم ژمارانەی سەرچاوە لە لیستی سەرچاوەکاندا نەدۆزرانەوە و "
                    "وەک دەقی ئاسایی مانەوە: %s"
                    % ", ".join(str(n) for n in sorted(self.citations.unresolved))
                )
        if not self.biblio.entries:
            self.warnings.append(
                "لیستی سەرچاوەکان (References) لە کۆتایی دۆکیومێنتەکەدا نەدۆزرایەوە؛ "
                "ژمارەکانی وەک [1] ناتوانرێت بگۆڕدرێن بۆ <ref> ی تەواو."
            )
        if self.stats.get("images"):
            self.warnings.append(
                "%d وێنە دۆزرایەوە. وێنەکان بەشێک نین لە دەقی ویکی — "
                "سەرەتا دەبێت بۆ Commons ئەپلۆد بکرێن (بە مافی چاپی "
                "گونجاو)، ئەگەرنا لینکەکان سوور دەردەکەون."
                % self.stats["images"])
        if self.stats.get("math_ole"):
            self.warnings.append(
                "%d هاوکێشەی کۆنی OLE (Equation 3.0/MathType) هەیە کە "
                "ناتوانرێت خۆکار بگۆڕدرێت؛ لە دەقەکەدا وەک کۆمێنت "
                "نیشان کراون." % self.stats["math_ole"])
        if self.stats.get("math_rtl"):
            self.warnings.append(
                "لە %d شوێندا دەقی کوردی/عەرەبی لە ناو هاوکێشەدا هەبوو و "
                "خرایە ناو \\text{...}؛ پێویستە بە چاو پشکنین بکرێت."
                % self.stats["math_rtl"])
        if not self.stats.get("headings"):
            self.warnings.append(
                "هیچ سەردێڕێکی Heading نەدۆزرایەوە — لەوانەیە دۆکیومێنتەکە "
                "بە Style ی ڕاست فۆرمات نەکرابێت (تەنها بە بۆڵد گەورەکراوە)."
            )


# --------------------------------------------------------------------------- #
#  Splitting very large pages
# --------------------------------------------------------------------------- #
def _byte_len(text: str) -> int:
    return len(text.encode("utf-8"))


def _split_at_headings(text: str, level: int) -> List[str]:
    """Cut ``text`` immediately before every heading of exactly ``level``."""
    pattern = re.compile(r"^={%d}[^=].*[^=]={%d}\s*$" % (level, level))
    chunks: List[List[str]] = [[]]
    for line in text.splitlines():
        if pattern.match(line) and any(x.strip() for x in chunks[-1]):
            chunks.append([line])
        else:
            chunks[-1].append(line)
    return ["\n".join(chunk).strip("\n") for chunk in chunks if chunk]


def _split_by_paragraphs(text: str, max_bytes: int) -> List[str]:
    """Last resort: cut on blank lines, then on hard byte boundaries."""
    pieces: List[str] = []
    current: List[str] = []
    size = 0
    for paragraph in text.split("\n\n"):
        chunk_size = _byte_len(paragraph) + 2
        if current and size + chunk_size > max_bytes:
            pieces.append("\n\n".join(current))
            current, size = [], 0
        if chunk_size > max_bytes:          # a single monster paragraph
            raw = paragraph.encode("utf-8")
            for offset in range(0, len(raw), max_bytes):
                pieces.append(raw[offset:offset + max_bytes]
                              .decode("utf-8", "ignore"))
            continue
        current.append(paragraph)
        size += chunk_size
    if current:
        pieces.append("\n\n".join(current))
    return [p for p in pieces if p.strip()]


def _split_recursive(text: str, max_bytes: int, level: int = 2) -> List[str]:
    """Split at ``==``; if a section is still too big, go one level deeper."""
    if _byte_len(text) <= max_bytes:
        return [text]
    if level > 6:
        return _split_by_paragraphs(text, max_bytes)

    sections = _split_at_headings(text, level)
    if len(sections) <= 1:
        return _split_recursive(text, max_bytes, level + 1)

    result: List[str] = []
    current: List[str] = []
    size = 0
    for section in sections:
        section_size = _byte_len(section) + 2
        if section_size > max_bytes:
            if current:
                result.append("\n\n".join(current))
                current, size = [], 0
            result.extend(_split_recursive(section, max_bytes, level + 1))
            continue
        if current and size + section_size > max_bytes:
            result.append("\n\n".join(current))
            current, size = [], 0
        current.append(section)
        size += section_size
    if current:
        result.append("\n\n".join(current))
    return result


_REF_DEF_RE = re.compile(r"""<ref\s+name\s*=\s*["']?(?P<name>[^"'>/]+)["']?\s*>"""
                         r"(?P<body>.*?)</ref>", re.S)
_REF_USE_RE = re.compile(r"""<ref\s+name\s*=\s*["']?(?P<name>[^"'>/]+)["']?\s*/\s*>""")


def _make_refs_self_contained(parts: List[str]) -> List[str]:
    """Give every part the full text of each reference it cites.

    A page that carries only ``<ref name="x" />`` renders a red cite error,
    so the first reuse of every name inside each part is expanded back into
    the complete ``<ref name="x">...</ref>`` definition. Later reuses on the
    same page stay short, exactly as MediaWiki expects.
    """
    if len(parts) < 2:
        return list(parts)

    definitions: Dict[str, str] = {}
    for part in parts:
        for match in _REF_DEF_RE.finditer(part):
            definitions.setdefault(match.group("name").strip(), match.group(0))

    restored = 0
    out: List[str] = []
    for part in parts:
        local = {m.group("name").strip() for m in _REF_DEF_RE.finditer(part)}

        def _promote(match: "re.Match", local=local) -> str:
            nonlocal restored
            name = match.group("name").strip()
            if name in local or name not in definitions:
                return match.group(0)
            local.add(name)
            restored += 1
            return definitions[name]

        out.append(_REF_USE_RE.sub(_promote, part))

    if restored:
        LOG.info("%d پێناسەی سەرچاوە بۆ بەشەکانی تر گەڕێندرایەوە", restored)
    return out


def split_wikitext(text: str, max_bytes: int = MAX_PAGE_BYTES) -> List[str]:
    """Split wikitext into publishable chunks, preferring section boundaries.

    Every returned chunk carries its own ``{{سەرچاوەکان}}`` block, because a
    ``<ref>`` without a reference list renders as a red error on Wikipedia.
    """
    max_bytes = max(1_000, int(max_bytes))
    if _byte_len(text) <= max_bytes:
        return [text]

    footer = "== %s ==\n%s" % (REF_SECTION_TITLE, REF_TEMPLATE)
    body = text
    index = body.rfind(footer)
    if index != -1 and not body[index + len(footer):].strip():
        body = body[:index].rstrip() + "\n"   # re-added to every part below

    reserve = _byte_len("\n\n" + footer + "\n")
    budget = max(1_000, max_bytes - reserve)
    parts = _split_recursive(body, budget)
    parts = _make_refs_self_contained(parts)

    fixed: List[str] = []
    for part in parts:
        part = part.strip() + "\n"
        if REF_TEMPLATE not in part:
            part += "\n== %s ==\n%s\n" % (REF_SECTION_TITLE, REF_TEMPLATE)
        fixed.append(part)
    LOG.info("دەقەکە دابەش کرا بۆ %d بەش", len(fixed))
    return fixed


# --------------------------------------------------------------------------- #
#  Publishing with pywikibot
# --------------------------------------------------------------------------- #
class WikiPublisher:
    """Publish generated wikitext to a wiki page using pywikibot."""

    def __init__(self, lang: str = "ckb", family: str = "wikipedia") -> None:
        try:
            import pywikibot  # noqa: WPS433 (imported lazily on purpose)
        except ImportError as exc:  # pragma: no cover - not installed
            raise DocxError(
                "pywikibot دانەمەزراوە نییە. بۆ بڵاوکردنەوە: pip install pywikibot"
            ) from exc
        except Exception as exc:  # pragma: no cover - user-config.py missing
            raise DocxError(
                "pywikibot ڕێکنەخراوە: %s\n"
                "فایلی user-config.py دروست بکە:\n"
                "    pwb generate_user_files\n"
                "یان بە دەستی لە هەمان فۆڵدەر:\n"
                "    mylang = 'ckb'\n"
                "    family = 'wikipedia'\n"
                "    usernames['wikipedia']['ckb'] = 'ناوی بەکارهێنەرت'"
                % str(exc).splitlines()[0]
            ) from exc
        self.pywikibot = pywikibot
        try:
            self.site = pywikibot.Site(lang, family)
        except Exception as exc:
            raise DocxError(
                "نەتوانرا پەیوەندی بە ویکییەوە بکرێت (%s:%s): %s\n"
                "دڵنیابە user-config.py ڕێکخراوە — بڕوانە: pwb generate_user_files"
                % (family, lang, exc)
            ) from exc

    def publish(self, title: str, text: str, summary: str, minor: bool = False,
                force: bool = False, assume_yes: bool = False,
                dry_run: bool = False) -> bool:
        """Save one page. Returns ``True`` when the page was written."""
        pywikibot = self.pywikibot
        page = pywikibot.Page(self.site, title)

        try:
            existing = page.text if page.exists() else ""
        except Exception as exc:
            LOG.error("نەتوانرا پەڕەکە بخوێندرێتەوە: %s", exc)
            return False

        if existing.strip() and not force:
            LOG.error("پەڕەی «%s» پێشتر هەیە و بەتاڵ نییە. بۆ نووسینی بەسەریدا "
                      "--force بەکاربهێنە.", title)
            return False

        if existing != text:
            try:
                pywikibot.showDiff(existing, text)
            except Exception:      # diff is a nicety, never fatal
                pass

        size = len(text.encode("utf-8"))
        LOG.info("پەڕە: %s | قەبارە: %s بایت", title, "{:,}".format(size))
        if size > MAX_PAGE_BYTES:
            LOG.error("قەبارەی دەقەکە لە سنووری ویکیپیدیا (%s بایت) تێپەڕیوە. "
                      "--split بەکاربهێنە.", "{:,}".format(MAX_PAGE_BYTES))
            return False

        if dry_run:
            LOG.info("[dry-run] هیچ نەنووسرا.")
            return False

        if not assume_yes:
            answer = input("بڵاو بکرێتەوە بۆ «%s»؟ [y/N]: " % title).strip().lower()
            if answer not in ("y", "yes", "بەڵێ"):
                LOG.info("پاشگەزبوونەوە لەلایەن بەکارهێنەر.")
                return False

        page.text = text
        try:
            page.save(summary=summary, minor=minor)
        except Exception as exc:      # pywikibot raises many subclasses
            name = type(exc).__name__
            LOG.error("هەڵە لە کاتی پاشەکەوتکردن (%s): %s", name, exc)
            if "NoUsername" in name or "Login" in name:
                LOG.error("سەرەتا بچۆرە ژوورەوە: pwb login")
            return False
        LOG.info("✔ بە سەرکەوتوویی بڵاوکرایەوە: %s", page.full_url())
        return True

    def publish_parts(self, title: str, parts: Sequence[str], summary: str,
                      **kwargs) -> int:
        """Publish a split document to ``Title``, ``Title/بەشی ٢`` ..."""
        saved = 0
        for index, part in enumerate(parts, start=1):
            page_title = title if index == 1 else "%s/بەشی %d" % (title, index)
            if self.publish(page_title, part, summary, **kwargs):
                saved += 1
        return saved


# --------------------------------------------------------------------------- #
#  Reporting
# --------------------------------------------------------------------------- #
_STAT_LABELS = {
    "source_paragraphs": "پەرەگرافی سەرچاوە",
    "headings": "سەردێڕ",
    "paragraphs": "پەرەگرافی دەرچوو",
    "list_items": "ئایتمی لیست",
    "tables": "خشتە",
    "refs": "سەرچاوە (<ref>)",
    "refs_reused": "سەرچاوەی دووبارە بەکارهاتوو",
    "footnotes_endnotes": "پەراوێز/کۆتاینووس",
    "numeric_citations": "ئاماژەی ژمارەیی [1]",
    "apa_citations": "ئاماژەی APA",
    "field_citations": "ئاماژەی Zotero/Mendeley",
    "bibliography_entries": "ئایتمی لیستی سەرچاوەکان",
    "images": "وێنە",
    "math": "هاوکێشە",
    "math_block": "هاوکێشەی بەشدار (block)",
    "math_ole": "هاوکێشەی کۆنی OLE",
    "notes": "ئاماژە بۆ پەراوێز",
}


def print_report(result: ConversionResult, out_files: Sequence[Path]) -> None:
    """Print a human readable summary of the conversion."""
    print("\n" + "─" * 62)
    print("  ڕاپۆرتی گۆڕین / Conversion report")
    print("─" * 62)
    for key, label in _STAT_LABELS.items():
        if result.stats.get(key):
            print("  %-28s : %s" % (label, "{:,}".format(result.stats[key])))
    print("  %-28s : %s بایت" % ("قەبارەی wikitext",
                                 "{:,}".format(result.size_bytes)))
    for path in out_files:
        print("  %-28s : %s" % ("فایلی دەرچوو", path))
    if result.warnings:
        print("\n  ⚠ ئاگاداری:")
        for warning in result.warnings:
            print("   - " + warning)
    print("─" * 62 + "\n")


def write_output(text: str, destination: Path, split: bool,
                 max_bytes: int) -> List[Path]:
    """Write the wikitext to disk (one file, or several when splitting)."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    parts = split_wikitext(text, max_bytes) if split else [text]
    written: List[Path] = []
    if len(parts) == 1:
        destination.write_text(parts[0], encoding="utf-8")
        written.append(destination)
    else:
        for index, part in enumerate(parts, start=1):
            path = destination.with_name(
                "%s_part%02d%s" % (destination.stem, index, destination.suffix))
            path.write_text(part, encoding="utf-8")
            written.append(path)
    return written


# --------------------------------------------------------------------------- #
#  Command line interface
# --------------------------------------------------------------------------- #
def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="word_to_wiki.py",
        description="گۆڕینی فایلی Word (.docx) بۆ wikitext ی ویکیپیدیا",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "نموونەکان:\n"
            "  python word_to_wiki.py -i تویژینەوە.docx\n"
            "  python word_to_wiki.py -i paper.docx -o out.txt --split\n"
            "  python word_to_wiki.py -i paper.docx --publish \\\n"
            "         --title 'بەکارهێنەر:Qaradaghy/تاقیکردنەوە' --summary 'وتاری نوێ'\n"
        ),
    )
    parser.add_argument("-i", "--input", help="ڕێڕەوی فایلی .docx")
    parser.add_argument("-o", "--output", help="فایلی .txt ی دەرچوو")
    parser.add_argument("--encoding", default="utf-8", help="کۆدکردنی فایلی دەرچوو")

    group = parser.add_argument_group("گۆڕین")
    group.add_argument("--heading-offset", type=int, default=1,
                       help="Heading 1 -> ئاستی چەند (بنەڕەت: 1، واتە '==')")
    group.add_argument("--no-numeric-citations", action="store_true",
                       help="ئاماژەی جۆری [1] مەگۆڕە")
    group.add_argument("--no-apa-citations", action="store_true",
                       help="ئاماژەی جۆری (Author, 2020) مەگۆڕە")
    group.add_argument("--keep-bibliography", action="store_true",
                       help="لیستی سەرچاوەکانی ڕەسەن وەک لیست بهێڵەوە")
    group.add_argument("--no-ref-section", action="store_true",
                       help="بەشی == سەرچاوەکان == زیاد مەکە")
    group.add_argument("--keep-toc", action="store_true",
                       help="پێڕستی ناوەڕۆکی خۆکار (TOC) بهێڵەوە")
    group.add_argument("--images", choices=("comment", "link", "ignore"),
                       default="comment", help="چۆنیەتی مامەڵەکردن لەگەڵ وێنە")
    group.add_argument("--extract-images", metavar="DIR",
                       help="وێنەکانی ناو فایلەکە دەربهێنە بۆ ئەم فۆڵدەرە")
    group.add_argument("--category", action="append", default=[],
                       help="پۆل زیاد بکە (دەکرێت چەند جار بەکاربهێنرێت)")

    group = parser.add_argument_group("قەبارە")
    group.add_argument("--split", action="store_true",
                       help="دەقی گەورە دابەش بکە بۆ چەند بەش/چەند پەڕە")
    group.add_argument("--max-page-bytes", type=int, default=MAX_PAGE_BYTES,
                       help="سنووری بایتی هەر پەڕەیەک (بنەڕەت: 2,000,000)")

    group = parser.add_argument_group("بڵاوکردنەوە بۆ ویکیپیدیا")
    group.add_argument("--publish", action="store_true",
                       help="دەقەکە ڕاستەوخۆ بڵاو بکەرەوە بە pywikibot")
    group.add_argument("--title", help="ناونیشانی پەڕەی ویکیپیدیا")
    group.add_argument("--lang", default="ckb", help="کۆدی زمان (بنەڕەت: ckb)")
    group.add_argument("--family", default="wikipedia", help="فامیلی سایت")
    group.add_argument("--summary", default="گۆڕینی خۆکار لە Word بۆ wikitext "
                                            "بە word_to_wiki.py",
                       help="کورتەی دەستکاری (edit summary)")
    group.add_argument("--minor", action="store_true", help="وەک دەستکاری بچووک")
    group.add_argument("--force", action="store_true",
                       help="بەسەر پەڕەی هەبووی ناوەڕۆکداردا بنووسەوە")
    group.add_argument("-y", "--yes", action="store_true",
                       help="پرسیاری دڵنیایی مەکە")
    group.add_argument("--dry-run", action="store_true",
                       help="هەموو شتێک بکە بەڵام هیچ پاشەکەوت مەکە")

    parser.add_argument("--report", metavar="FILE",
                        help="ڕاپۆرتی JSON پاشەکەوت بکە")
    parser.add_argument("-v", "--verbose", action="store_true", help="لۆگی زیاتر")
    parser.add_argument("-q", "--quiet", action="store_true", help="لۆگی کەمتر")
    return parser


def configure_logging(verbose: bool, quiet: bool) -> None:
    level = logging.DEBUG if verbose else (logging.WARNING if quiet else logging.INFO)
    logging.basicConfig(level=level, format="[%(levelname)s] %(message)s")


def resolve_input(path_arg: Optional[str]) -> Path:
    """Get the input path from the CLI or, if missing, ask the user."""
    if path_arg:
        return Path(path_arg).expanduser()
    try:
        answer = input("ڕێڕەوی فایلی .docx بنووسە: ").strip().strip('"').strip("'")
    except (EOFError, KeyboardInterrupt):
        raise DocxError("هیچ فایلێک دیاری نەکرا.")
    if not answer:
        raise DocxError("هیچ فایلێک دیاری نەکرا.")
    return Path(answer).expanduser()


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = build_parser().parse_args(argv)
    configure_logging(args.verbose, args.quiet)

    try:
        source = resolve_input(args.input)
        options = ConversionOptions(
            heading_offset=max(0, min(4, args.heading_offset)),
            numeric_citations=not args.no_numeric_citations,
            apa_citations=not args.no_apa_citations,
            keep_bibliography=args.keep_bibliography,
            add_reference_section=not args.no_ref_section,
            image_mode=args.images,
            keep_toc=args.keep_toc,
            categories=args.category,
            max_page_bytes=args.max_page_bytes,
        )

        LOG.info("دەستپێکردنی خوێندنەوەی: %s", source)
        converter = WordToWikiConverter(source, options)
        result = converter.convert()

        if args.extract_images:
            files = converter.package.extract_media(Path(args.extract_images))
            LOG.info("%d وێنە دەرهێنرا بۆ %s", len(files), args.extract_images)

        destination = Path(args.output) if args.output else source.with_suffix(".txt")
        written = write_output(result.wikitext, destination, args.split,
                               args.max_page_bytes)
        print_report(result, written)

        if args.report:
            Path(args.report).write_text(
                json.dumps({"stats": result.stats,
                            "warnings": result.warnings,
                            "images": result.images,
                            "files": [str(p) for p in written],
                            "bytes": result.size_bytes},
                           ensure_ascii=False, indent=2),
                encoding="utf-8")

        if args.publish:
            if not args.title:
                LOG.error("بۆ بڵاوکردنەوە پێویستە --title بدەیت.")
                return 2
            publisher = WikiPublisher(args.lang, args.family)
            parts = ([p.read_text(encoding="utf-8") for p in written]
                     if len(written) > 1 else [result.wikitext])
            saved = publisher.publish_parts(
                args.title, parts, args.summary,
                minor=args.minor, force=args.force,
                assume_yes=args.yes, dry_run=args.dry_run)
            LOG.info("%d پەڕە پاشەکەوت کرا.", saved)
            return 0 if saved or args.dry_run else 1
        return 0

    except DocxError as exc:
        LOG.error("%s", exc)
        return 2
    except KeyboardInterrupt:
        LOG.warning("وەستێنرا لەلایەن بەکارهێنەر.")
        return 130
    except Exception as exc:  # last line of defence
        LOG.exception("هەڵەیەکی چاوەڕوان‌نەکراو: %s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
