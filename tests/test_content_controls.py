from docx import Document
from docx.oxml.ns import qn
from utils import ComparableDocument
from utils import docx_path
from utils import FixtureDocument

from docxcompose.sdt import StructuredDocumentTags


def test_set_sdt_text_content():
    doc = Document(docx_path("content_controls.docx"))
    sdt = StructuredDocumentTags(doc)
    sdt.set_text("cc.plain_text", "Foo Bar")
    sdt.set_text("cc.plain_text_multiline", "Foo Bar")
    sdt.set_text("cc.plain_text_empty", "Foo Bar")
    sdt.set_text("cc.rich_text", "Foo Bar")

    updated = ComparableDocument(doc)
    expected = FixtureDocument("content_controls.docx")

    assert updated == expected


def test_set_sdt_multiline_text_content():
    doc = Document(docx_path("content_controls_multiline_formatted.docx"))
    sdt = StructuredDocumentTags(doc)
    sdt.set_text("cc.plain_text", "Line 1\nLine 2")
    sdt.set_text("cc.plain_text_multiline", "Line 1\nLine 2")
    sdt.set_text("cc.plain_text_empty", "Line 1\nLine 2")
    sdt.set_text("cc.rich_text", "Line 1\nLine 2")

    updated = ComparableDocument(doc)
    expected = FixtureDocument("content_controls_multiline_formatted.docx")

    assert updated == expected


def test_get_sdt_multiline_text_content():
    doc = FixtureDocument("content_controls_multiline_formatted.docx")
    sdt = StructuredDocumentTags(doc.doc)

    assert sdt.get_text("cc.plain_text") == "Line 1 Line 2"
    assert sdt.get_text("cc.plain_text_multiline") == "Line 1\nLine 2"
    assert sdt.get_text("cc.plain_text_empty") == "Line 1 Line 2"


def test_shared_alias_respects_each_controls_line_breaks():
    doc = Document(docx_path("content_controls.docx"))
    sdt = StructuredDocumentTags(doc)
    multiline = sdt.tags_by_alias("cc.plain_text_multiline")[0]
    alias = multiline.find("./w:sdtPr/w:alias", multiline.nsmap)
    alias.set(qn("w:val"), "cc.plain_text")

    sdt.set_text("cc.plain_text", "Warehouse\nDock 3")

    alias.set(qn("w:val"), "cc.plain_text_multiline")
    assert sdt.get_text("cc.plain_text") == "Warehouse Dock 3"
    assert sdt.get_text("cc.plain_text_multiline") == "Warehouse\nDock 3"


def test_explicit_single_line_control_flattens_windows_line_breaks():
    doc = Document(docx_path("content_controls.docx"))
    sdt = StructuredDocumentTags(doc)
    control = sdt.tags_by_alias("cc.plain_text")[0]
    control.find("./w:sdtPr/w:text", control.nsmap).set(qn("w:multiLine"), "0")

    sdt.set_text("cc.plain_text", "Warehouse\r\nDock 3")

    assert sdt.get_text("cc.plain_text") == "Warehouse Dock 3"
