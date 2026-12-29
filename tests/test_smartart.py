from copy import deepcopy
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml import parse_xml
from utils import ComposedDocument
from utils import docx_path
from utils import FixtureDocument

from docxcompose.composer import Composer
from docxcompose.utils import NS
from docxcompose.utils import xpath


def test_smartart():
    doc = FixtureDocument("smart_art.docx")
    composed = ComposedDocument("master.docx", "smart_art.docx")

    assert composed == doc


def test_smartart_parts_are_distinct_after_saving():
    composed = ComposedDocument("smart_art.docx", "smart_art.docx")
    stream = BytesIO()
    composed.doc.save(stream)

    with ZipFile(stream) as package:
        names = package.namelist()
        assert len(names) == len(set(names))

    doc = Document(stream)
    first, second = xpath(doc.element.body, ".//dgm:relIds")
    for item in ("dm", "lo", "qs", "cs"):
        attr = "{%s}%s" % (NS["r"], item)
        first_part = doc.part.related_parts[first.get(attr)]
        second_part = doc.part.related_parts[second.get(attr)]
        assert first_part is not second_part


def test_smartart_data_references_its_own_drawing():
    composed = ComposedDocument("master.docx", "smart_art.docx", "smart_art.docx")
    doc = composed.doc
    drawings = []
    for diagram in xpath(doc.element.body, ".//dgm:relIds"):
        data = doc.part.related_parts[diagram.get("{%s}dm" % NS["r"])]
        (ext,) = xpath(parse_xml(data.blob), ".//dsp:dataModelExt")
        drawings.append(doc.part.related_parts[ext.get("relId")].partname)
    assert drawings == ["/word/diagrams/drawing1.xml", "/word/diagrams/drawing2.xml"]


def test_repeated_references_in_one_document_reuse_the_same_parts():
    source = Document(docx_path("smart_art.docx"))
    (paragraph,) = xpath(source.element.body, "w:p[.//dgm:relIds]")
    paragraph.addnext(deepcopy(paragraph))

    target = Document(docx_path("master.docx"))
    Composer(target).append(source)

    first, second = xpath(target.element.body, ".//dgm:relIds")
    assert first.attrib == second.attrib
