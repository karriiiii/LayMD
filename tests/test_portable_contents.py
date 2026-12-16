"""Exercise portable Word contents, bookmark positions and run revisions after editing Markdown."""

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

import lmd


def _edited_copy(doc, tmp_path, before, after):
    source = tmp_path / "source.docx"
    doc.save(source)
    preserved = lmd.import_docx(source, tmp_path / "preserved", preserve_word=True)
    portable = lmd.make_portable(preserved, tmp_path / "portable")
    assert not (portable / "word-layout").exists()
    paths = [p for p in (portable / "cells").glob("*.md") if before in p.read_text(encoding="utf-8")]
    path, = paths
    path.write_text(path.read_text(encoding="utf-8").replace(before, after), encoding="utf-8")
    archive = lmd.pack(portable, tmp_path / "edited.lmd")
    return Document(lmd.build(archive, tmp_path / "rebuilt.docx"))


def _point(paragraph, name, number):
    paragraph._p.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="{number}" w:name="{name}"/>'))
    paragraph._p.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="{number}"/>'))


def test_contents_control_keeps_edited_links_and_history(tmp_path):
    doc = Document()
    doc.add_paragraph("Обложка")
    control = parse_xml(f"""<w:sdt {nsdecls('w')}>
        <w:sdtPr><w:id w:val="-371"/><w:docPartObj>
          <w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/>
        </w:docPartObj></w:sdtPr>
        <w:sdtContent>
          <w:p><w:r><w:t>Оглавление</w:t></w:r></w:p>
          <w:p><w:hyperlink w:anchor="_Toc101" w:history="1">
            <w:r><w:t>Старый раздел</w:t></w:r>
          </w:hyperlink></w:p>
          <w:p><w:hyperlink w:anchor="_Toc102"><w:r><w:t>Выводы</w:t></w:r></w:hyperlink></w:p>
        </w:sdtContent></w:sdt>""")
    doc.element.body.sectPr.addprevious(control)
    _point(doc.add_heading("Глава 1", 1), "_Toc101", 51)
    _point(doc.add_heading("Глава 2", 1), "_Toc102", 52)

    rebuilt = _edited_copy(doc, tmp_path, "Старый раздел", "Методы исследования")
    body = rebuilt.element.body
    assert [p.text for p in rebuilt.paragraphs] == ["Обложка", "Глава 1", "Глава 2"]
    assert body[1].tag == qn("w:sdt") and len(body.xpath("./w:sdt")) == 1
    assert body.xpath("./w:sdt/w:sdtPr/w:id/@w:val") == ["-371"]
    assert body.xpath("./w:sdt/w:sdtPr/w:docPartObj/w:docPartGallery/@w:val") == ["Table of Contents"]
    assert body.xpath("./w:sdt/w:sdtPr/w:docPartObj/w:docPartUnique")
    entries = body.xpath("./w:sdt/w:sdtContent/w:p")
    assert [p.text for p in entries] == ["Оглавление", "Методы исследования", "Выводы"]
    assert entries[1].xpath("./w:hyperlink[@w:history='1']/@w:anchor") == ["_Toc101"]
    assert entries[1].xpath("./w:hyperlink/w:r/w:t/text()") == ["Методы исследования"]
    assert entries[2].xpath("./w:hyperlink/@w:anchor") == ["_Toc102"]
    assert not entries[2].xpath("./w:hyperlink[@w:history='1']")
    assert body.xpath("./w:p/w:bookmarkStart/@w:name") == ["_Toc101", "_Toc102"]
    assert not body.xpath(".//w:hyperlink/@r:id")


def test_collapsed_bookmark_stays_between_runs_after_edit(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph("В начале ")
    _point(paragraph, "Middle", 72)
    paragraph.add_run("текст")
    _point(paragraph, "End", 73)

    rebuilt = _edited_copy(doc, tmp_path, "текст", "подробное описание")
    paragraph, = rebuilt.paragraphs
    assert paragraph.text == "В начале подробное описание"
    assert [run.text for run in paragraph.runs] == ["В начале ", "подробное описание"]
    start, last = paragraph._p.xpath("./w:bookmarkStart")
    assert start.get(qn("w:name")) == "Middle" and last.get(qn("w:name")) == "End"
    assert start.getprevious() is paragraph.runs[0]._r
    assert start.getnext().getnext() is paragraph.runs[1]._r
    assert last.getprevious() is paragraph.runs[1]._r
    assert last.getnext().getnext() is None
    assert start.get(qn("w:id")) != last.get(qn("w:id"))
    for mark in (start, last):
        end = mark.getnext()
        assert end.tag == qn("w:bookmarkEnd")
        assert end.get(qn("w:id")) == mark.get(qn("w:id"))


def test_revision_ids_survive_edited_run_and_keep_their_boundaries(tmp_path):
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph._p.set(qn("w:rsidR"), "0067A123")
    paragraph._p.set(qn("w:rsidRPr"), "003BCD10")
    paragraph._p.set(qn("w:rsidRDefault"), "000AE751")
    for text, run_id, format_id in [
        ("Это ", "00000011", "00000012"),
        ("черновая", "00000021", "00000022"),
        (" версия", "00000031", "00000032"),
    ]:
        run = paragraph.add_run(text)
        run._r.set(qn("w:rsidR"), run_id)
        run._r.set(qn("w:rsidRPr"), format_id)

    rebuilt = _edited_copy(doc, tmp_path, "черновая", "окончательная")
    result, = rebuilt.paragraphs
    assert result.text == "Это окончательная версия"
    assert [run.text for run in result.runs] == ["Это ", "окончательная", " версия"]
    for attr in ("w:rsidR", "w:rsidRPr", "w:rsidRDefault"):
        assert result._p.get(qn(attr)) == paragraph._p.get(qn(attr))
    assert result._p.xpath("./w:r/@w:rsidR") == ["00000011", "00000021", "00000031"]
    assert result._p.xpath("./w:r/@w:rsidRPr") == ["00000012", "00000022", "00000032"]

