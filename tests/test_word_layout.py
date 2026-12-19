"""Hybrid preserved-Word layout: exact fast path + per-cell structural editing."""

import json
import struct
import zlib
from pathlib import Path
from zipfile import ZipFile

import pytest
import yaml
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree
from typer.testing import CliRunner

from lmd import LmdError, build, import_docx, load_project, pack, render, unpack
from lmd.cli import app

IMAGE = Path(__file__).resolve().parents[1] / "examples/sample_report/assets/loans.png"


def sample(tmp_path):
    file = tmp_path / "test.docx"
    doc = Document()
    doc.core_properties.title = "План"
    doc.add_heading("Введение", 1)
    p = doc.add_paragraph("Строка ")
    run = p.add_run("первая")
    run.font.size = Pt(13)
    run.bold = True
    size = OxmlElement("w:spacing")
    size.set(qn("w:val"), "-3")
    run._r.get_or_add_rPr().append(size)
    p.add_run("\tглава").font.size = Pt(9)
    doc.add_paragraph("Повтор")
    doc.add_paragraph("Повтор")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.sections[0].footer.paragraphs[0].text = "Колонтитул"
    doc.add_picture(str(IMAGE), width=Cm(4))
    table = doc.add_table(2, 2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Показатель"
    table.cell(1, 0).text = "Пример"
    table.cell(1, 1).text = "123"
    table.rows[1].height = Pt(20)
    doc.save(file)
    return file


def test_cli_empty_template_and_copy_after_original_moved(tmp_path):
    src = sample(tmp_path)
    old = Document(src)
    target = tmp_path / "new.lmd"
    result = CliRunner().invoke(app, ["import-docx", str(src), "-o", str(target), "--preserve-word"])
    assert result.exit_code == 0, result.output
    with ZipFile(target) as z:
        names = z.namelist()
        assert not any(name.endswith(".docx") for name in names)
        assert not any(name.startswith("word-layout/word/media/") for name in names)
        root = etree.fromstring(z.read("word-layout/word/document.xml"))
        assert len(list(root.iter(qn("w:t")))) > 5
        assert not any(n.text for n in root.iter(qn("w:t")))
        idx = json.loads(z.read("word-layout/index.json").decode())
        assert idx["version"] == 3
        assert idx["groups"]
        assert "Введение" not in z.read("word-layout/index.json").decode()
    src.rename(tmp_path / "moved")
    project = load_project(target)
    assert project.manifest.word_layout
    target.rename(tmp_path / "unavailable")
    created = Document(build(project, tmp_path / "out.docx"))
    assert created.part.blob == old.part.blob
    assert created.core_properties.title == old.core_properties.title
    assert created.sections[0].footer._element.xml == old.sections[0].footer._element.xml
    assert [p.blob for p in created.part.package.image_parts] == [IMAGE.read_bytes()]
    assert render(project).part.blob == old.part.blob


def test_edit_markdown_and_table_then_pack(tmp_path):
    src = sample(tmp_path)
    folder = import_docx(src, tmp_path / "edit", preserve_word=True)
    text = next((folder / "cells").glob("*.md"))
    text.write_text(text.read_text("utf-8").replace("первая", "вторая часть").replace(
        "Повтор", "Новый", 1), encoding="utf-8")
    table = next((folder / "cells").glob("*.yaml"))
    table.write_text(table.read_text("utf-8").replace("Пример", "Данные"), encoding="utf-8")
    project = pack(folder, tmp_path / "data.lmd")
    rebuilt = Document(build(project, tmp_path / "changed.docx"))
    p = rebuilt.paragraphs[1]
    assert p.text == "Строка вторая часть\tглава"
    assert p.runs[1].bold and p.runs[1].font.size == Pt(13)
    assert p.runs[1]._r.xpath("w:rPr/w:spacing/@w:val") == ["-3"]
    assert [p.text for p in rebuilt.paragraphs[2:4]] == ["Новый", "Повтор"]
    assert rebuilt.tables[0].cell(1, 0).text == "Данные"
    assert rebuilt.tables[0].rows[1].height == Pt(20)
    assert rebuilt.tables[0].cell(0, 0)._tc.grid_span == 2
    assert unpack(project, tmp_path / "again").is_dir()


def _solid_png(width: int, height: int, rgb: tuple[int, int, int]) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    raw = b"".join(b"\x00" + bytes(rgb) * width for _ in range(height))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def test_hybrid_allows_image_replace_and_updates_aspect_ratio(tmp_path):
    folder = import_docx(sample(tmp_path), tmp_path / "edit", preserve_word=True)
    picture = next((folder / "assets").iterdir())
    # Create a 200x200 square PNG (different ratio from original 3:1 loans.png)
    new_png = _solid_png(200, 200, (20, 120, 180))
    picture.write_bytes(new_png)
    rebuilt = Document(build(folder, tmp_path / "swapped.docx"))
    assert [p.blob for p in rebuilt.part.package.image_parts] == [new_png]
    shape, = rebuilt.inline_shapes
    assert shape.width == Cm(4)
    assert abs(shape.height - Cm(4)) < Cm(0.05)


@pytest.mark.parametrize("edit", ["layout", "paragraph", "markup"])
def test_hybrid_structural_edits_rebuild_only_changed_cells(tmp_path, edit):
    folder = import_docx(sample(tmp_path), tmp_path / "hybrid", preserve_word=True)
    if edit == "layout":
        layout = folder / "layout.yaml"
        cfg = yaml.safe_load(layout.read_text("utf-8"))
        cfg["block_rules"]["body"]["size_pt"] = 17
        layout.write_text(yaml.safe_dump(cfg, allow_unicode=True), encoding="utf-8")
    else:
        source = next((folder / "cells").glob("*.md"))
        value = source.read_text("utf-8")
        value = value + "\nВставка\n" if edit == "paragraph" else value.replace("Повтор", "*Повтор*", 1)
        source.write_text(value, encoding="utf-8")
    rebuilt = Document(build(folder, tmp_path / "hybrid.docx"))
    # Untouched table properties must stay preserved from Word XML!
    assert rebuilt.tables[0].rows[1].height == Pt(20)
    assert rebuilt.tables[0].cell(0, 0)._tc.grid_span == 2
    if edit == "paragraph":
        assert any(p.text == "Вставка" for p in rebuilt.paragraphs)
    elif edit == "markup":
        assert any(r.italic and r.text == "Повтор" for p in rebuilt.paragraphs for r in p.runs)


def test_hybrid_delete_image_cell(tmp_path):
    folder = import_docx(sample(tmp_path), tmp_path / "del_img", preserve_word=True)
    manifest_path = folder / "manifest.yaml"
    data = yaml.safe_load(manifest_path.read_text("utf-8"))
    data["cells"] = [c for c in data["cells"] if c["type"] != "image"]
    manifest_path.write_text(yaml.safe_dump(data, allow_unicode=True, sort_keys=False), encoding="utf-8")
    rebuilt = Document(build(folder, tmp_path / "no_img.docx"))
    assert len(rebuilt.inline_shapes) == 0
    assert len(rebuilt.tables) == 1


def test_broken_layout_rejected_before_build(tmp_path):
    folder = import_docx(sample(tmp_path), tmp_path / "edit", preserve_word=True)
    file = folder / "word-layout/word/styles.xml"
    file.write_bytes(b"broken")
    with pytest.raises(LmdError, match="styles.xml"):
        load_project(folder)


def test_word_template_unknown_binding(tmp_path):
    folder = import_docx(sample(tmp_path), tmp_path / "edit", preserve_word=True)
    file = folder / "word-layout/index.json"
    data = json.loads(file.read_bytes())
    data["bindings"][1]["slot"] = 9999
    file.write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(LmdError, match="карта"):
        load_project(folder)


def test_labels_in_both_representations_track_edits(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    nested = "<w:txbxContent><w:p><w:r><w:t>Метка</w:t></w:r></w:p></w:txbxContent>"
    markup = f'''<mc:AlternateContent
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <mc:Choice Requires="w"><w:drawing>{nested}</w:drawing></mc:Choice>
        <mc:Fallback><w:pict>{nested}</w:pict></mc:Fallback></mc:AlternateContent>'''
    p.add_run()._r.append(parse_xml(markup))
    src = tmp_path / "shapes.docx"
    doc.save(src)
    folder = import_docx(src, tmp_path / "edit", preserve_word=True)
    source, = (folder / "cells").glob("*.md")
    assert source.read_text("utf-8").strip() == "Метка"
    source.write_text("Изменено\n", encoding="utf-8")
    assert render(load_project(folder)).element.xpath(".//w:t/text()") == ["Изменено"] * 2
