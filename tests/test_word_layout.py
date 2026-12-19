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


_TINY_JPG = bytes.fromhex(
    "ffd8ffe000104a46494600010100000100010000ffdb004300080606070605080707070909080a0c140d0c0b0b0c1912130f141d1a1f1e1d1a1c1c20242e2720222c231c1c2837292c30313434341f27393d38323c2e333432ffdb0043010909090c0b0c180d0d1832211c213232323232323232323232323232323232323232323232323232323232323232323232323232323232323232323232323232ffc00011080010001003012200021101031101ffc4001f0000010501010101010100000000000000000102030405060708090a0bffc400b5100002010303020403050504040000017d01020300041105122131410613516107227114328191a1082342b1c11552d1f02433627282090a161718191a25262728292a3435363738393a434445464748494a535455565758595a636465666768696a737475767778797a838485868788898a92939495969798999aa2a3a4a5a6a7a8a9aab2b3b4b5b6b7b8b9bac2c3c4c5c6c7c8c9cad2d3d4d5d6d7d8d9dae1e2e3e4e5e6e7e8e9eaf1f2f3f4f5f6f7f8f9faffc4001f0100030101010101010101010000000000000102030405060708090a0bffc400b51100020102040403040705040400010277000102031104052131061241510761711322328108144291a1b1c109233352f0156272d10a162434e125f11718191a262728292a35363738393a434445464748494a535455565758595a636465666768696a737475767778797a82838485868788898a92939495969798999aa2a3a4a5a6a7a8a9aab2b3b4b5b6b7b8b9bac2c3c4c5c6c7c8c9cad2d3d4d5d6d7d8d9dae2e3e4e5e6e7e8e9eaf2f3f4f5f6f7f8f9faffda000c03010002110311003f00f33a28a2bf4a3cb3ffd9"
)


def test_hybrid_bookmark_ids_do_not_collide(tmp_path):
    doc = Document()
    p = doc.add_paragraph("Original bookmarked")
    bs = OxmlElement("w:bookmarkStart")
    bs.set(qn("w:id"), "0")
    bs.set(qn("w:name"), "orig_bm")
    be = OxmlElement("w:bookmarkEnd")
    be.set(qn("w:id"), "0")
    p._p.insert(0, bs)
    p._p.append(be)
    src = tmp_path / "bm.docx"
    doc.save(src)
    proj = import_docx(src, tmp_path / "bm_proj", preserve_word=True)
    mf = yaml.safe_load((proj / "manifest.yaml").read_text("utf-8"))
    mf["cells"].append({"id": "added", "type": "text", "content": "New bookmarked", "bookmarks": ["new_bm"]})
    (proj / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out = render(load_project(proj))
    bm_ids = out.element.body.xpath(".//w:bookmarkStart/@w:id")
    assert len(bm_ids) == 2 and len(set(bm_ids)) == 2


def test_hybrid_new_section_does_not_mutate_shared_headers_or_add_blank_p(tmp_path):
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "ORIGINAL HEADER"
    doc.add_paragraph("Sec 1 text")
    s2 = doc.add_section()
    s2.header.is_linked_to_previous = False
    s2.header.paragraphs[0].text = "SEC2 HEADER"
    doc.add_paragraph("Sec 2 text")
    src = tmp_path / "hdr.docx"
    doc.save(src)
    proj = import_docx(src, tmp_path / "hdr_proj", preserve_word=True)
    ly = yaml.safe_load((proj / "layout.yaml").read_text("utf-8"))
    ly["page_layouts"]["new_sec"] = {"size": "A4", "header_text": "NEW SEC HEADER"}
    (proj / "layout.yaml").write_text(yaml.safe_dump(ly, allow_unicode=True, sort_keys=False), encoding="utf-8")
    mf = yaml.safe_load((proj / "manifest.yaml").read_text("utf-8"))
    mf["cells"].insert(1, {"id": "mid", "type": "text", "page_layout": "new_sec", "content": "Middle section"})
    (proj / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out = render(load_project(proj))
    assert [s.header.paragraphs[0].text for s in out.sections] == [
        "ORIGINAL HEADER", "NEW SEC HEADER", "SEC2 HEADER",
    ]
    assert [p.text for p in out.paragraphs] == ["Sec 1 text", "Middle section", "Sec 2 text"]


def test_hybrid_duplicate_images_delete_replace_and_format_change(tmp_path):
    png1 = tmp_path / "p1.png"
    png1_bytes = _solid_png(20, 20, (200, 0, 0))
    png1.write_bytes(png1_bytes)
    doc = Document()
    doc.add_paragraph().add_run().add_picture(str(png1), width=Cm(3))
    doc.add_paragraph().add_run().add_picture(str(png1), width=Cm(3))
    src = tmp_path / "dup.docx"
    doc.save(src)

    # 1. Delete first ImageCell, keep second: zero dangling rIds and valid image
    p_del = import_docx(src, tmp_path / "dup_del", preserve_word=True)
    mf = yaml.safe_load((p_del / "manifest.yaml").read_text("utf-8"))
    mf["cells"] = [c for c in mf["cells"] if c["id"] != mf["cells"][0]["id"]]
    (p_del / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out_del = render(load_project(p_del))
    blips = out_del.element.body.xpath(".//a:blip/@r:embed")
    assert len(blips) == 1 and blips[0] in out_del.part.rels
    assert [p.blob for p in out_del.part.package.image_parts] == [png1_bytes]

    # 2. Replace ONLY second ImageCell with different PNG: first stays untouched
    p_rep = import_docx(src, tmp_path / "dup_rep", preserve_word=True)
    png2 = p_rep / "assets/alt.png"
    png2_bytes = _solid_png(20, 20, (0, 200, 0))
    png2.write_bytes(png2_bytes)
    mf = yaml.safe_load((p_rep / "manifest.yaml").read_text("utf-8"))
    mf["cells"][1]["source"] = "assets/alt.png"
    (p_rep / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out_rep = render(load_project(p_rep))
    assert {p.blob for p in out_rep.part.package.image_parts} == {png1_bytes, png2_bytes}
    assert len(out_rep.element.body.xpath(".//a:blip/@r:embed")) == 2

    # 3. Replace first ImageCell PNG with JPEG: clean hybrid render
    p_jpg = import_docx(src, tmp_path / "dup_jpg", preserve_word=True)
    jpg_file = p_jpg / "assets/swapped.jpg"
    jpg_file.write_bytes(_TINY_JPG)
    mf = yaml.safe_load((p_jpg / "manifest.yaml").read_text("utf-8"))
    mf["cells"][0]["source"] = "assets/swapped.jpg"
    (p_jpg / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out_jpg = render(load_project(p_jpg))
    assert {p.blob for p in out_jpg.part.package.image_parts} == {png1_bytes, _TINY_JPG}


def test_hybrid_vector_shape_survives_append(tmp_path):
    doc = Document()
    doc.add_paragraph("Before shape")
    p_vec = doc.add_paragraph()
    p_vec._p.append(parse_xml(
        '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
        '<wp:extent cx="100000" cy="100000"/><wp:docPr id="99" name="Rect"/>'
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'
        '</wp:inline></w:drawing></w:r>'
    ))
    doc.add_paragraph("After shape")
    src = tmp_path / "vec.docx"
    doc.save(src)
    proj = import_docx(src, tmp_path / "vec_proj", preserve_word=True)
    loaded = load_project(proj)
    assert loaded.word_layout.index.groups
    mf = yaml.safe_load((proj / "manifest.yaml").read_text("utf-8"))
    mf["cells"].append({"id": "extra", "type": "text", "content": "Appended"})
    (proj / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out = render(load_project(proj))
    assert len(out.element.body.xpath(".//w:drawing")) == 1
    assert any(p.text == "Appended" for p in out.paragraphs)


def test_hybrid_caption_position_change_rerenders(tmp_path):
    src = tmp_path / "cap.docx"
    doc = Document()
    doc.add_picture(str(IMAGE), width=Cm(4))
    doc.add_paragraph("Рисунок 1 – Схема", style="Caption")
    doc.save(src)
    proj = import_docx(src, tmp_path / "cap_proj", preserve_word=True)
    ly = yaml.safe_load((proj / "layout.yaml").read_text("utf-8"))
    ly.setdefault("captions", {})["figure"] = {"template": "Рисунок {index} – {title}", "position": "above"}
    (proj / "layout.yaml").write_text(yaml.safe_dump(ly, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out = render(load_project(proj))
    texts_and_pics = [
        ("cap" if "Схема" in p.text else "pic" if p._p.xpath(".//w:drawing") else "other")
        for p in out.paragraphs
    ]
    assert texts_and_pics.index("cap") < texts_and_pics.index("pic")


def test_hybrid_add_list_when_docx_has_no_numbering_xml(tmp_path):
    from io import BytesIO

    doc = Document()
    doc.add_paragraph("Intro")
    buf = BytesIO()
    doc.save(buf)
    src = tmp_path / "no_num.docx"
    with ZipFile(buf) as zin, ZipFile(src, "w") as zout:
        for item in zin.infolist():
            if item.filename == "word/numbering.xml":
                continue
            data = zin.read(item.filename)
            if item.filename == "word/_rels/document.xml.rels":
                root = etree.fromstring(data)
                for rel in list(root):
                    if "numbering" in rel.get("Type", ""):
                        root.remove(rel)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
            zout.writestr(item, data)

    proj = import_docx(src, tmp_path / "no_num_proj", preserve_word=True)
    mf = yaml.safe_load((proj / "manifest.yaml").read_text("utf-8"))
    mf["cells"].append({"id": "lst", "type": "text", "content": "- One\n- Two"})
    (proj / "manifest.yaml").write_text(yaml.safe_dump(mf, allow_unicode=True, sort_keys=False), encoding="utf-8")
    out = Document(build(proj, tmp_path / "with_list.docx"))
    assert [p.text for p in out.paragraphs] == ["Intro", "One", "Two"]
    assert out.element.body.xpath(".//w:numPr")


def test_preserve_word_table_cell_with_text_and_display_math(tmp_path):
    proj = tmp_path / "tbl_math"
    (proj / "cells").mkdir(parents=True)
    (proj / "layout.yaml").write_text("schema_version: 1\npage_layouts:\n  default: {}\n", encoding="utf-8")
    (proj / "manifest.yaml").write_text(
        "schema_version: 1\nmath: true\nlayout: ./layout.yaml\ndefault_page_layout: default\ncells:\n"
        "  - id: t1\n    type: table\n    rows:\n      - [\"Формула:\\n$$x^2$$\", 'ок']\n",
        encoding="utf-8",
    )
    src = tmp_path / "tbl_math.docx"
    build(proj, src)
    imp = import_docx(src, tmp_path / "tbl_math_imp", preserve_word=True)
    out = Document(build(imp, tmp_path / "tbl_math_out.docx"))
    assert out.tables[0]._tbl.xpath(".//m:oMath")
