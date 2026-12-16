"""Extract embedded images under locally generated, repeatable file names."""

from collections import defaultdict, deque
from pathlib import Path

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import nsmap
from docx.shared import Emu
from docx.text.paragraph import Paragraph

from ..errors import LmdError
from ..loader.resolver import _image


def drawing_info(paragraph: Paragraph, warnings: list[str]) -> dict[str, deque]:
    """The same relationship can occur with several different display sizes."""
    info = defaultdict(deque)
    for drawing in paragraph._p.xpath(".//w:drawing"):
        if drawing.find("wp:anchor", nsmap) is not None:
            warnings.append("Плавающие рисунки размещены отдельными блоками по порядку привязки.")
        if drawing.find(".//a:srcRect", nsmap) is not None:
            warnings.append("Рамка обрезки рисунка не переносится. Проверьте видимые границы.")
        sizes = drawing.xpath("./*/wp:extent/@cx")
        alt = drawing.xpath("./*/wp:docPr/@descr") or drawing.xpath("./*/wp:docPr/@title")
        options = {}
        if sizes and int(sizes[0]) > 0:
            options["width_cm"] = round(Emu(int(sizes[0])).cm, 7)
        if alt:
            options["alt_text"] = str(alt[0])
        for blip in drawing.xpath(".//a:blip[@r:embed]"):
            rid = blip.xpath("string(@r:embed)")
            size = blip.xpath("ancestor::pic:pic[1]/pic:spPr/a:xfrm/a:ext/@cx")
            item = options.copy()
            if size and int(size[0]) > 0 and drawing.xpath(".//a:graphicData/*[local-name()='wgp']"):
                item["width_cm"] = round(Emu(int(size[0])).cm, 7)
            info[rid].append(item)
    return info


class ImageFiles:
    def __init__(self, root: Path, warnings: list[str]):
        self.root = root
        self.warnings = warnings
        self.files: dict[str, str | None] = {}

    def extract(self, paragraph: Paragraph, rid: str) -> str | None:
        if rid in self.files:
            return self.files[rid]
        rel = paragraph.part.rels.get(rid)
        if rel is None or rel.is_external or rel.reltype != RT.IMAGE:
            self.warnings.append(f"Пропущен рисунок без встроенного файла ({rid}).")
            return None
        part = rel.target_part
        ext = {"image/png": "png", "image/jpeg": "jpg", "image/jpg": "jpg"}.get(part.content_type)
        if ext is None:
            self.warnings.append(f"Пропущен неподдерживаемый формат изображения {part.content_type}.")
            return None
        name = f"assets/image_{len(self.files) + 1:03}.{ext}"
        path = self.root / name
        path.write_bytes(part.blob)
        try:
            _image(path)
        except LmdError:
            path.unlink()
            self.warnings.append(f"Не удалось прочитать изображение {rid}.")
            self.files[rid] = None
            return None
        self.files[rid] = name
        return name
