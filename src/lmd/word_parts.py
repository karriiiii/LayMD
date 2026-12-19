"""Round-trip a restricted set of Word XML parts, keeping image data in LMD assets."""

import re
from hashlib import sha256
from io import BytesIO
from urllib.parse import urlsplit
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from docx.document import Document as WordDocument
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from lxml import etree

from .errors import LmdError

_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
_EFFECTS = "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects"
_PARTS = {
    "word/document.xml": (CT.WML_DOCUMENT_MAIN, RT.OFFICE_DOCUMENT, "document"),
    "word/styles.xml": (CT.WML_STYLES, RT.STYLES, "styles"),
    "word/stylesWithEffects.xml": ("application/vnd.ms-word.stylesWithEffects+xml", _EFFECTS, "styles"),
    "word/settings.xml": (CT.WML_SETTINGS, RT.SETTINGS, "settings"),
    "word/webSettings.xml": (CT.WML_WEB_SETTINGS, RT.WEB_SETTINGS, "webSettings"),
    "word/fontTable.xml": (CT.WML_FONT_TABLE, RT.FONT_TABLE, "fonts"),
    "word/numbering.xml": (CT.WML_NUMBERING, RT.NUMBERING, "numbering"),
    "word/footnotes.xml": (CT.WML_FOOTNOTES, RT.FOOTNOTES, "footnotes"),
    "word/endnotes.xml": (CT.WML_ENDNOTES, RT.ENDNOTES, "endnotes"),
    "word/theme/theme1.xml": (CT.OFC_THEME, RT.THEME, "theme"),
}
_MEDIA = re.compile(r"word/media/image[0-9]+\.(png|jpe?g)", re.I)
_REL_PATH = re.compile(r"word/_rels/(?:document|(?:header|footer)[0-9]+)\.xml\.rels")
_CONTENT_TYPES = "[Content_Types].xml"
_ROOT_RELS = "_rels/.rels"
_REQUIRED = {_CONTENT_TYPES, _ROOT_RELS, "word/document.xml"}
_URL_ATTRS = {"src", "href", "link", "onAction", "macro"}
_FORBIDDEN = {
    "object", "OLEObject", "control", "altChunk", "attachedTemplate", "subDoc", "dataBinding",
    "mailMerge", "embeddedFont", "embedRegular", "embedBold", "embedItalic", "embedBoldItalic",
    "delInstrText", "updateFields", "movie", "audioFile", "videoFile",
}


def _spec(name: str) -> tuple[str, str, str]:
    if name in _PARTS:
        return _PARTS[name]
    if re.fullmatch(r"word/header[0-9]+\.xml", name):
        return CT.WML_HEADER, RT.HEADER, "hdr"
    if re.fullmatch(r"word/footer[0-9]+\.xml", name):
        return CT.WML_FOOTER, RT.FOOTER, "ftr"
    if match := _MEDIA.fullmatch(name):
        return (CT.PNG if match[1].lower() == "png" else CT.JPEG), RT.IMAGE, ""
    if name == _ROOT_RELS or _REL_PATH.fullmatch(name):
        return CT.OPC_RELATIONSHIPS, "", ""
    raise LmdError(f"Не поддерживается часть Word {name}")


def _xml(data: bytes):
    root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise LmdError("Объявления DTD в частях Word не поддерживаются")
    return root


def _check_xml(name: str, data: bytes) -> None:
    root = _xml(data)
    tag = _spec(name)[2]
    if root.tag != qn(("a:" if tag == "theme" else "w:") + tag):
        raise LmdError(f"Некорректный корневой элемент в {name}")
    for element in root.iter(etree.Element):
        key = element.tag.rsplit("}", 1)[-1]
        if key in _FORBIDDEN or any(a.rsplit("}", 1)[-1] in _URL_ATTRS for a in element.attrib):
            raise LmdError(f"Не поддерживается объект Word {key} в {name}")
        if key in ("fldSimple", "instrText"):
            instruction = element.get(qn("w:instr")) if key == "fldSimple" else element.text
            if not re.fullmatch(r"\s*PAGE\s*", instruction or "", re.I):
                raise LmdError("В исходной вёрстке поддерживается только поле PAGE")


def _relationships(name: str, data: bytes, names: set[str], *, exporting: bool) -> bytes:
    root = _xml(data)
    if root.tag != f"{{{_RELS}}}Relationships":
        raise LmdError(f"Некорректный файл связей {name}")
    base = "" if name == _ROOT_RELS else "word/"
    ids = set()
    for rel in list(root):
        rid, kind, target = rel.get("Id"), rel.get("Type"), rel.get("Target", "")
        if rel.tag != f"{{{_RELS}}}Relationship" or not rid or rid in ids or len(rel):
            raise LmdError(f"Некорректная связь в {name}")
        ids.add(rid)
        mode = rel.get("TargetMode", "Internal")
        if mode == "External":
            url = urlsplit(target)
            allowed = target.lower().startswith(("http://", "https://", "mailto:"))
            if kind == RT.HYPERLINK and base and allowed and (
                (url.scheme in ("http", "https") and url.hostname) or (url.scheme == "mailto" and url.path)
            ):
                continue
            raise LmdError(f"Недопустимая внешняя связь Word в {name}")
        if exporting and target.startswith(("docProps/", "../customXml/")):
            root.remove(rel)
            continue
        path = target[1:] if target.startswith("/") else base + target
        if (mode != "Internal" or path not in names or not kind or _spec(path)[1] != kind
                or (kind == RT.OFFICE_DOCUMENT) != (name == _ROOT_RELS)):
            raise LmdError(f"Недопустимая внутренняя связь Word в {name}")
    if name == _ROOT_RELS and len(root) != 1:
        raise LmdError("Неоднозначная ссылка на основной документ Word")
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True)


def _types(names: set[str]) -> bytes:
    root = etree.Element(f"{{{_TYPES}}}Types", nsmap={None: _TYPES})
    etree.SubElement(root, f"{{{_TYPES}}}Default", Extension="rels", ContentType=CT.OPC_RELATIONSHIPS)
    for path in sorted(names):
        if path.endswith(".rels") or path == _CONTENT_TYPES:
            continue
        etree.SubElement(root, f"{{{_TYPES}}}Override", PartName="/" + path, ContentType=_spec(path)[0])
    return etree.tostring(root, encoding="UTF-8", xml_declaration=True)


def _validate(parts: dict[str, bytes], media: dict[str, str], *, exporting: bool) -> dict[str, bytes]:
    names = set(parts) | set(media)
    if not _REQUIRED.issubset(parts) or set(parts) & set(media):
        raise LmdError("Неполный или противоречивый комплект частей Word")
    if any(not _MEDIA.fullmatch(n) for n in media) or any(_MEDIA.fullmatch(n) for n in parts):
        raise LmdError("Некорректная карта изображений Word")
    result = {_CONTENT_TYPES: _types(names)}
    if not exporting and parts[_CONTENT_TYPES] != result[_CONTENT_TYPES]:
        raise LmdError("Изменён список типов содержимого Word")
    for name, blob in parts.items():
        if name == _CONTENT_TYPES:
            continue
        if _spec(name)[0] == CT.OPC_RELATIONSHIPS:
            blob = _relationships(name, blob, names, exporting=exporting)
        else:
            _check_xml(name, blob)
        result[name] = blob
    return result


def split_parts(
    doc: WordDocument, images: dict[str, bytes],
) -> tuple[dict[str, bytes], dict[str, str]]:
    """Retain supported XML parts and replace media with references to existing assets."""
    by_hash = {}
    for key, data in images.items():
        by_hash.setdefault(sha256(data).digest(), key)
    stream = BytesIO()
    doc.save(stream)
    parts, media = {}, {}
    with ZipFile(stream) as package:
        for name in package.namelist():
            if name.startswith(("docProps/", "customXml/")):
                continue
            blob = package.read(name)
            if _MEDIA.fullmatch(name):
                key = by_hash.get(sha256(blob).digest())
                if key is None:
                    raise LmdError(f"В проекте отсутствует изображение для {name}")
                media[name] = key
            else:
                parts[name] = blob
    try:
        return _validate(parts, media, exporting=True), media
    except LmdError:
        raise
    except (ValueError, etree.XMLSyntaxError) as exc:
        raise LmdError("Ошибка XML исходной вёрстки Word") from exc


def validate_parts(
    parts: dict[str, bytes],
    media: dict[str, str],
    images: dict[str, bytes],
    *,
    allow_missing_media: bool = False,
) -> None:
    """Validate stored Word XML parts and image signatures without opening python-docx."""
    _validate(parts, media, exporting=False)
    for name, key in media.items():
        if key not in images:
            if allow_missing_media:
                continue
            raise LmdError(f"Нет допустимого изображения для {name}")
        signature = b"\x89PNG\r\n\x1a\n" if _spec(name)[0] == CT.PNG else b"\xff\xd8\xff"
        if not images[key].startswith(signature):
            raise LmdError(f"Изменился формат изображения {name}")


def _prune_missing_media(
    validated: dict[str, bytes], media: dict[str, str], missing: set[str],
) -> dict[str, bytes]:
    """Remove dangling relationships and content-type overrides for deleted ImageCells."""
    result = dict(validated)
    remaining_media = {n: k for n, k in media.items() if n not in missing}
    names = (set(result) - {_CONTENT_TYPES}) | set(remaining_media)
    result[_CONTENT_TYPES] = _types(names)
    for name in list(result):
        if not (_REL_PATH.fullmatch(name)):
            continue
        base = "word/"
        root = _xml(result[name])
        changed = False
        for rel in list(root):
            if rel.get("TargetMode", "Internal") == "Internal":
                target = rel.get("Target", "")
                path = target[1:] if target.startswith("/") else base + target
                if path in missing:
                    root.remove(rel)
                    changed = True
        if changed:
            result[name] = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
    return result


def join_parts(
    parts: dict[str, bytes],
    media: dict[str, str],
    images: dict[str, bytes],
    *,
    allow_missing_media: bool = False,
) -> WordDocument:
    """Validate the stored subset again before allowing python-docx to open it."""
    try:
        validated = _validate(parts, media, exporting=False)
        missing: set[str] = set()
        for name, key in media.items():
            if key not in images:
                if allow_missing_media:
                    missing.add(name)
                    continue
                raise LmdError(f"Нет допустимого изображения для {name}")
            signature = b"\x89PNG\r\n\x1a\n" if _spec(name)[0] == CT.PNG else b"\xff\xd8\xff"
            if not images[key].startswith(signature):
                raise LmdError(f"Изменился формат изображения {name}")
        if missing:
            validated = _prune_missing_media(validated, media, missing)
        stream = BytesIO()
        with ZipFile(stream, "w", ZIP_DEFLATED) as package:
            for name, data in validated.items():
                package.writestr(name, data)
            for name, key in media.items():
                if name in missing:
                    continue
                package.writestr(name, images[key])
        return Document(stream)
    except LmdError:
        raise
    except (KeyError, IndexError, TypeError, ValueError, etree.XMLSyntaxError) as exc:
        raise LmdError("Не удалось восстановить исходную вёрстку Word") from exc
