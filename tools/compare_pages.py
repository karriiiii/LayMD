"""Compare two Word exports to the source PDF, locally and without extracting text.

Run with the system Python (PyMuPDF and Pillow). Page pairs are specific to the
reference export. Only the source and current exports are compared pixel by pixel.
"""

import argparse
import base64
import hashlib
import json
from html import escape
from pathlib import Path

import pymupdf
from PIL import Image, ImageChops

DPI = 144
# One-based original page, corresponding old pages, short navigation label.
EXAMPLES = (
    (3, (5,), "Начало текста"),
    (5, (7,), "Разбивка текста"),
    (9, (11, 12), "Таблица"),
    (10, (13,), "После таблицы"),
    (24, (29,), "Первый рисунок"),
    (39, (45,), "Второй рисунок"),
)


def raster(document, number):
    """Return an RGB raster, its dimensions and a hash of the unencoded samples."""
    if number > len(document):
        return None, None
    pix = document[number - 1].get_pixmap(dpi=DPI, colorspace=pymupdf.csRGB, alpha=False)
    return pix, {
        "width": pix.width, "height": pix.height,
        "sha256": hashlib.sha256(pix.samples_mv).hexdigest(),
    }


def changed_pixels(before, after):
    """Count a changed RGB pixel once, even when two or three channels differ.

    For unequal sizes, align the two pages at the top left. Every pixel belonging
    to only one of the pages is different, even if it is white.
    """
    if before is None or after is None:
        present = after if before is None else before
        return present.width * present.height
    width = min(before.width, after.width)
    height = min(before.height, after.height)
    outside = before.width * before.height + after.width * after.height - 2 * width * height

    def overlap(pix):
        image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        return image if image.size == (width, height) else image.crop((0, 0, width, height))

    red, green, blue = ImageChops.difference(overlap(before), overlap(after)).split()
    different = ImageChops.lighter(red, ImageChops.lighter(green, blue))
    return outside + width * height - different.histogram()[0]


def summarize(pages, start):
    rows = pages[start - 1:]
    count = sum(row["changed_pixels"] != 0 for row in rows)
    return {
        "first_page": start, "pages": len(rows), "matching_pages": len(rows) - count,
        "changed_pages": count, "changed_pixels": sum(row["changed_pixels"] for row in rows),
    }


def compare(original, previous, current):
    pages = []
    pictures = {}
    samples = {n for n, _, _ in EXAMPLES}
    for n in range(1, max(len(original), len(current)) + 1):
        before, source = raster(original, n)
        after, rebuilt = raster(current, n)
        same = source == rebuilt
        # Avoid image allocations on identical pages, checking bytes as well as SHA-256.
        changed = 0 if same and before.samples_mv == after.samples_mv else changed_pixels(before, after)
        pages.append({
            "page": n, "original": source, "current": rebuilt, "changed_pixels": changed,
        })
        if n in samples:
            if before is not None:
                pictures["original", n] = before
            if after is not None:
                pictures["current", n] = after

    examples = []
    for n, old, _ in EXAMPLES:
        if n > len(original):
            continue
        for page in old:
            if page <= len(previous):
                pictures["previous", page], _ = raster(previous, page)
        examples.append({"original": n, "previous": list(old), "current": n})
    report = {
        "dpi": DPI, "colorspace": "RGB", "hash": "sha256-rgb-bytes",
        "page_counts": {"original": len(original), "previous": len(previous), "current": len(current)},
        "summary": {f"from_{i}": summarize(pages, i) for i in (1, 2, 3)},
        "examples": examples, "pages": pages,
    }
    return report, pictures


def image_shift(original, previous, n, old):
    """Describe movement of the largest embedded image in millimetres."""
    def largest(page):
        boxes = [pymupdf.Rect(entry["bbox"]) for entry in page.get_image_info()]
        return max(boxes, key=lambda rect: rect.get_area(), default=None)

    first, second = largest(original[n - 1]), largest(previous[old - 1])
    if first is None or second is None:
        return ""
    parts = []
    for delta, directions in (
        (second.x0 - first.x0, ("левее", "правее")),
        (second.y0 - first.y0, ("выше", "ниже")),
    ):
        mm = abs(delta) * 25.4 / 72
        if mm >= 0.1:
            parts.append(f"на {mm:.1f} мм {directions[delta > 0]}".replace(".", ","))
    return "В прежней сборке рисунок начинался " + " и ".join(parts) + "." if parts else ""


def pretty(value):
    return f"{value:,}".replace(",", " ")


def pdf_info(path):
    with path.open("rb") as stream:
        digest = hashlib.file_digest(stream, "sha256").hexdigest()
    return {"name": path.name, "sha256": digest}


def html_report(original, previous, report, pictures):
    counts = report["page_counts"]
    pages = report["pages"]
    images = {}

    def picture(key, page, label):
        pix = pictures.get((key, page))
        if pix is None:
            return '<p class="absent">Страница отсутствует</p>'
        digest = hashlib.sha256(pix.samples_mv).hexdigest()
        if digest not in images:
            images[digest] = base64.b64encode(pix.tobytes("png")).decode("ascii")
        title = f"{label}, стр. {page}"
        return (
            f'<button class="sheet" aria-label="Увеличить. {title}">'
            f'<img loading="lazy" width="{pix.width}" height="{pix.height}" '
            f'data-key="{digest}" alt="{title}"></button>'
        )

    nav = []
    sections = []
    for n, old, title in EXAMPLES:
        if n > len(original):
            continue
        pixels = pages[n - 1]["changed_pixels"]
        status = "Точное совпадение" if not pixels else f"Отличаются пиксели · {pretty(pixels)}"
        old_range = "–".join(map(str, old))
        note = f"В прежней сборке этот фрагмент начинался на {old[0] - n} стр. позже."
        if len(old) > 1:
            note += " Таблица заняла два листа. Продолжение видно под первым листом."
        if n in (24, 39) and old[0] <= len(previous):
            note += " " + image_shift(original, previous, n, old[0])
        nav.append(f'<a href="#p{n}">{n} · {title}</a>')
        continuation = "".join(
            f'<div class="continued">Продолжение · стр. {p}</div>'
            + picture("previous", p, "Прежняя сборка") for p in old[1:]
        )
        sections.append(f"""
        <section id="p{n}">
          <header><h2>{title}</h2><span class="badge {'changed' if pixels else ''}">{status}</span></header>
          <p>{escape(note)}</p>
          <div class="trio">
            <figure><figcaption>Оригинал <b>стр. {n}</b></figcaption>
              {picture('original', n, 'Оригинал')}</figure>
            <figure><figcaption>Прежняя сборка <b>стр. {old_range}</b></figcaption>
              {picture('previous', old[0], 'Прежняя сборка')}{continuation}</figure>
            <figure><figcaption>Новая сборка <b>стр. {n}</b></figcaption>
              {picture('current', n, 'Новая сборка')}</figure>
          </div>
        </section>""")

    results = []
    for name, label in [("from_1", "Все страницы"), ("from_2", "Со второй"), ("from_3", "С третьей")]:
        summary = report["summary"][name]
        results.append(f"""<div class="result"><small>{label}</small>
            <strong>{summary['matching_pages']} из {summary['pages']}</strong>
            <span>Изменено пикселей · {pretty(summary['changed_pixels'])}</span></div>""")
    differences = "".join(
        f"<tr><td>{row['page']}</td><td>{pretty(row['changed_pixels'])}</td></tr>"
        for row in pages if row["changed_pixels"]
    )
    details = ""
    if differences:
        details = (
            '<details><summary>Страницы с отличиями</summary><table>'
            '<tr><th>Страница</th><th>Изменено пикселей</th></tr>' + differences + '</table></details>'
        )
    return f"""<!doctype html>
<html lang="ru"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Сравнение вёрстки · Layout Markdown</title><style>{STYLE}</style>
<main>
  <div class="eyebrow">LAYOUT MARKDOWN &nbsp; / &nbsp; PDF · RGB · {DPI} DPI</div>
  <h1>Сравнение вёрстки</h1>
  <p class="lead">Страниц в оригинале — {counts['original']}, в прежней сборке — {counts['previous']},
    в новой — {counts['current']}.</p>
  <p>Сколько страниц новой сборки совпало с оригиналом при сравнении пикселей по порядку</p>
  <div class="trio">{''.join(results)}</div>{details}
  <p class="help">Первые два листа учтены в проверке и скрыты в галерее.
    Для прежней сборки вручную подобраны страницы с тем же содержанием.
    Нажмите на лист, чтобы увеличить его.</p>
  <nav>{''.join(nav)}</nav>
  {''.join(sections)}
  <footer>Каждый пиксель с отличием хотя бы в одном канале RGB учитывается один раз.
    В <a href="comparison.json">comparison.json</a> записаны хеши трёх PDF, хеши изображений страниц
    оригинала и новой сборки и число отличий по каждому листу.</footer>
</main>
<dialog><header><strong></strong><button id="close">Закрыть ×</button></header><img alt=""></dialog>
<script>const images={json.dumps(images)};{SCRIPT}</script></html>"""


STYLE = """
*{box-sizing:border-box}body{margin:0;background:#f2f5f6;color:#152e41;font:16px/1.5 system-ui,sans-serif}
main{max-width:1250px;margin:auto;padding:48px 4vw}h1,h2,p,figure{margin:0}
h1{font-size:clamp(32px,5vw,54px);line-height:1.1;letter-spacing:-.04em;margin:12px 0}
.lead{font-size:20px;margin:0 0 32px}.eyebrow{color:#17645f;font-weight:700;font-size:12px;letter-spacing:.1em}
.trio{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:20px;margin:14px 0}
.result{padding:18px 22px;background:#153649;color:#fff;border-radius:14px}
.result strong{display:block;font-size:30px}.result small{font-size:16px;color:#a3e5d7}
.result span,.help,footer,.continued{font-size:14px}.help,footer,.continued{color:#476276}
nav{display:flex;gap:7px;flex-wrap:wrap;margin:18px 0 30px}a,.badge{font-size:14px;border-radius:18px;
padding:6px 12px;background:#d9eee8;color:#145748;text-decoration:none;font-weight:600}
a{background:white;color:#21475f;border:1px solid #d4dfe4}a:hover{border-color:#48707b}
.changed{background:#ffebc9;color:#974701}header,figcaption{display:flex;align-items:center;justify-content:space-between;gap:8px}
header{flex-wrap:wrap}section{scroll-margin:12px;padding:25px 0;border-top:1px solid #ccd9df}
section p{margin:6px 0 20px}figcaption,.continued{margin-bottom:9px}figcaption b{font-size:14px}
.continued{margin-top:15px}button{font:inherit;cursor:pointer;border:0}.sheet{padding:0;width:100%;display:block;cursor:zoom-in;
box-shadow:0 3px 14px #122a3f15;background:white}.sheet:hover{outline:2px solid #147e78}
.sheet img{display:block;width:100%;height:auto}details{margin:16px 0}summary{cursor:pointer}
td,th{padding:4px 18px;text-align:right;border-bottom:1px solid #d1dee2}dialog{border:0;padding:0;
max-width:94vw;max-height:94vh;background:#eef2f5;color:#152e41}
dialog::backdrop{background:#0f1d2dcc}dialog header{position:sticky;top:0;left:0;background:#153649;
color:white;padding:12px 16px}#close{border-radius:6px;background:white;padding:4px 10px}
dialog img{display:block;width:min(89vw,980px);cursor:zoom-in}dialog img.full{width:auto;cursor:zoom-out}
@media(max-width:750px){.trio{gap:7px}main{padding:24px 12px}.result{padding:8px}
.result strong{font-size:18px}.result span,.result small,figcaption b,figcaption,.continued{font-size:11px}
figcaption{flex-direction:column;align-items:start;gap:0}.result span{display:block}}
"""

SCRIPT = """
const dialog = document.querySelector('dialog');
const enlarged = dialog.querySelector('img');
for (const img of document.querySelectorAll('img[data-key]')) {
    img.src = 'data:image/png;base64,' + images[img.dataset.key];
    img.parentElement.onclick = () => {
        dialog.querySelector('strong').textContent = img.alt;
        enlarged.src = img.src;
        enlarged.alt = img.alt;
        enlarged.className = '';
        dialog.showModal();
        dialog.scrollTo(0,0);
    };
}
document.querySelector('#close').onclick = () => dialog.close();
enlarged.onclick = () => enlarged.classList.toggle('full');
"""


def main():
    parser = argparse.ArgumentParser(description="Сравнить страницы трёх PDF-экспортов Word.")
    parser.add_argument("original", type=Path, help="Исходный PDF")
    parser.add_argument("previous", type=Path, help="PDF прежней сборки")
    parser.add_argument("current", type=Path, help="PDF новой сборки")
    parser.add_argument("output_dir", type=Path, help="Папка для index.html и comparison.json")
    args = parser.parse_args()
    with (
        pymupdf.open(args.original) as original,
        pymupdf.open(args.previous) as previous,
        pymupdf.open(args.current) as current,
    ):
        report, pictures = compare(original, previous, current)
        report["pdf_files"] = {key: pdf_info(getattr(args, key))
                               for key in ("original", "previous", "current")}
        report["pymupdf_version"] = pymupdf.VersionBind
        html = html_report(original, previous, report, pictures)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    (args.output_dir / "index.html").write_text(html, encoding="utf-8")
    (args.output_dir / "comparison.json").write_text(
        json.dumps(report, indent=2) + "\n", encoding="utf-8"
    )
    for result in report["summary"].values():
        print(
            f"С листа {result['first_page']} совпали {result['matching_pages']}/{result['pages']}, "
            f"изменено пикселей {result['changed_pixels']}."
        )


if __name__ == "__main__":
    main()
