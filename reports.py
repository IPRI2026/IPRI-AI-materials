"""Printable Ukrainian reports and shareable PNG summaries."""

import base64
import io
import os
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image as PDFImage
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table


INSTITUTE = "Інститут проблем реєстрації інформації НАН України"
AI_METHOD = (
    "Показник відображає частку слів у фрагментах із характерними ознаками ШІ серед усіх оцінених слів. "
    "За стилем неможливо надійно встановити авторство."
)
MATCH_METHOD = (
    "Текстова схожість — частка слів у дослівних та майже дослівних збігах від обсягу перевіреного тексту. "
    "Кожне слово зараховано один раз. Налаштування та рішення рецензента визначають виключення. "
    "Збіги оцінює рецензент з урахуванням цитування та контексту."
)
LABELS = {
    "exact": "Дослівний збіг", "normalized": "Збіг після нормалізації символів",
    "near": "Майже дослівний збіг", "paraphrase": "Можливе перефразування",
    "semantic": "Семантична відповідність", "citation": "Звірена цитата",
    "table": "Подібні таблиці", "figure": "Подібні зображення",
}
NAVY = "#102438"
INK = "#172b3b"
MUTED = "#536579"
TEAL = "#087c6f"
BLUE = "#325cba"
BG = "#eef3f6"
AMBER = "#8b530e"


def font_paths():
    windows = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = [
        (windows / "segoeui.ttf", windows / "segoeuib.ttf"),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
         Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
    ]
    return next((pair for pair in candidates if all(path.exists() for path in pair)), candidates[0])


def percent(value):
    return "—" if value is None else f"{value:.1f}".replace(".", ",") + " %"


def make_png(doc, path):
    regular, bold = font_paths()
    image = Image.new("RGB", (1440, 680), BG)
    draw = ImageDraw.Draw(image)

    def text(position, value, size, fill, strong=False):
        font = ImageFont.truetype(str(bold if strong else regular), size)
        draw.text(position, value, font=font, fill=fill)

    def shorten(value, width, size):
        font = ImageFont.truetype(str(bold), size)
        if draw.textlength(value, font=font) <= width:
            return value
        value = value[:260]
        while value and draw.textlength(value + "…", font=font) > width:
            value = value[:-1]
        return value + "…"

    draw.rectangle((0, 0, 1440, 225), fill=NAVY)
    for i in range(4):
        draw.arc((1060 + i * 45, -180 + i * 20, 1550 + i * 45, 340 + i * 20),
                 110, 248, fill="#294d60", width=2)
    draw.rounded_rectangle((55, 45, 76, 65), radius=4, fill="#71ded0")
    text((90, 38), "ІПРІ НАН України   /   IPRI AI", 27, "#acf0e8", True)
    text((53, 100), "Перевірка наукового тексту", 51, "white", True)
    text((57, 174), shorten(doc["name"], 1250, 27), 27, "#c0d4df", True)
    layout = [
        (55, "Текстова схожість", doc["similarity"], TEAL, f'{doc["matched_words"]:,} слів у врахованих збігах'),
        (735, "Стилістичні ознаки ШІ", doc["ai"], BLUE,
         f'Охоплено {doc["evaluated"]:,} із {doc["words"]:,} слів'),
    ]
    for x, label, value, accent, caption in layout:
        draw.rounded_rectangle((x, 257, x + 650, 540), radius=27, fill="white")
        text((x + 32, 280), label, 32, INK, True)
        text((x + 29, 331), percent(value), 78, accent, True)
        draw.rounded_rectangle((x + 33, 439, x + 612, 455), radius=8, fill="#e8edf3")
        if value is not None and value > 0:
            width = max(4, round(579 * value / 100))
            draw.rounded_rectangle((x + 33, 439, x + 33 + width, 455), radius=8, fill=accent)
        text((x + 32, 481), caption.replace(",", " ") if value is not None else "Немає оцінки", 25, MUTED)
    text((57, 579), "Збіги та ознаки потребують фахової оцінки.", 25, MUTED)
    text((57, 620), INSTITUTE, 24, INK, True)
    image.save(path, "PNG")


def make_pdf(path, results, errors, png_paths, model, cancelled=False, repositories=()):
    regular, bold = font_paths()
    if "IPRI" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("IPRI", str(regular)))
        pdfmetrics.registerFont(TTFont("IPRI-Bold", str(bold)))
        pdfmetrics.registerFontFamily("IPRI", normal="IPRI", bold="IPRI-Bold")
    styles = {
        "title": ParagraphStyle("title", fontName="IPRI-Bold", fontSize=25, leading=31,
                                textColor=colors.HexColor(INK), spaceAfter=9),
        "intro": ParagraphStyle("intro", fontName="IPRI", fontSize=11, leading=16,
                                textColor=colors.HexColor(MUTED), spaceAfter=13),
        "heading": ParagraphStyle("heading", fontName="IPRI-Bold", fontSize=15, leading=20,
                                   textColor=colors.HexColor(TEAL), spaceBefore=16, spaceAfter=7,
                                   keepWithNext=True),
        "subheading": ParagraphStyle("subheading", fontName="IPRI-Bold", fontSize=11, leading=15,
                                     textColor=colors.HexColor(INK), spaceBefore=9, spaceAfter=4,
                                     keepWithNext=True),
        "body": ParagraphStyle("body", fontName="IPRI", fontSize=10, leading=15, alignment=TA_LEFT,
                               textColor=colors.HexColor(INK), spaceAfter=5),
        "note": ParagraphStyle("note", fontName="IPRI", fontSize=9, leading=13,
                               textColor=colors.HexColor(MUTED), spaceAfter=5),
        "excerpt": ParagraphStyle("excerpt", fontName="IPRI", fontSize=10, leading=15,
                                  textColor=colors.HexColor(INK), backColor=colors.HexColor(BG),
                                  borderPadding=7, spaceBefore=4, spaceAfter=8),
    }
    story = []

    def add(text, style="body", markup=False):
        story.append(Paragraph(text if markup else escape(text).replace("\n", "<br/>"), styles[style]))

    def link(url, title):
        return f'<link href={quoteattr(url)} color="{BLUE}">{escape(title)}</link>'

    stamp = datetime.now().astimezone().strftime("%d.%m.%Y · %H:%M")
    add("Звіт про перевірку тексту", "title")
    add(f"{INSTITUTE} · {stamp}", "intro")
    add(f"Документів перевірено · {len(results)}  /  Повідомлень про помилки · {len(errors)}", "body")
    add(f"Модель OpenAI · {model}", "body")
    if cancelled:
        add("Перевірку зупинено. Збережено доступні результати.", "note")
    if len(results) > 1 or errors:
        add("Огляд", "heading")
        for doc in results:
            add(f'{doc["name"]} · текстова схожість {percent(doc["similarity"])} · ознаки ШІ {percent(doc["ai"])}')
        for name, error in errors:
            add(f"{name} · {error}", "note")
    add("Як читати показники", "heading")
    add(MATCH_METHOD)
    add("Семантичні та візуальні відповідності наведено окремо для рецензування.")
    add(AI_METHOD)
    if repositories:
        add("Наукові репозитарії", "heading")
    for repo in repositories:
        add(link(repo["url"], repo["url"]), markup=True)
        add(f'Записів · {repo["records"]} / Повних текстів · {repo["imported"]} / '
            f'Без доступного тексту · {repo["unavailable"]}', "note")
        if repo.get("limited"):
            add("Досягнуто межі пошуку в каталозі.", "note")
        if repo.get("problem"):
            add(repo["problem"], "note")

    for i, doc in enumerate(results):
        if i or len(results) > 1:
            story.append(PageBreak())
        add(doc["name"], "heading")
        if png_paths[i]:
            story.append(PDFImage(str(png_paths[i]), width=505, height=505 * 680 / 1440))
        story.append(Spacer(1, 10))
        add(f'Слів у тексті · {doc["words"]}  /  Локальних джерел · {doc["local_sources"]}  /  Пар перевірено моделлю · {doc["pairs"]}')
        add(f'Вебпошук. {doc["web"]}', "note")
        add(f'Текстова схожість до ручних виключень · {percent(doc.get("original_similarity"))}  /  '
            f'Після перегляду · {percent(doc.get("similarity"))}')
        add(f'Дослівні збіги · {percent(doc["literal"])}', "note")
        if doc.get("template_words"):
            add(f'Слів у фрагментах еталонних шаблонів · {doc["template_words"]}', "note")
        cover = doc.get("coverage", {})
        if cover:
            add(f'Перевірені блоки · {cover["blocks"]} / Таблиці · {cover["tables"]} / '
                f'Растрові зображення · {cover["figures"]} / Записи бібліографії · {cover["references"]} / '
                f'Мінімум слів · {cover["min_words"]}', "note")
            locations = cover["locations"]
            for start in range(0, len(locations), 22):
                label = "Перевірені місця · " if start == 0 else ""
                add(label + ", ".join(locations[start:start + 22]), "note")
        scope = doc.get("web_scope", {})
        if scope:
            publication = scope.get("publication", {})
            if publication:
                doi = f'DOI {publication["doi"]}' if publication.get("doi") else ""
                add("Пошук публікації · " + " · ".join(filter(None, (doi, publication.get("title")))), "note")
            add(f'Уривків опрацьовано вебпошуком · {len(scope["searched"])} із {scope["eligible"]} '
                f'(заплановано {scope["planned"]}).', "note")
            if scope["searched"]:
                add("Уривки · " + ", ".join(item["location"] + " · " + item["section"]
                                             for item in scope["searched"]), "note")
        semantic = doc.get("semantic_scope", {})
        if semantic:
            add(f'Семантичний індекс · {semantic["checked"]} із {semantic["eligible"]} фрагментів джерел.', "note")
        for warning in doc["warnings"]:
            add(warning, "note")
        if doc.get("section_summary"):
            add("Розділи рукопису", "heading")
            for row in doc["section_summary"]:
                add(f'{row["name"]} · {row["matched"]} із {row["words"]} слів')
        if doc.get("source_summary"):
            add("Збіги за джерелами", "heading")
            for source in doc["source_summary"]:
                add(f'Збігів · {source["matches"]} / Слів у показнику · {source["words"]} / '
                    f'Виключено · {source["excluded"]}', "note")
                for meta in source["versions"]:
                    title = meta.get("title") or meta["name"]
                    url = meta.get("record_url") or meta["url"]
                    add(link(url, title) if url else escape(title), markup=True)
                    if meta.get("template"):
                        add("Еталонний шаблон", "note")
                    data = [", ".join(meta.get("authors", [])), meta.get("date"), meta.get("doi")]
                    if any(data):
                        add(" · ".join(filter(None, data)), "note")
        if not doc["matches"]:
            add("У перевірених джерелах збігів до звіту не відібрано.", "note")
        else:
            add(f'Збіги та джерела · {len(doc["matches"])}', "heading")
        for n, match in enumerate(doc["matches"], 1):
            add(f'{n}. {LABELS[match["kind"]]} · {match["location"]}', "subheading")
            title = match["source"] + " · " + match["source_location"]
            source = link(match["url"], title) if match["url"] else escape(title)
            add(f"<b>Джерело</b> · {source}", markup=True)
            add("<b>Рукопис</b> · " + escape(match["fragment"]), "excerpt", markup=True)
            add("<b>Джерело</b> · " + escape(match["source_fragment"]), "excerpt", markup=True)
            if match.get("previews"):
                pictures = []
                for encoded in match["previews"]:
                    picture = PDFImage(io.BytesIO(base64.b64decode(encoded)))
                    factor = min(226 / picture.imageWidth, 118 / picture.imageHeight)
                    picture.drawWidth, picture.drawHeight = factor * picture.imageWidth, factor * picture.imageHeight
                    pictures.append(picture)
                story.append(Table([pictures], colWidths=(250, 250), hAlign="LEFT"))
            add(match["note"], "note")
            for key in ("citation_status", "recycling"):
                if match.get(key):
                    add(match[key], "note")
            if match.get("excluded"):
                add("Виключено · " + match["excluded"], "note")
        if doc.get("symbols"):
            add("Змішані абетки й невидимі символи", "heading")
        for finding in doc.get("symbols", []):
            add(f'{finding["location"]} · {finding["text"]} · {finding["note"]}', "note")
        if doc["signals"]:
            add("Фрагменти для перегляду ознак ШІ", "heading")
        for signal in doc["signals"]:
            category = "Характерні ознаки" if signal["kind"] == "marked" else "Неоднозначні ознаки"
            add(f'{signal["location"]} · {category}', "subheading")
            add(signal["fragment"], "excerpt")
            add(signal["note"], "note")
        if doc["web_sources"]:
            add("Переглянуті вебджерела", "heading")
        for source in doc["web_sources"]:
            formats = {"PDF": "повний файл PDF", "DOCX": "повний файл DOCX", "HTML": "доступний текст вебсторінки"}
            status = formats.get(source.get("format"),
                                 "текст доступний" if source["available"] else "текст недоступний для звірення")
            add(f'{link(source["url"], source["title"])} · {status}', "note", markup=True)

    def frame(canvas, pdf):
        canvas.saveState()
        canvas.setFillColor(colors.HexColor(NAVY))
        canvas.rect(0, A4[1] - 54, A4[0], 54, fill=1, stroke=0)
        canvas.setFillColor(colors.white)
        canvas.setFont("IPRI-Bold", 12)
        canvas.drawString(45, A4[1] - 33, "IPRI AI  /  ІПРІ НАН України")
        canvas.setFillColor(colors.HexColor(MUTED))
        canvas.setFont("IPRI", 8)
        canvas.drawString(45, 23, INSTITUTE)
        canvas.drawRightString(A4[0] - 45, 23, f"{pdf.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=45, rightMargin=45, topMargin=75,
                            bottomMargin=45, title="IPRI AI · Звіт про перевірку тексту", author=INSTITUTE)
    pdf.build(story, onFirstPage=frame, onLaterPages=frame)
