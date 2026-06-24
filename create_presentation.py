from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import math

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# === Color Palette ===
PRIMARY = RGBColor(0x0D, 0x47, 0xA1)       # Deep blue
PRIMARY_LIGHT = RGBColor(0x1E, 0x88, 0xE5)  # Medium blue
ACCENT = RGBColor(0x00, 0xE6, 0x76)         # Bright green
ACCENT_DARK = RGBColor(0x00, 0xC8, 0x53)    # Darker green
DARK = RGBColor(0x0A, 0x0A, 0x2E)           # Near black
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF5, 0xF7, 0xFA)
MID_GRAY = RGBColor(0x90, 0xA4, 0xAE)
TEXT_DARK = RGBColor(0x1A, 0x1A, 0x2E)
TEXT_BODY = RGBColor(0x4A, 0x4A, 0x6A)
CARD_BG = RGBColor(0xFF, 0xFF, 0xFF)
ORANGE = RGBColor(0xFF, 0x6D, 0x00)
RED_ACCENT = RGBColor(0xEF, 0x53, 0x50)


def add_bg(slide, color=DARK):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_gradient_bar(slide, left, top, width, height, color1, color2):
    steps = 40
    step_w = width // steps
    for i in range(steps):
        r1, g1, b1 = color1
        r2, g2, b2 = color2
        t = i / (steps - 1)
        r = int(r1 + (r2 - r1) * t)
        g = int(g1 + (g2 - g1) * t)
        b = int(b1 + (b2 - b1) * t)
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            left + i * step_w, top, step_w + Emu(100), height
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(r, g, b)
        shape.line.fill.background()


def add_shape(slide, shape_type, left, top, width, height, fill_color=None, line_color=None, line_width=None):
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        if line_width:
            shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, left, top, width, height, font_size=18, color=WHITE, bold=False, alignment=PP_ALIGN.LEFT, font_name="Segoe UI"):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txbox


def add_multiline(slide, lines, left, top, width, height, font_size=16, color=WHITE, line_spacing=1.5, bold=False, font_name="Segoe UI"):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = line
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.bold = bold
        p.font.name = font_name
        p.space_after = Pt(font_size * (line_spacing - 1))
    return txbox


def add_card(slide, left, top, width, height, title, items, icon_text="", card_color=CARD_BG, title_color=PRIMARY, item_color=TEXT_BODY):
    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, fill_color=card_color)
    card.adjustments[0] = 0.05

    if icon_text:
        icon_bg = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                            left + Inches(0.3), top + Inches(0.3),
                            Inches(0.6), Inches(0.6), fill_color=PRIMARY)
        icon_bg.adjustments[0] = 0.15
        add_text(slide, icon_text,
                 left + Inches(0.3), top + Inches(0.3),
                 Inches(0.6), Inches(0.6),
                 font_size=20, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

    title_top = top + Inches(0.3) if not icon_text else top + Inches(1.1)
    add_text(slide, title, left + Inches(0.3), title_top,
             width - Inches(0.6), Inches(0.5),
             font_size=16, color=title_color, bold=True)

    items_top = title_top + Inches(0.5)
    add_multiline(slide, items, left + Inches(0.3), items_top,
                  width - Inches(0.6), height - (items_top - top) - Inches(0.2),
                  font_size=12, color=item_color, line_spacing=1.4)


def add_screenshot_placeholder(slide, left, top, width, height, label="Скриншот интерфейса"):
    border = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height,
                       fill_color=RGBColor(0x15, 0x15, 0x40), line_color=RGBColor(0x30, 0x30, 0x60), line_width=Pt(1.5))
    border.adjustments[0] = 0.03

    dots_y = top + height // 2 - Inches(0.15)
    for i in range(3):
        dot = add_shape(slide, MSO_SHAPE.OVAL,
                        left + width // 2 - Inches(0.6) + Inches(i * 0.4),
                        dots_y, Inches(0.12), Inches(0.12),
                        fill_color=MID_GRAY)

    add_text(slide, label, left, top + height // 2 + Inches(0.15), width, Inches(0.4),
             font_size=11, color=MID_GRAY, alignment=PP_ALIGN.CENTER)


def add_accent_line(slide, left, top, width):
    add_shape(slide, MSO_SHAPE.RECTANGLE, left, top, width, Inches(0.04), fill_color=ACCENT)


def add_slide_number(slide, num):
    add_text(slide, f"{num} / 12",
             Inches(12.2), Inches(7.05), Inches(1), Inches(0.35),
             font_size=10, color=MID_GRAY, alignment=PP_ALIGN.RIGHT)


# =============================================
# SLIDE 1 — Title
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)

add_gradient_bar(slide, Emu(0), Emu(0), Inches(13.333), Inches(0.06),
                 (0x00, 0xE6, 0x76), (0x1E, 0x88, 0xE5))

add_shape(slide, MSO_SHAPE.RECTANGLE, Emu(0), Inches(2.0), Inches(7.5), Inches(4.0),
          fill_color=RGBColor(0x0F, 0x0F, 0x35))

add_text(slide, "АВТОСКЛАД", Inches(0.8), Inches(2.3), Inches(6.5), Inches(1.0),
         font_size=52, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(3.3), Inches(2.5))
add_text(slide, "Система управления складом\nавтозапчастей", Inches(0.8), Inches(3.5), Inches(6.0), Inches(1.2),
         font_size=26, color=RGBColor(0xB0, 0xBE, 0xC5))
add_multiline(slide, [
    "Полный контроль остатков и размещения",
    "Быстрая приемка, сборка и отгрузка",
    "Прозрачность каждой операции на складе"
], Inches(0.8), Inches(4.6), Inches(5.5), Inches(1.5),
    font_size=15, color=MID_GRAY, line_spacing=1.6)

add_screenshot_placeholder(slide, Inches(7.8), Inches(1.5), Inches(5.0), Inches(4.5), "Главный дашборд системы")


# =============================================
# SLIDE 2 — Problem
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 2)

add_text(slide, "ПРОБЛЕМА", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Хаос на складе стоит денег", Inches(0.8), Inches(0.9), Inches(8), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

problems = [
    ("Потери товара", "Никто не знает, где лежит\nнужная деталь"),
    ("Ошибки в остатках", "Система учета расходится\nс реальностью"),
    ("Медленная сборка", "Заказы собираются долго,\nклиенты ждут"),
    ("Нет прозрачности", "Руководитель не видит,\nчто происходит на складе"),
]

for i, (title, desc) in enumerate(problems):
    col = i % 4
    x = Inches(0.8) + col * Inches(3.05)
    y = Inches(2.2)

    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.8), Inches(2.2),
                     fill_color=RGBColor(0x15, 0x15, 0x40))
    card.adjustments[0] = 0.06

    num_bg = add_shape(slide, MSO_SHAPE.OVAL, x + Inches(0.2), y + Inches(0.25),
                       Inches(0.5), Inches(0.5), fill_color=RED_ACCENT)
    add_text(slide, str(i + 1), x + Inches(0.2), y + Inches(0.25),
             Inches(0.5), Inches(0.5), font_size=18, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

    add_text(slide, title, x + Inches(0.2), y + Inches(0.9), Inches(2.4), Inches(0.4),
             font_size=16, color=WHITE, bold=True)
    add_text(slide, desc, x + Inches(0.2), y + Inches(1.35), Inches(2.4), Inches(0.8),
             font_size=12, color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(1.5), Inches(4.8), Inches(10.3), Inches(2.3),
                           "Визуализация типичных проблем склада")


# =============================================
# SLIDE 3 — Solution Overview
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 3)

add_text(slide, "РЕШЕНИЕ", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Один инструмент — полный контроль", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

add_text(slide, "Автосклад объединяет все складские процессы в одном интерфейсе:\nот приемки до отгрузки — без Excel, без хаоса, без потерь.",
         Inches(0.8), Inches(1.9), Inches(5.5), Inches(0.9),
         font_size=15, color=MID_GRAY)

modules = [
    ("Учет товаров", "Артикулы, бренды,\nфото, цены"),
    ("Остатки", "Реальное время,\nрезервы, дефицит"),
    ("Приемка", "Быстрое оформление\nпоступлений"),
    ("Размещение", "Адресное хранение\nпо ячейкам"),
    ("Поиск", "По артикулу, бренду,\nштрихкоду"),
    ("Сборка", "Подбор товаров\nбез ошибок"),
    ("Отгрузка", "Списание, контроль,\nистория"),
    ("Аналитика", "Дашборд, отчеты,\nпрогнозы"),
]

for i, (title, desc) in enumerate(modules):
    row = i // 4
    col = i % 4
    x = Inches(0.8) + col * Inches(1.55)
    y = Inches(3.0) + row * Inches(2.0)

    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.4), Inches(1.7),
                     fill_color=RGBColor(0x15, 0x15, 0x40))
    card.adjustments[0] = 0.08

    num_bg = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                       x + Inches(0.15), y + Inches(0.15),
                       Inches(0.35), Inches(0.35), fill_color=ACCENT)
    num_bg.adjustments[0] = 0.15
    add_text(slide, str(i + 1), x + Inches(0.15), y + Inches(0.15),
             Inches(0.35), Inches(0.35), font_size=14, color=DARK, bold=True, alignment=PP_ALIGN.CENTER)

    add_text(slide, title, x + Inches(0.15), y + Inches(0.6), Inches(1.1), Inches(0.35),
             font_size=13, color=WHITE, bold=True)
    add_text(slide, desc, x + Inches(0.15), y + Inches(0.95), Inches(1.1), Inches(0.6),
             font_size=10, color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(7.3), Inches(2.8), Inches(5.5), Inches(4.2),
                           "Обзор модулей системы")


# =============================================
# SLIDE 4 — Dashboard & Analytics
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 4)

add_text(slide, "ДАШБОРД", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Все показатели — на одном экране", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

metrics = [
    ("Остатки", "Актуальное количество\nтоваров в реальном времени"),
    ("Заказы", "Статусы сборки\nи отгрузки"),
    ("Дефицит", "Позиции с низким\nзапасом"),
    ("Поступления", "Приемки и отгрузки\nза период"),
]

for i, (title, desc) in enumerate(metrics):
    x = Inches(0.8) + i * Inches(1.55)
    y = Inches(2.1)
    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.4), Inches(1.4),
                     fill_color=RGBColor(0x15, 0x15, 0x40))
    card.adjustments[0] = 0.08
    add_text(slide, title, x + Inches(0.15), y + Inches(0.15), Inches(1.1), Inches(0.35),
             font_size=14, color=ACCENT, bold=True)
    add_text(slide, desc, x + Inches(0.15), y + Inches(0.55), Inches(1.1), Inches(0.7),
             font_size=11, color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Скриншот дашборда")

add_text(slide, "Отчеты по движению товара, остаткам, приемке,\nотгрузке, неликвидам и ходовым позициям",
         Inches(0.8), Inches(3.8), Inches(5.5), Inches(0.8),
         font_size=14, color=MID_GRAY)

reports = ["Движение товара", "Инвентаризация", "Неликвиды", "ТОП-товары"]
for i, r in enumerate(reports):
    x = Inches(0.8) + i * Inches(1.55)
    y = Inches(4.8)
    tag = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.4), Inches(0.45),
                    fill_color=PRIMARY)
    tag.adjustments[0] = 0.25
    add_text(slide, r, x, y, Inches(1.4), Inches(0.45),
             font_size=11, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)


# =============================================
# SLIDE 5 — Inventory (Учет товаров)
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 5)

add_text(slide, "УЧЕТ ТОВАРОВ", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Полная карточка каждой детали", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

fields_left = [
    "Название и артикул",
    "Бренд и категория",
    "Количество и статус",
    "Себестоимость и цена",
]
fields_right = [
    "Фото товара",
    "Место хранения",
    "Штрихкод",
    "Комментарии",
]

for i, f in enumerate(fields_left):
    y = Inches(2.2) + i * Inches(0.55)
    dot = add_shape(slide, MSO_SHAPE.OVAL, Inches(1.0), y + Inches(0.08),
                    Inches(0.12), Inches(0.12), fill_color=ACCENT)
    add_text(slide, f, Inches(1.3), y, Inches(2.5), Inches(0.4),
             font_size=14, color=WHITE)

for i, f in enumerate(fields_right):
    y = Inches(2.2) + i * Inches(0.55)
    dot = add_shape(slide, MSO_SHAPE.OVAL, Inches(3.8), y + Inches(0.08),
                    Inches(0.12), Inches(0.12), fill_color=PRIMARY_LIGHT)
    add_text(slide, f, Inches(4.1), y, Inches(2.5), Inches(0.4),
             font_size=14, color=WHITE)

add_text(slide, "Быстрая идентификация по фото помогает\nизбежать ошибок с похожими деталями",
         Inches(0.8), Inches(4.8), Inches(5.5), Inches(0.8),
         font_size=13, color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Карточка товара")


# =============================================
# SLIDE 6 — Stock Control (Остатки)
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 6)

add_text(slide, "ОСТАТКИ", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Реальные цифры в реальном времени", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

stock_items = [
    ("На складе", "Фактическое количество\nкаждой позиции", ACCENT),
    ("Резерв", "Зарезервировано\nпод заказы", PRIMARY_LIGHT),
    ("Доступно", "Свободно к продаже\nили отгрузке", ORANGE),
    ("Дефицит", "Позиции, которые\nзаканчиваются", RED_ACCENT),
]

for i, (title, desc, color) in enumerate(stock_items):
    x = Inches(0.8) + i * Inches(1.55)
    y = Inches(2.2)

    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.4), Inches(1.8),
                     fill_color=RGBColor(0x15, 0x15, 0x40))
    card.adjustments[0] = 0.08

    indicator = add_shape(slide, MSO_SHAPE.RECTANGLE, x + Inches(0.15), y + Inches(0.15),
                          Inches(1.1), Inches(0.06), fill_color=color)

    add_text(slide, title, x + Inches(0.15), y + Inches(0.4), Inches(1.1), Inches(0.35),
             font_size=14, color=color, bold=True)
    add_text(slide, desc, x + Inches(0.15), y + Inches(0.8), Inches(1.1), Inches(0.8),
             font_size=11, color=MID_GRAY)

add_text(slide, "Уведомления о низких остатках\nне дадут пропустить дефицит",
         Inches(0.8), Inches(4.4), Inches(5.5), Inches(0.7),
         font_size=14, color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Экран остатков")


# =============================================
# SLIDE 7 — Receiving & Placement (Приемка и Размещение)
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 7)

add_text(slide, "ПРИЕМКА И РАЗМЕЩЕНИЕ", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "От ворот склада — до ячейки", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

# Receiving
add_text(slide, "Приемка", Inches(0.8), Inches(2.1), Inches(2.5), Inches(0.4),
         font_size=18, color=ACCENT, bold=True)
recv_items = [
    "Создание приходной операции",
    "Добавление новых товаров",
    "Указание поставщика и даты",
    "Проверка по накладной",
]
for i, item in enumerate(recv_items):
    y = Inches(2.6) + i * Inches(0.45)
    add_shape(slide, MSO_SHAPE.CHEVRON, Inches(0.8), y + Inches(0.05),
              Inches(0.25), Inches(0.25), fill_color=ACCENT)
    add_text(slide, item, Inches(1.2), y, Inches(2.5), Inches(0.35),
             font_size=12, color=WHITE)

# Placement
add_text(slide, "Размещение", Inches(3.8), Inches(2.1), Inches(2.5), Inches(0.4),
         font_size=18, color=PRIMARY_LIGHT, bold=True)
place_items = [
    "Адресное хранение",
    "Зоны, ряды, стеллажи, полки",
    "Перемещение между ячейками",
    "Контроль расположения",
]
for i, item in enumerate(place_items):
    y = Inches(2.6) + i * Inches(0.45)
    add_shape(slide, MSO_SHAPE.CHEVRON, Inches(3.8), y + Inches(0.05),
              Inches(0.25), Inches(0.25), fill_color=PRIMARY_LIGHT)
    add_text(slide, item, Inches(4.2), y, Inches(2.5), Inches(0.35),
             font_size=12, color=WHITE)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Интерфейс приемки товара")


# =============================================
# SLIDE 8 — Search & Order Assembly
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 8)

add_text(slide, "ПОИСК И СБОРКА", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Находите и собирайте за минуты", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

# Search section
add_text(slide, "Поиск", Inches(0.8), Inches(2.1), Inches(2.5), Inches(0.4),
         font_size=18, color=ACCENT, bold=True)
search_tags = ["Артикул", "Название", "Бренд", "Штрихкод", "Категория", "Ячейка"]
for i, tag in enumerate(search_tags):
    row = i // 3
    col = i % 3
    x = Inches(0.8) + col * Inches(1.1)
    y = Inches(2.6) + row * Inches(0.5)
    t = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.0), Inches(0.38),
                  fill_color=RGBColor(0x15, 0x15, 0x40), line_color=MID_GRAY, line_width=Pt(0.75))
    t.adjustments[0] = 0.3
    add_text(slide, tag, x, y, Inches(1.0), Inches(0.38),
             font_size=11, color=WHITE, alignment=PP_ALIGN.CENTER)

# Assembly section
add_text(slide, "Сборка заказов", Inches(0.8), Inches(4.0), Inches(5), Inches(0.4),
         font_size=18, color=ACCENT, bold=True)

assembly_steps = [
    ("Заказ", "Создание\nзаказа"),
    ("Подбор", "Подбор\nтоваров"),
    ("Резерв", "Резервирование\nна складе"),
    ("Готово", "Отметка\nо готовности"),
]

for i, (title, desc) in enumerate(assembly_steps):
    x = Inches(0.8) + i * Inches(1.55)
    y = Inches(4.5)

    circle = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.3), Inches(1.0),
                       fill_color=RGBColor(0x15, 0x15, 0x40))
    circle.adjustments[0] = 0.1

    step_num = add_shape(slide, MSO_SHAPE.OVAL, x + Inches(0.45), y + Inches(0.1),
                         Inches(0.4), Inches(0.4), fill_color=PRIMARY_LIGHT)
    add_text(slide, str(i + 1), x + Inches(0.45), y + Inches(0.1),
             Inches(0.4), Inches(0.4), font_size=14, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

    add_text(slide, title, x + Inches(0.1), y + Inches(0.55), Inches(1.1), Inches(0.4),
             font_size=11, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

    if i < len(assembly_steps) - 1:
        add_shape(slide, MSO_SHAPE.RIGHT_ARROW, x + Inches(1.35), y + Inches(0.3),
                  Inches(0.2), Inches(0.15), fill_color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Интерфейс сборки заказов")


# =============================================
# SLIDE 9 — Shipping & Inventory (Отгрузка и Инвентаризация)
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 9)

add_text(slide, "ОТГРУЗКА И ИНВЕНТАРИЗАЦИЯ", Inches(0.8), Inches(0.5), Inches(6), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Контроль на каждом этапе", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

# Shipping
ship_card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                      Inches(0.8), Inches(2.2), Inches(2.8), Inches(3.0),
                      fill_color=RGBColor(0x15, 0x15, 0x40))
ship_card.adjustments[0] = 0.05
add_text(slide, "Отгрузка", Inches(1.0), Inches(2.4), Inches(2.4), Inches(0.4),
         font_size=18, color=ACCENT, bold=True)
ship_items = [
    "Факт отгрузки",
    "Списание остатков",
    "Дата, время, получатель",
    "История отгрузок",
    "Статус заказа",
]
for i, item in enumerate(ship_items):
    y = Inches(2.9) + i * Inches(0.4)
    add_text(slide, f"  {item}", Inches(1.0), y, Inches(2.4), Inches(0.35),
             font_size=12, color=WHITE)

# Inventory
inv_card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                     Inches(3.9), Inches(2.2), Inches(2.8), Inches(3.0),
                     fill_color=RGBColor(0x15, 0x15, 0x40))
inv_card.adjustments[0] = 0.05
add_text(slide, "Инвентаризация", Inches(4.1), Inches(2.4), Inches(2.4), Inches(0.4),
         font_size=18, color=PRIMARY_LIGHT, bold=True)
inv_items = [
    "Сверка остатков",
    "Фиксация расхождений",
    "Корректировка",
    "История пересчетов",
    "Отчеты по недостачам",
]
for i, item in enumerate(inv_items):
    y = Inches(2.9) + i * Inches(0.4)
    add_text(slide, f"  {item}", Inches(4.1), y, Inches(2.4), Inches(0.35),
             font_size=12, color=WHITE)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Экран отгрузки")


# =============================================
# SLIDE 10 — Integrations
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 10)

add_text(slide, "ИНТЕГРАЦИИ", Inches(0.8), Inches(0.5), Inches(5), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Работает с вашей экосистемой", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

integrations = [
    ("1С", "Обмен товарами, остатками,\nценами, заказами\nи документами", ACCENT, "Бухгалтерия"),
    ("WhatsApp", "Уведомления клиентам\nо готовности заказа\nи статусе отгрузки", PRIMARY_LIGHT, "Коммуникация"),
    ("Сайт / Витрина", "Актуальные остатки и цены\nна витрине, автообновление\nкарточек товаров", ORANGE, "Продажи"),
]

for i, (title, desc, color, subtitle) in enumerate(integrations):
    x = Inches(0.8) + i * Inches(2.15)
    y = Inches(2.2)

    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.0), Inches(3.0),
                     fill_color=RGBColor(0x15, 0x15, 0x40))
    card.adjustments[0] = 0.05

    indicator = add_shape(slide, MSO_SHAPE.RECTANGLE, x + Inches(0.2), y + Inches(0.2),
                          Inches(1.6), Inches(0.06), fill_color=color)

    add_text(slide, title, x + Inches(0.2), y + Inches(0.5), Inches(1.6), Inches(0.4),
             font_size=20, color=WHITE, bold=True)
    add_text(slide, subtitle, x + Inches(0.2), y + Inches(0.9), Inches(1.6), Inches(0.3),
             font_size=11, color=color, bold=True)
    add_text(slide, desc, x + Inches(0.2), y + Inches(1.3), Inches(1.6), Inches(1.2),
             font_size=11, color=MID_GRAY)

add_screenshot_placeholder(slide, Inches(7.3), Inches(2.0), Inches(5.5), Inches(4.5),
                           "Настройка интеграций")


# =============================================
# SLIDE 11 — Security & Roles
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_slide_number(slide, 11)

add_text(slide, "БЕЗОПАСНОСТЬ И КОНТРОЛЬ", Inches(0.8), Inches(0.5), Inches(6), Inches(0.5),
         font_size=12, color=ACCENT, bold=True)
add_text(slide, "Каждое действие — под контролем", Inches(0.8), Inches(0.9), Inches(10), Inches(0.8),
         font_size=36, color=WHITE, bold=True)
add_accent_line(slide, Inches(0.8), Inches(1.65), Inches(2.0))

# Roles
add_text(slide, "Роли", Inches(0.8), Inches(2.1), Inches(2.5), Inches(0.4),
         font_size=18, color=ACCENT, bold=True)
roles = ["Администратор", "Кладовщик", "Менеджер", "Руководитель", "Оператор"]
for i, role in enumerate(roles):
    y = Inches(2.6) + i * Inches(0.4)
    badge = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                      Inches(0.8), y, Inches(1.8), Inches(0.33),
                      fill_color=RGBColor(0x15, 0x15, 0x40), line_color=PRIMARY_LIGHT, line_width=Pt(0.75))
    badge.adjustments[0] = 0.3
    add_text(slide, role, Inches(0.8), y, Inches(1.8), Inches(0.33),
             font_size=11, color=WHITE, alignment=PP_ALIGN.CENTER)

# History
add_text(slide, "История действий", Inches(3.3), Inches(2.1), Inches(3), Inches(0.4),
         font_size=18, color=PRIMARY_LIGHT, bold=True)
history_items = [
    "Кто принял товар",
    "Кто переместил",
    "Кто собрал заказ",
    "Кто изменил остаток",
    "Кто отгрузил",
]
for i, item in enumerate(history_items):
    y = Inches(2.6) + i * Inches(0.4)
    add_text(slide, f"  {item}", Inches(3.3), y, Inches(3.0), Inches(0.35),
             font_size=12, color=WHITE)

# Notifications subtitle
add_text(slide, "Уведомления", Inches(0.8), Inches(4.7), Inches(3.0), Inches(0.4),
         font_size=16, color=ORANGE, bold=True)
notif_items = ["Низкие остатки", "Новые заказы", "Расхождения", "Задержки"]
for i, n in enumerate(notif_items):
    x = Inches(0.8) + i * Inches(1.55)
    y = Inches(5.2)
    tag = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(1.4), Inches(0.38),
                    fill_color=RGBColor(0x15, 0x15, 0x40), line_color=ORANGE, line_width=Pt(0.75))
    tag.adjustments[0] = 0.3
    add_text(slide, n, x, y, Inches(1.4), Inches(0.38),
             font_size=11, color=WHITE, alignment=PP_ALIGN.CENTER)

add_screenshot_placeholder(slide, Inches(7.0), Inches(0.8), Inches(5.8), Inches(6.0),
                           "Управление ролями и логи")


# =============================================
# SLIDE 12 — CTA
# =============================================
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)

add_gradient_bar(slide, Emu(0), Inches(7.44), Inches(13.333), Inches(0.06),
                 (0x00, 0xE6, 0x76), (0x1E, 0x88, 0xE5))

add_text(slide, "АВТОСКЛАД", Inches(0.8), Inches(1.8), Inches(11.5), Inches(1.0),
         font_size=52, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)
add_accent_line(slide, Inches(5.5), Inches(2.8), Inches(2.3))

add_text(slide, "Порядок на складе начинается с системы",
         Inches(0.8), Inches(3.1), Inches(11.5), Inches(0.7),
         font_size=24, color=RGBColor(0xB0, 0xBE, 0xC5), alignment=PP_ALIGN.CENTER)

benefits = [
    "Полный контроль остатков",
    "Быстрая сборка заказов",
    "Адресное хранение",
    "Интеграция с 1С",
]
for i, b in enumerate(benefits):
    x = Inches(2.5) + i * Inches(2.2)
    y = Inches(4.2)
    tag = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.0), Inches(0.5),
                    fill_color=RGBColor(0x15, 0x15, 0x40), line_color=ACCENT, line_width=Pt(1))
    tag.adjustments[0] = 0.3
    add_text(slide, b, x, y, Inches(2.0), Inches(0.5),
             font_size=13, color=WHITE, bold=True, alignment=PP_ALIGN.CENTER)

cta_btn = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(4.5), Inches(5.3), Inches(4.3), Inches(0.8),
                    fill_color=ACCENT)
cta_btn.adjustments[0] = 0.3
add_text(slide, "Запросить демонстрацию",
         Inches(4.5), Inches(5.3), Inches(4.3), Inches(0.8),
         font_size=20, color=DARK, bold=True, alignment=PP_ALIGN.CENTER)

add_text(slide, "info@autosklad.ru   |   autosklad.ru",
         Inches(0.8), Inches(6.4), Inches(11.5), Inches(0.5),
         font_size=14, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

# Save
prs.save("/home/user/test/Автосклад_Презентация.pptx")
print("Presentation saved successfully!")
