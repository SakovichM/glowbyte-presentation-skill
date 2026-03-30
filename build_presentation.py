#!/usr/bin/env python3
"""
Генератор презентации: ИИ-агенты для автоматизации DBA Greenplum
Дизайн-система GlowByte.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import os

# ══════════════════════════════════════════════════════════
# ДИЗАЙН-СИСТЕМА GLOWBYTE
# ══════════════════════════════════════════════════════════

# Цвета
ORANGE        = RGBColor(0xFE, 0x69, 0x00)  # Primary accent
ORANGE_WARM   = RGBColor(0xFE, 0xAF, 0x00)  # Secondary accent
TEAL          = RGBColor(0x33, 0x7D, 0x76)   # Panels, structure
DARK_BLUE     = RGBColor(0x33, 0x49, 0x7D)   # Icons, sections
DARK_TEXT      = RGBColor(0x3B, 0x40, 0x47)   # Main text
BLACK         = RGBColor(0x00, 0x00, 0x00)
WHITE         = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG      = RGBColor(0xF5, 0xF5, 0xF5)   # Light card background
MUTED_GRAY    = RGBColor(0x52, 0x6E, 0x7B)

# Шрифты
FONT          = "Montserrat"
FONT_MEDIUM   = "Montserrat Medium"

# Размеры шрифтов (из шаблона)
TITLE_SIZE    = Pt(20)
SUBTITLE_SIZE = Pt(13.7)
BODY_SIZE     = Pt(11.3)
BODY_SM_SIZE  = Pt(11)
NUMBER_SIZE   = Pt(24)
SMALL_SIZE    = Pt(9)

# Бордюры
BORDER_THIN   = 9525    # 0.75pt
BORDER_THICK  = 19050   # 1.5pt

# Позиции повторяющихся элементов
LOGO_POS   = (8112637, 249613)
LOGO_SIZE  = (921150, 571275)
TRI_POS    = (6, 4528670)
TRI_SIZE   = (266700, 622300)
CHEV_POS   = (7662685, 3649662)
CHEV_SIZE  = (410400, 2380319)

# Позиции заголовков
TITLE_X    = 789375
TITLE_Y    = 180400
TITLE_W    = 5964000
TITLE_H    = 500000
SUB_Y      = 718450
SUB_H      = 387300

ASSETS = "_template_assets"


# ══════════════════════════════════════════════════════════
# HELPER FUNCTIONS
# ══════════════════════════════════════════════════════════

def add_branding(slide):
    """Добавляет логотип, шевроны и треугольники на контентный слайд."""
    for path, pos, size in [
        (f"{ASSETS}/slide4_img6.png", LOGO_POS, LOGO_SIZE),
        (f"{ASSETS}/slide4_img4.png", TRI_POS, TRI_SIZE),
        (f"{ASSETS}/slide4_img5.png", CHEV_POS, CHEV_SIZE),
    ]:
        if os.path.exists(path):
            slide.shapes.add_picture(path, pos[0], pos[1], size[0], size[1])


def set_font(run, name=FONT, size=BODY_SIZE, bold=False, color=DARK_TEXT):
    """Настраивает шрифт run."""
    run.font.name = name
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = color


def add_title(slide, text, subtitle=None):
    """Заголовок слайда в стиле шаблона."""
    txb = slide.shapes.add_textbox(Emu(TITLE_X), Emu(TITLE_Y), Emu(TITLE_W), Emu(TITLE_H))
    tf = txb.text_frame
    tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    set_font(r, FONT, TITLE_SIZE, bold=True, color=DARK_TEXT)
    r.text = text

    if subtitle:
        txb2 = slide.shapes.add_textbox(Emu(TITLE_X), Emu(SUB_Y), Emu(TITLE_W + 2000000), Emu(SUB_H))
        tf2 = txb2.text_frame
        tf2.word_wrap = True
        r2 = tf2.paragraphs[0].add_run()
        set_font(r2, FONT, SUBTITLE_SIZE, bold=True, color=DARK_TEXT)
        r2.text = subtitle


def add_textbox(slide, x, y, w, h, items, size=BODY_SIZE, color=DARK_TEXT,
                font_name=FONT_MEDIUM, bold=False, align=PP_ALIGN.LEFT, bullet=False):
    """Текстовый блок с пунктами."""
    txb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tf = txb.text_frame
    tf.word_wrap = True

    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(3)

        if isinstance(item, tuple):
            # (bold_part, normal_part)
            rb = p.add_run()
            set_font(rb, FONT, size, bold=True, color=color)
            rb.text = item[0]
            rn = p.add_run()
            set_font(rn, font_name, size, bold=False, color=color)
            rn.text = item[1]
        else:
            prefix = "\u2022  " if bullet else ""
            r = p.add_run()
            set_font(r, font_name, size, bold=bold, color=color)
            r.text = prefix + item
    return txb


def add_rect(slide, x, y, w, h, fill_color=None, border_color=None, border_width=BORDER_THIN):
    """Прямоугольник."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(y), Emu(w), Emu(h))
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = border_width
    else:
        shape.line.fill.background()
    return shape


def add_circle(slide, x, y, size, fill_color, border_color=None, border_width=BORDER_THICK):
    """Круг."""
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, Emu(x), Emu(y), Emu(size), Emu(size))
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = border_width
    else:
        shape.line.fill.background()
    return shape


def add_vline(slide, x, y, h, color=ORANGE, width=BORDER_THICK):
    """Вертикальная линия-разделитель в стиле шаблона."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(y), Emu(width), Emu(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_number(slide, x, y, num_text, color=TEAL):
    """Крупный номер этапа (как 01, 02... в шаблоне)."""
    txb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(683700), Emu(439500))
    tf = txb.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    r = p.add_run()
    set_font(r, FONT, NUMBER_SIZE, bold=False, color=color)
    r.text = num_text
    return txb


def add_section_icon(slide, x, y, variant="orange"):
    """Иконка секции (квадрат + четверть-круга)."""
    fname = f"{ASSETS}/slide4_img1.png" if variant == "orange" else f"{ASSETS}/slide4_img2.png"
    if os.path.exists(fname):
        slide.shapes.add_picture(fname, Emu(x), Emu(y), Emu(501600), Emu(501600))


# ══════════════════════════════════════════════════════════
# СЛАЙДЫ
# ══════════════════════════════════════════════════════════

def build():
    template = "Шаблон презентации/BurgerKing + GBC + GreenPlum.pptx"
    prs = Presentation(template)

    # Удаляем существующие слайды
    NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(NS_R + "id")
        if rId:
            try:
                prs.part.drop_rel(rId)
            except KeyError:
                pass
        sldIdLst.remove(sldId)

    # BLANK layout
    blank = None
    for layout in prs.slide_layouts:
        if layout.name == "BLANK":
            blank = layout
            break
    if not blank:
        blank = prs.slide_layouts[-1]

    # ──────────────────────────────────────────
    # СЛАЙД 1: ТИТУЛЬНЫЙ
    # ──────────────────────────────────────────
    s1 = prs.slides.add_slide(blank)

    # Декоративные круги (правая часть, как в layout28)
    add_circle(s1, 7691028, -101538, 2905800, None, border_color=BLACK, border_width=BORDER_THICK)
    add_circle(s1, 8028960, 236394, 2229900, None, border_color=BLACK, border_width=BORDER_THICK)
    add_circle(s1, 7338060, 3230360, 3337800, TEAL)
    add_circle(s1, 8610391, 817825, 1067100, TEAL)
    add_circle(s1, 8331739, 4292608, 1350300, ORANGE)

    # Концентрические дуги
    arcs_path = f"{ASSETS}/layout_image12.png"
    if os.path.exists(arcs_path):
        s1.shapes.add_picture(arcs_path, Emu(5476009), Emu(-1679566), Emu(2113510), Emu(4251316))

    # Логотип GlowByte (крупный)
    logo_big = f"{ASSETS}/layout_image15.png"
    if os.path.exists(logo_big):
        s1.shapes.add_picture(logo_big, Emu(4259461), Emu(420142), Emu(1484866), Emu(387356))

    # Логотип компактный (правый верх)
    logo_small = f"{ASSETS}/layout_image17.png"
    if os.path.exists(logo_small):
        s1.shapes.add_picture(logo_small, Emu(7706825), Emu(2515042), Emu(903565), Emu(458330))

    # Точечная сетка
    dots = f"{ASSETS}/layout_image20.png"
    if os.path.exists(dots):
        s1.shapes.add_picture(dots, Emu(445039), Emu(650000), Emu(1484866), Emu(387356))

    # Заголовок
    txb = s1.shapes.add_textbox(Emu(445040), Emu(1894717), Emu(3943200), Emu(994200))
    tf = txb.text_frame
    tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    set_font(r, FONT, Pt(28), bold=True, color=DARK_TEXT)
    r.text = "ИИ-агенты для\nавтоматизации DBA\nGreenplum"

    # Подзаголовок
    txb2 = s1.shapes.add_textbox(Emu(445294), Emu(3082529), Emu(3943200), Emu(982500))
    tf2 = txb2.text_frame
    tf2.word_wrap = True
    p = tf2.paragraphs[0]
    r2 = p.add_run()
    set_font(r2, FONT_MEDIUM, Pt(14), color=DARK_TEXT)
    r2.text = "Мониторинг, сопровождение\nи оптимизация Greenplum\nна базе ИИ"
    p2 = tf2.add_paragraph()
    p2.space_before = Pt(16)
    r3 = p2.add_run()
    set_font(r3, FONT, Pt(11), color=MUTED_GRAY)
    r3.text = "Предложение для Сбера"

    # ──────────────────────────────────────────
    # СЛАЙД 2: ПРОБЛЕМА
    # ──────────────────────────────────────────
    s2 = prs.slides.add_slide(blank)
    add_branding(s2)

    # Бордюр контентной области (как на slide2 шаблона)
    add_rect(s2, 660710, 807068, 7827300, 3801300, border_color=ORANGE, border_width=BORDER_THIN)

    add_title(s2, "Проблемы текущего подхода")

    problems = [
        ("Медленная реакция на алерты\n",
         "Ручной triage: инженер тратит 15-30 мин на сбор контекста. MTTR растёт"),
        ("Шум мониторинга\n",
         "Флапперы, дубли, неоптимальные пороги — команда теряет доверие к алертам"),
        ("Потеря знаний при ротации\n",
         "Нет единых runbook'ов, каждый инженер разбирает инциденты по-своему"),
        ("Рутина регламентных операций\n",
         "Health-check, контроль дисков, статистика, гигиена сессий — отнимают время"),
        ("Нет системного процесса оптимизации\n",
         "Проблемные запросы не видны: нет цикла «нашли → объяснили → оптимизировали → замерили»"),
    ]

    y = 950000
    for i, (title, desc) in enumerate(problems):
        # Оранжевая точка-маркер
        dot = s2.shapes.add_shape(MSO_SHAPE.OVAL, Emu(790000), Emu(y + i * 680000 + 55000), Emu(110000), Emu(110000))
        dot.fill.solid()
        dot.fill.fore_color.rgb = ORANGE
        dot.line.fill.background()

        add_textbox(s2, 1020000, y + i * 680000, 7200000, 650000,
                    [(title, desc)], size=BODY_SM_SIZE)

    # ──────────────────────────────────────────
    # СЛАЙД 3: РЕШЕНИЕ — ОБЗОР С ЛЕВОЙ ПАНЕЛЬЮ
    # ──────────────────────────────────────────
    s3 = prs.slides.add_slide(blank)
    add_branding(s3)

    # Левая teal-панель (как slide3 шаблона)
    add_rect(s3, -47200, -31450, 2724900, 5200000, fill_color=TEAL, border_color=TEAL)

    # Декоративные контурные круги на панели (как в шаблоне)
    for cx, cy, cs in [(-665325, -704587, 1691400), (-512025, -551287, 1384800),
                        (-411975, -451237, 1184700), (-265725, -304987, 892200),
                        (-106575, -145837, 573900)]:
        add_circle(s3, cx, cy, cs, None, border_color=WHITE, border_width=BORDER_THICK)

    # Белый заполненный круг (декор)
    add_circle(s3, 1520708, 900601, 1068664, WHITE)
    add_circle(s3, 1197462, 720350, 573900, None, border_color=WHITE, border_width=BORDER_THICK)
    add_circle(s3, 1255989, 740174, 534226, None, border_color=TEAL, border_width=BORDER_THICK)

    # Текст на панели
    add_textbox(s3, 137550, 1303900, 2363400, 2611800, [
        "Решение.",
        "",
        "ИИ-агент как",
        "инженер-аналитик.",
        "",
        "Read-only first.",
    ], size=Pt(22), color=WHITE, font_name=FONT, bold=True)

    # Правая часть — три уровня автоматизации
    # Номера + вертикальные линии + описания (как в шаблоне slide3)
    items = [
        ("01", "Полная автоматизация агентом",
         "Классификация алертов, сбор контекста, health-check, отчёты, поиск проблемных запросов"),
        ("02", "Агент готовит — человек подтверждает",
         "VACUUM/ANALYZE, изменения конфигов, завершение сессий, операции с партициями, внедрение SQL"),
        ("03", "Человек по инструкции агента",
         "gpstop/gpstart, сетевые изменения, DDL с AccessExclusive, failover, weekly window"),
    ]

    base_y = 750458
    step_y = 875259
    for i, (num, title, desc) in enumerate(items):
        iy = base_y + i * step_y

        # Номер
        add_number(s3, 2895509, iy, num, color=TEAL)

        # Вертикальная оранжевая линия
        add_vline(s3, 3411200, iy + 45000, 349200, ORANGE, BORDER_THICK)

        # Заголовок
        add_textbox(s3, 3689576, iy - 30000, 4500000, 280000,
                    [title], size=Pt(14), font_name=FONT, bold=True, color=DARK_TEXT)

        # Описание
        add_textbox(s3, 3689576, iy + 260000, 4500000, 500000,
                    [desc], size=BODY_SM_SIZE, color=MUTED_GRAY)

    # ──────────────────────────────────────────
    # СЛАЙД 4: МОНИТОРИНГ И АЛЕРТЫ (Блок 05)
    # ──────────────────────────────────────────
    s4 = prs.slides.add_slide(blank)
    add_branding(s4)
    add_title(s4, "Мониторинг и реакция на алерты",
              "Блок 1: от алерта до инструкции за минуты, а не часы")

    # Бордюр контентной области
    add_rect(s4, 660710, 1100000, 7827300, 3600000, border_color=ORANGE, border_width=BORDER_THIN)

    cards = [
        ("orange", "Alert Triage", [
            "Авто-классификация: infra / GP / query / ETL",
            "Приоритизация: critical / high / medium",
            "Карточка инцидента + план проверок",
        ]),
        ("blue", "Диагностика по метрикам", [
            "Контекст до/после алерта (Prometheus)",
            "Top запросов по p95 из metricdb",
            "Spill, очереди RG, всплески ошибок",
        ]),
        ("orange", "Диагностика по логам (ELK)", [
            "Поиск OOM, FS read-only, FTS events",
            "Auth / connection / interconnect ошибки",
            "Привязка событий к таймлайну",
        ]),
        ("blue", "Runbook-ассистент", [
            "Пошаговые инструкции L1/L2",
            "Ссылки на Grafana / SDP Beholder / ELK",
            "Критерии «починилось» и эскалация",
        ]),
        ("orange", "Анти-флаппер", [
            "Выявление шумных алертов",
            "Корректировка порогов, группировка",
            "Ожидаемый эффект от изменений",
        ]),
        ("blue", "Регулярные отчёты", [
            "Топ алертов по частоте и простоям",
            "Тренды дисков и роста данных",
            "Action items для команды",
        ]),
    ]

    card_w = 2400000
    card_h = 1550000
    gap_x = 130000
    gap_y = 100000
    sx = 750000
    sy = 1200000

    for i, (variant, title, bullets) in enumerate(cards):
        row, col = divmod(i, 3)
        cx = sx + col * (card_w + gap_x)
        cy = sy + row * (card_h + gap_y)

        # Иконка
        add_section_icon(s4, cx + 30000, cy + 30000, variant)

        # Заголовок карточки
        add_textbox(s4, cx + 560000, cy + 80000, card_w - 600000, 350000,
                    [title], size=SUBTITLE_SIZE, font_name=FONT, bold=True, color=DARK_TEXT)

        # Буллеты
        add_textbox(s4, cx + 80000, cy + 520000, card_w - 160000, card_h - 560000,
                    bullets, size=SMALL_SIZE, color=DARK_TEXT, bullet=True)

    # ──────────────────────────────────────────
    # СЛАЙД 5: РЕГЛАМЕНТНЫЕ ОПЕРАЦИИ (Блок 07)
    # ──────────────────────────────────────────
    s5 = prs.slides.add_slide(blank)
    add_branding(s5)
    add_title(s5, "Регламентные операции и гигиена",
              "Блок 2: профилактика вместо тушения пожаров")

    add_rect(s5, 660710, 1100000, 7827300, 3600000, border_color=ORANGE, border_width=BORDER_THIN)

    cards5 = [
        ("orange", "Ежедневный health-check", [
            "Master/segments up, FTS state",
            "Disk / IO / memory / swap (Prometheus)",
            "Аномалии: ошибки, длинные запросы",
        ]),
        ("blue", "Еженедельный регламент", [
            "План работ на неделю по кластерам",
            "Чек-лист «до/после» для валидации",
            "Операции в weekly window",
        ]),
        ("orange", "Гигиена статистики", [
            "Таблицы с устаревшей статистикой",
            "План-регрессии по метрикам",
            "Безопасный план ANALYZE",
        ]),
        ("blue", "Контроль дисков и capacity", [
            "Тренды и прогноз до заполнения",
            "Быстрорастущие объекты / схемы",
            "Action items: чистка, retention",
        ]),
        ("orange", "Сессии, партиции, логи", [
            "Idle in transaction, зависшие сессии",
            "Жизненный цикл партиций (ETL)",
            "Сжатие / очистка GP логов",
        ]),
        ("blue", "Workload и мониторинг", [
            "Профиль нагрузки по времени",
            "Рекомендации по ресурсным группам",
            "Проверка целостности мониторинга",
        ]),
    ]

    for i, (variant, title, bullets) in enumerate(cards5):
        row, col = divmod(i, 3)
        cx = sx + col * (card_w + gap_x)
        cy = sy + row * (card_h + gap_y)
        add_section_icon(s5, cx + 30000, cy + 30000, variant)
        add_textbox(s5, cx + 560000, cy + 80000, card_w - 600000, 350000,
                    [title], size=SUBTITLE_SIZE, font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s5, cx + 80000, cy + 520000, card_w - 160000, card_h - 560000,
                    bullets, size=SMALL_SIZE, color=DARK_TEXT, bullet=True)

    # ──────────────────────────────────────────
    # СЛАЙД 6: ИНЦИДЕНТЫ (Блок 09) — с левой панелью
    # ──────────────────────────────────────────
    s6 = prs.slides.add_slide(blank)
    add_branding(s6)

    # Левая teal-панель
    add_rect(s6, -47200, -31450, 2724900, 5200000, fill_color=TEAL, border_color=TEAL)

    # Декоративные круги (на панели)
    for cx, cy, cs in [(-665325, -704587, 1691400), (-512025, -551287, 1384800),
                        (-411975, -451237, 1184700)]:
        add_circle(s6, cx, cy, cs, None, border_color=WHITE, border_width=BORDER_THICK)
    add_circle(s6, 1520708, 900601, 1068664, WHITE)

    # Текст на панели
    add_textbox(s6, 137550, 1100000, 2363400, 2800000, [
        "Инциденты.",
        "",
        "Triage и",
        "диагностика.",
        "",
        "Единый процесс",
        "реагирования.",
    ], size=Pt(22), color=WHITE, font_name=FONT, bold=True)

    # Правая часть — сценарии
    scenarios = [
        ("01", "Segment down / FTS degraded",
         "Хост, диск, OOM, сеть — гипотезы + чек-лист"),
        ("02", "Master / Standby failover",
         "Таймлайн, корреляции, проверка целостности"),
        ("03", "Interconnect деградация",
         "Сетевые метрики, MTU, фрагментация"),
        ("04", "Performance incident",
         "CPU/IO/spill/lock — топ подозреваемых запросов"),
        ("05", "Disk pressure / FS issues",
         "Mountpoints, тренд, виновник, рекомендации"),
    ]

    base_y = 550000
    step_y = 830000
    for i, (num, title, desc) in enumerate(scenarios):
        iy = base_y + i * step_y
        add_number(s6, 2895509, iy, num, color=TEAL)
        add_vline(s6, 3411200, iy + 45000, 349200, ORANGE, BORDER_THICK)
        add_textbox(s6, 3689576, iy - 20000, 4800000, 280000,
                    [title], size=Pt(14), font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s6, 3689576, iy + 270000, 4800000, 400000,
                    [desc], size=BODY_SM_SIZE, color=MUTED_GRAY)

    # Карточка инцидента (внизу справа)
    add_rect(s6, 3500000, 4300000, 5200000, 700000, fill_color=LIGHT_BG)
    add_textbox(s6, 3600000, 4320000, 5000000, 650000, [
        ("Единая карточка: ", "ID, симптомы, severity, evidence pack, гипотезы, план, критерии восстановления"),
    ], size=SMALL_SIZE, color=DARK_TEXT)

    # ──────────────────────────────────────────
    # СЛАЙД 7: ОПТИМИЗАЦИЯ ЗАПРОСОВ (Блок 10) — с левой панелью
    # ──────────────────────────────────────────
    s7 = prs.slides.add_slide(blank)
    add_branding(s7)

    # Левая teal-панель
    add_rect(s7, -47200, -31450, 2724900, 5200000, fill_color=DARK_BLUE, border_color=DARK_BLUE)

    for cx, cy, cs in [(-665325, -704587, 1691400), (-512025, -551287, 1384800),
                        (-411975, -451237, 1184700)]:
        add_circle(s7, cx, cy, cs, None, border_color=WHITE, border_width=BORDER_THICK)
    add_circle(s7, 1520708, 900601, 1068664, WHITE)

    add_textbox(s7, 137550, 1100000, 2363400, 2800000, [
        "Оптимизация",
        "запросов.",
        "",
        "Query",
        "Optimization",
        "as a Service.",
    ], size=Pt(22), color=WHITE, font_name=FONT, bold=True)

    # Правая часть — pipeline этапов
    steps = [
        ("01", "Discovery metricdb",
         "Схема, ключи, шаблоны SQL, универсальный view"),
        ("02", "Поиск кандидатов",
         "«Тормозит бизнес» (p95/p99) + «Токсичная нагрузка» (IO/motion/catalog)"),
        ("03", "EXPLAIN-диагноз",
         "Seq Scan, Redistribute Motion, спиллы, кардинальность"),
        ("04", "План оптимизации",
         "Переписывание SQL, motion, статистики, партиции, индексы"),
        ("05", "Измерение эффекта",
         "До/после по metricdb, регрессионный контроль"),
    ]

    base_y = 550000
    step_y = 830000
    for i, (num, title, desc) in enumerate(steps):
        iy = base_y + i * step_y
        add_number(s7, 2895509, iy, num, color=DARK_BLUE)
        add_vline(s7, 3411200, iy + 45000, 349200, ORANGE, BORDER_THICK)
        add_textbox(s7, 3689576, iy - 20000, 4800000, 280000,
                    [title], size=Pt(14), font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s7, 3689576, iy + 270000, 4800000, 400000,
                    [desc], size=BODY_SM_SIZE, color=MUTED_GRAY)

    # ──────────────────────────────────────────
    # СЛАЙД 8: МОДЕЛЬ БЕЗОПАСНОСТИ
    # ──────────────────────────────────────────
    s8 = prs.slides.add_slide(blank)
    add_branding(s8)
    add_title(s8, "Модель безопасности",
              "Read-only first — безопасность заложена в архитектуру")

    add_rect(s8, 660710, 1100000, 7827300, 3600000, border_color=ORANGE, border_width=BORDER_THIN)

    # Левая колонка — гарантии
    add_section_icon(s8, 750000, 1150000, "orange")
    add_textbox(s8, 1310000, 1200000, 3000000, 350000,
                ["Гарантии безопасности"], size=SUBTITLE_SIZE, font_name=FONT, bold=True)

    safety = [
        "Агент работает в режиме read-only",
        "Не читает бизнес-данные",
        "Не выполняет gpstop / gpstart",
        "Не берёт AccessExclusive на объекты",
        "Не меняет конфигурацию кластера",
        "MVP — только non-prod стенды",
    ]
    add_textbox(s8, 800000, 1650000, 3500000, 2800000,
                safety, size=BODY_SM_SIZE, bullet=True)

    # Правая колонка — модель взаимодействия
    add_section_icon(s8, 4700000, 1150000, "blue")
    add_textbox(s8, 5260000, 1200000, 3000000, 350000,
                ["Модель взаимодействия"], size=SUBTITLE_SIZE, font_name=FONT, bold=True)

    # Агент → Человек
    add_rect(s8, 4800000, 1700000, 1600000, 900000, fill_color=TEAL)
    add_textbox(s8, 4850000, 1750000, 1500000, 800000, [
        "ИИ-АГЕНТ",
        "",
        "read-only",
        "анализ, гипотезы",
        "инструкции",
    ], size=SMALL_SIZE, color=WHITE, font_name=FONT, bold=True, align=PP_ALIGN.CENTER)

    # Стрелка (оранжевый прямоугольник)
    arrow = s8.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Emu(6500000), Emu(1950000), Emu(500000), Emu(200000))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = ORANGE
    arrow.line.fill.background()

    add_rect(s8, 7100000, 1700000, 1600000, 900000, fill_color=DARK_BLUE)
    add_textbox(s8, 7150000, 1750000, 1500000, 800000, [
        "ИНЖЕНЕР",
        "",
        "подтверждение",
        "исполнение",
        "изменений",
    ], size=SMALL_SIZE, color=WHITE, font_name=FONT, bold=True, align=PP_ALIGN.CENTER)

    # Источники данных
    add_textbox(s8, 4800000, 2850000, 4000000, 300000,
                ["Источники данных (readonly):"], size=BODY_SM_SIZE, font_name=FONT, bold=True)
    add_textbox(s8, 4800000, 3150000, 4000000, 1500000, [
        "Prometheus / Grafana / Alertmanager",
        "SDP Beholder (алерты)",
        "ELK (логи хостов и GP)",
        "metricdb в Greenplum",
        "Системные каталоги (gp_toolkit)",
    ], size=SMALL_SIZE, color=MUTED_GRAY, bullet=True)

    # ──────────────────────────────────────────
    # СЛАЙД 9: ДОРОЖНАЯ КАРТА MVP — с левой панелью
    # ──────────────────────────────────────────
    s9 = prs.slides.add_slide(blank)
    add_branding(s9)

    # Левая teal-панель
    add_rect(s9, -47200, -31450, 2724900, 5200000, fill_color=TEAL, border_color=TEAL)
    for cx, cy, cs in [(-665325, -704587, 1691400), (-512025, -551287, 1384800)]:
        add_circle(s9, cx, cy, cs, None, border_color=WHITE, border_width=BORDER_THICK)
    add_circle(s9, 1520708, 900601, 1068664, WHITE)

    add_textbox(s9, 137550, 1300000, 2363400, 2600000, [
        "Дорожная",
        "карта MVP.",
        "",
        "Non-prod",
        "стенды.",
    ], size=Pt(22), color=WHITE, font_name=FONT, bold=True)

    # Три этапа
    stages = [
        ("01", "Read-only помощник", "Недели 1-2", [
            "Подключение к Prometheus / ELK / metricdb",
            "Health snapshot и базовые отчёты",
            "5-10 runbook'ов на частые алерты",
            "Discovery metricdb: schema map",
        ]),
        ("02", "Assisted operations", "Недели 3-4", [
            "Агент готовит план + чек-лист",
            "Инженер выполняет, агент контролирует",
            "Анализ шума, тюнинг алертов",
            "EXPLAIN-диагноз + планы оптимизации",
        ]),
        ("03", "Полуавтоматика", "Недели 5+", [
            "Действия по чек-листу автоматически",
            "Пополнение RAG / базы знаний",
            "Регрессионный контроль запросов",
            "Расширение на доп. стенды",
        ]),
    ]

    base_y = 400000
    step_y = 1500000
    for i, (num, title, period, bullets) in enumerate(stages):
        iy = base_y + i * step_y

        add_number(s9, 2895509, iy, num, color=TEAL)
        add_vline(s9, 3411200, iy + 45000, 349200, ORANGE, BORDER_THICK)

        add_textbox(s9, 3689576, iy - 20000, 3000000, 280000,
                    [title], size=Pt(14), font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s9, 6500000, iy, 2000000, 280000,
                    [period], size=BODY_SM_SIZE, color=TEAL, font_name=FONT, bold=True)

        add_textbox(s9, 3689576, iy + 350000, 5000000, 1100000,
                    bullets, size=SMALL_SIZE, color=MUTED_GRAY, bullet=True)

    # ──────────────────────────────────────────
    # СЛАЙД 10: ЧТО НУЖНО ОТ КЛИЕНТА
    # ──────────────────────────────────────────
    s10 = prs.slides.add_slide(blank)
    add_branding(s10)
    add_title(s10, "Что нужно от клиента",
              "Минимальные требования для запуска MVP")

    add_rect(s10, 660710, 1100000, 7827300, 3600000, border_color=ORANGE, border_width=BORDER_THIN)

    reqs = [
        ("orange", "Доступы (readonly)", [
            "Prometheus (query API)",
            "ELK (search API)",
            "metricdb в Greenplum + описание схем",
            "Системные каталоги GP (gp_toolkit)",
        ]),
        ("blue", "Информация об алертах", [
            "Список алертов Alertmanager + Beholder",
            "Severity и текущие правила",
            "Перечень non-prod кластеров для MVP",
            "Модель ресурсов по каждому кластеру",
        ]),
        ("orange", "Каналы коммуникации", [
            "Email-группа для отчётов",
            "СберЧат: канал + формат сообщений",
            "Матрица эскалации (кому и когда)",
        ]),
        ("blue", "Бизнес-контекст", [
            "2-3 критичных сценария (ETL/витрины)",
            "Whitelist операций без weekly window",
            "Формат и каденция отчётов",
        ]),
    ]

    rw = 3700000
    rh = 1550000
    rgx = 200000
    rgy = 100000
    rsx = 750000
    rsy = 1200000

    for i, (variant, title, bullets) in enumerate(reqs):
        row, col = divmod(i, 2)
        cx = rsx + col * (rw + rgx)
        cy = rsy + row * (rh + rgy)
        add_section_icon(s10, cx + 30000, cy + 30000, variant)
        add_textbox(s10, cx + 560000, cy + 80000, rw - 600000, 350000,
                    [title], size=SUBTITLE_SIZE, font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s10, cx + 80000, cy + 520000, rw - 160000, rh - 560000,
                    bullets, size=SMALL_SIZE, color=DARK_TEXT, bullet=True)

    # ──────────────────────────────────────────
    # СЛАЙД 11: КРИТЕРИИ УСПЕХА
    # ──────────────────────────────────────────
    s11 = prs.slides.add_slide(blank)
    add_branding(s11)
    add_title(s11, "Критерии успеха",
              "Измеримые результаты MVP")

    add_rect(s11, 660710, 1100000, 7827300, 3600000, border_color=ORANGE, border_width=BORDER_THIN)

    kpis = [
        ("orange", "Снижение MTTR", [
            "Агент формирует triage и инструкцию",
            "быстрее ручного разбора",
        ]),
        ("blue", "Меньше шума алертов", [
            "Список флапперов + рекомендации",
            "Меньше ложных срабатываний",
        ]),
        ("orange", "Повторяемость процессов", [
            "Единые runbook'и для всех инцидентов",
            "Знания не теряются при ротации",
        ]),
        ("blue", "Снижение p95 запросов", [
            "Для бизнес-критичных запросов",
            "Меньше «токсичных» нагрузок",
        ]),
        ("orange", "Профилактика", [
            "Проблемы выявляются до инцидентов",
            "Диски, статистика, метрики — под контролем",
        ]),
        ("blue", "База знаний (RAG)", [
            "Runbook пополняется по каждому кейсу",
            "Специфика GP-сборки Сбера сохраняется",
        ]),
    ]

    kw = 2400000
    kh = 1550000
    for i, (variant, title, bullets) in enumerate(kpis):
        row, col = divmod(i, 3)
        cx = sx + col * (kw + gap_x)
        cy = sy + row * (kh + gap_y)
        add_section_icon(s11, cx + 30000, cy + 30000, variant)
        add_textbox(s11, cx + 560000, cy + 80000, kw - 600000, 350000,
                    [title], size=SUBTITLE_SIZE, font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s11, cx + 80000, cy + 520000, kw - 160000, kh - 560000,
                    bullets, size=SMALL_SIZE, color=DARK_TEXT, bullet=True)

    # ──────────────────────────────────────────
    # СЛАЙД 12: СЛЕДУЮЩИЕ ШАГИ — с левой панелью
    # ──────────────────────────────────────────
    s12 = prs.slides.add_slide(blank)
    add_branding(s12)

    # Левая teal-панель
    add_rect(s12, -47200, -31450, 2724900, 5200000, fill_color=TEAL, border_color=TEAL)
    for cx, cy, cs in [(-665325, -704587, 1691400), (-512025, -551287, 1384800)]:
        add_circle(s12, cx, cy, cs, None, border_color=WHITE, border_width=BORDER_THICK)
    add_circle(s12, 1520708, 900601, 1068664, WHITE)

    add_textbox(s12, 137550, 1500000, 2363400, 2000000, [
        "Следующие",
        "шаги.",
    ], size=Pt(28), color=WHITE, font_name=FONT, bold=True)

    steps_final = [
        ("01", "Согласование scope MVP",
         "Выбор 1-2 non-prod стендов, утверждение задач и доступов"),
        ("02", "Предоставление readonly доступов",
         "Prometheus, ELK, metricdb, системные каталоги GP"),
        ("03", "Запуск Этапа 1",
         "Health snapshot, базовые отчёты, первые runbook'и, discovery metricdb"),
        ("04", "Оценка результатов",
         "Замер KPI, корректировка подхода, переход к Этапу 2"),
    ]

    base_y = 550000
    step_y = 1050000
    for i, (num, title, desc) in enumerate(steps_final):
        iy = base_y + i * step_y
        add_number(s12, 2895509, iy, num, color=TEAL)
        add_vline(s12, 3411200, iy + 45000, 349200, ORANGE, BORDER_THICK)
        add_textbox(s12, 3689576, iy - 20000, 4800000, 280000,
                    [title], size=Pt(14), font_name=FONT, bold=True, color=DARK_TEXT)
        add_textbox(s12, 3689576, iy + 300000, 4800000, 500000,
                    [desc], size=BODY_SM_SIZE, color=MUTED_GRAY)

    # ══════════════════════════════════════════════════════════
    # СОХРАНЕНИЕ
    # ══════════════════════════════════════════════════════════
    out = "AI_Agents_DBA_Greenplum.pptx"
    prs.save(out)
    print(f"Презентация сохранена: {out}")
    print(f"Слайдов: {len(prs.slides)}")


if __name__ == "__main__":
    build()
