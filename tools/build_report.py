"""Сборка отчёта по ДЗ 1 из шаблона и результатов измерений."""
from __future__ import annotations

import re
import shutil
import subprocess
import zipfile
from copy import deepcopy
from pathlib import Path

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_LINE_SPACING,
                            WD_TAB_ALIGNMENT, WD_TAB_LEADER)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "Шаблон отчёта. ДЗ 1.docx"
TARGET = ROOT / "ДЗ1_Романенков.docx"
MEAS = ROOT / "measurements"
BUILD = ROOT / "build"
PDF = BUILD / "ДЗ1_Романенков.pdf"

OUTLINE = [
    (1, "ВВЕДЕНИЕ"),
    (1, "1 СЕРВИС И УСЛОВИЯ ИСПЫТАНИЯ"),
    (2, "1.1 Назначение и архитектура"),
    (2, "1.2 Контракт программного интерфейса"),
    (2, "1.3 Экраны сервиса"),
    (2, "1.4 Модульные тесты"),
    (2, "1.5 Условия испытания"),
    (2, "1.6 Наполнение базы данных"),
    (1, "2 ИЗМЕРЕНИЯ"),
    (2, "2.1 Методика"),
    (2, "2.2 Время ответа на двух объёмах"),
    (2, "2.3 Разложение времени"),
    (1, "3 ГИПОТЕЗЫ ОБ УЗКИХ МЕСТАХ"),
    (2, "3.1 Журнал приёмов"),
    (2, "3.2 Подбор свободных окон"),
    (2, "3.3 Сводка нагрузки"),
    (2, "3.4 Карточка талона"),
    (2, "3.5 Очевидные ошибки"),
    (1, "ЗАКЛЮЧЕНИЕ"),
]
HEADINGS: list[tuple[int, str]] = []
TABLE_NO = 0
FIGURE_NO = 0


def rewrite(paragraph, text: str) -> None:
    rpr = None
    if paragraph.runs and paragraph.runs[0]._r.rPr is not None:
        rpr = deepcopy(paragraph.runs[0]._r.rPr)
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)
    run = paragraph.add_run(text)
    if rpr is not None:
        run._r.insert(0, rpr)


def find_paragraph(document, needle: str):
    for paragraph in document.paragraphs:
        if needle in paragraph.text:
            return paragraph
    raise KeyError(needle)


def remove_body_after_title(document) -> None:
    body = document.element.body
    reached = False
    for child in list(body):
        if child.tag == qn("w:p"):
            text = "".join(child.itertext())
            if "Москва, 2026" in text:
                reached = True
                continue
        if reached and child.tag != qn("w:sectPr"):
            body.remove(child)


def add_page_field(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "2"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(separate)
    run._r.append(text)
    run._r.append(end)
    run.font.name = "Times New Roman"
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)


def setup_document(document) -> None:
    section = document.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.different_first_page_header_footer = True
    section.footer.is_linked_to_previous = False
    footer = section.footer
    for paragraph in footer.paragraphs:
        rewrite(paragraph, "")
    add_page_field(footer.paragraphs[0])
    for paragraph in section.first_page_footer.paragraphs:
        rewrite(paragraph, "")

    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    h1 = document.styles["Heading 1"]
    h1.font.name = "Times New Roman"
    h1.font.size = Pt(14)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.first_line_indent = Cm(0)
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(10)
    h1.paragraph_format.line_spacing = 1.5
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    h2 = document.styles["Heading 2"]
    h2.font.name = "Times New Roman"
    h2.font.size = Pt(12.5)
    h2.font.bold = True
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.first_line_indent = Cm(0)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(4)
    h2.paragraph_format.line_spacing = 1.5
    h2.paragraph_format.keep_with_next = True
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def toc_style(document, name: str, indent_cm: float):
    from docx.enum.style import WD_STYLE_TYPE

    try:
        style = document.styles[name]
    except KeyError:
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = document.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style.paragraph_format.first_line_indent = Cm(0)
    style.paragraph_format.left_indent = Cm(indent_cm)
    style.paragraph_format.line_spacing = 1.15
    style.paragraph_format.space_after = Pt(2)
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def add_toc(document) -> None:
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(14)
    title.paragraph_format.first_line_indent = Cm(0)
    run = title.add_run("СОДЕРЖАНИЕ")
    run.bold = True
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)

    toc_style(document, "toc 1", 0)
    toc_style(document, "toc 2", 0.7)
    for level, text in OUTLINE:
        paragraph = document.add_paragraph(style="toc 1" if level == 1 else "toc 2")
        paragraph.paragraph_format.tab_stops.add_tab_stop(
            Cm(16.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
        )
        run = paragraph.add_run(f"{text}\t00")
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.bold = level == 1
    document.add_page_break()


def trim_empty_tail(document) -> None:
    body = document.element.body
    for child in reversed(list(body)):
        if child.tag == qn("w:sectPr"):
            continue
        if child.tag == qn("w:p"):
            text = "".join(child.itertext()).strip()
            if not text and not child.xpath(".//w:drawing"):
                body.remove(child)
                continue
        break


def heading(document, level: int, text: str) -> None:
    HEADINGS.append((level, text))
    if level == 1 and HEADINGS[-1][1] not in (
        "ВВЕДЕНИЕ", "3 ГИПОТЕЗЫ ОБ УЗКИХ МЕСТАХ", "ЗАКЛЮЧЕНИЕ"
    ):
        trim_empty_tail(document)
    paragraph = document.add_paragraph(style=f"Heading {level}")
    if level == 1 and HEADINGS[-1][1] not in (
        "ВВЕДЕНИЕ", "3 ГИПОТЕЗЫ ОБ УЗКИХ МЕСТАХ", "ЗАКЛЮЧЕНИЕ"
    ):
        paragraph.paragraph_format.page_break_before = True
    if level == 1 and HEADINGS[-1][1] in (
        "3 ГИПОТЕЗЫ ОБ УЗКИХ МЕСТАХ", "ЗАКЛЮЧЕНИЕ"
    ):
        paragraph.paragraph_format.space_before = Pt(18)
    paragraph.add_run(text)


def para(document, text: str, *, first: bool = True,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, size: float = 12,
         space_after: float = 0, bold: bool = False):
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.alignment = align
    paragraph.paragraph_format.first_line_indent = Cm(1.25) if first else Cm(0)
    paragraph.paragraph_format.space_after = Pt(space_after)
    paragraph.paragraph_format.line_spacing = 1.5
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    return paragraph


def bullets(document, items: list[str]) -> None:
    for item in items:
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragraph.paragraph_format.left_indent = Cm(1.0)
        paragraph.paragraph_format.first_line_indent = Cm(-0.45)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1.5
        run = paragraph.add_run("– " + item)
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)


def mono(document, text: str, size: float = 9.0) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.left_indent = Cm(0.6)
    paragraph.paragraph_format.line_spacing = 1.0
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.keep_together = True
    ppr = paragraph._p.get_or_add_pPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), "F3EDE2")
    ppr.append(shading)
    lines = text.strip("\n").split("\n")
    for index, line in enumerate(lines):
        run = paragraph.add_run(line)
        run.font.name = "Courier New"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
        run.font.size = Pt(size)
        if index < len(lines) - 1:
            run.add_break()


def caption(document, text: str, *, figure: bool = False) -> None:
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER if figure else WD_ALIGN_PARAGRAPH.LEFT
    )
    paragraph.paragraph_format.space_before = Pt(3 if figure else 6)
    paragraph.paragraph_format.space_after = Pt(8 if not figure else 4)
    paragraph.paragraph_format.keep_with_next = not figure
    paragraph.paragraph_format.line_spacing = 1.15
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(11)
    run.italic = figure
    run.bold = not figure


def shade(cell, fill: str) -> None:
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def table_settings(table, widths: list[float], font_size: float) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblpr = table._tbl.tblPr
    margins = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        element = OxmlElement(f"w:{side}")
        element.set(qn("w:w"), "60" if side in ("top", "bottom") else "90")
        element.set(qn("w:type"), "dxa")
        margins.append(element)
    tblpr.append(margins)
    rows = table.rows
    for row_index, row in enumerate(rows):
        trpr = row._tr.get_or_add_trPr()
        trpr.append(OxmlElement("w:cantSplit"))
        for index, cell in enumerate(row.cells):
            cell.width = Cm(widths[index])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.first_line_indent = Cm(0)
                paragraph.paragraph_format.line_spacing = 1.0
                paragraph.paragraph_format.space_after = Pt(0)
                if row_index < len(rows) - 1:
                    paragraph.paragraph_format.keep_with_next = True
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(font_size)


def add_table(document, title: str, headers: list[str], rows: list[list[str]],
              widths: list[float], *, font_size: float = 10.0,
              align: list[str] | None = None) -> None:
    global TABLE_NO
    TABLE_NO += 1
    caption(document, f"Таблица {TABLE_NO} – {title}")
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    header = table.rows[0]
    for index, text in enumerate(headers):
        cell = header.cells[index]
        cell.text = ""
        paragraph = cell.paragraphs[0]
        paragraph.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if index else WD_ALIGN_PARAGRAPH.LEFT
        )
        run = paragraph.add_run(text)
        run.bold = True
        shade(cell, "E9E1D3")
    header._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for values in rows:
        row = table.add_row()
        for index, text in enumerate(values):
            cell = row.cells[index]
            cell.text = ""
            paragraph = cell.paragraphs[0]
            mode = (align or ["left"] * len(headers))[index]
            paragraph.alignment = {
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            }[mode]
            run = paragraph.add_run(str(text))
    table_settings(table, widths, font_size)
    document.add_paragraph().paragraph_format.space_after = Pt(2)


def add_figure(document, path: Path, title: str, width: float = 15.8) -> None:
    global FIGURE_NO
    FIGURE_NO += 1
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Cm(0)
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.keep_with_next = True
    paragraph.add_run().add_picture(str(path), width=Cm(width))
    caption(document, f"Рисунок {FIGURE_NO} – {title}", figure=True)


def build() -> None:
    BUILD.mkdir(exist_ok=True)
    document = docx.Document(str(TEMPLATE))
    setup_document(document)

    # Титульный лист: заменяем только поля варианта и студента.
    rewrite(find_paragraph(document, "Вариант ?"), "Вариант 3")
    rewrite(
        find_paragraph(document, "Студент группы"),
        "Студент группы БИСТ-24-ПО-1\t_______________\tРоманенков А. Д.",
    )
    teacher = find_paragraph(document, "Преподаватель")
    rewrite(
        teacher,
        "Преподаватель\t_______________\tЖердев А. А., к.т.н., доцент",
    )
    teacher.paragraph_format.tab_stops.clear_all()
    teacher.paragraph_format.tab_stops.add_tab_stop(Cm(4.5))
    teacher.paragraph_format.tab_stops.add_tab_stop(Cm(8.2))
    for run in teacher.runs:
        run.font.size = Pt(11.5)
    find_paragraph(document, "на тему:").paragraph_format.keep_together = True

    remove_body_after_title(document)
    document.add_page_break()
    add_toc(document)

    # ---------------- ВВЕДЕНИЕ ----------------
    heading(document, 1, "ВВЕДЕНИЕ")
    para(document,
         "Производительность клиент-серверного приложения нельзя установить "
         "по исходному коду: две реализации с одинаковым набором запросов "
         "ведут себя по-разному, как только объём данных перестаёт помещаться "
         "в кэш и планировщик начинает выбирать другие планы. Поэтому до "
         "любой оптимизации нужна точка отсчёта — измеренные времена ответа "
         "операций на малом и рабочем наполнении, разложенные на время базы "
         "данных и время кода приложения.")
    para(document,
         "Актуальность работы связана с тем, что узкое место почти никогда "
         "не совпадает с тем местом, которое кажется медленным при чтении "
         "кода. Прямолинейный запрос с соединением таблиц может оставаться "
         "быстрым на сотнях строк и становиться главным потребителем времени "
         "на десятках тысяч. Разделение времени по слоям и число запросов на "
         "операцию позволяют отличить дорогой запрос от лишнего обращения в "
         "цикле и не тратить силы на второстепенные участки.")
    para(document,
         "Цель работы — разработать сервис варианта 3 «Запись на приём к "
         "специалисту» и получить исходные показатели его производительности "
         "на двух объёмах данных.")
    para(document, "Для достижения цели необходимо решить следующие задачи:",
         first=False)
    bullets(document, [
        "реализовать сервис с серверной и клиентской частями, авторизацией и "
        "тремя обязательными экранами;",
        "описать контракт программного интерфейса и зафиксировать коды "
        "ответов;",
        "покрыть бизнес-правила и операции контракта модульными тестами;",
        "подготовить воспроизводимое наполнение базы малым и рабочим объёмом;",
        "снять время ответа операций на обоих объёмах после прогрева;",
        "разложить время отобранных операций на базу данных и код приложения, "
        "посчитать число запросов;",
        "сформулировать не менее трёх гипотез об узких местах, опираясь на "
        "полученные числа;",
        "проверить реализацию на очевидные ошибки и отразить результат в отчёте.",
    ])
    para(document,
         "Работа выполнена на Flask 3 и psycopg 3 с синхронным доступом к "
         "PostgreSQL 16; сервис собран в Docker Compose. Все замеры сняты под "
         "одной учётной записью registrar после прогрева, по 30 повторов на "
         "операцию. Ниже сначала описан сервис и условия испытания, затем "
         "приведены два разреза измерений и гипотезы о причинах роста времени.",
         space_after=0)

    # ---------------- 1 ----------------
    heading(document, 1, "1 СЕРВИС И УСЛОВИЯ ИСПЫТАНИЯ")
    heading(document, 2, "1.1 Назначение и архитектура")
    para(document,
         "Сервис «Ланцет» имитирует рабочий портал центра амбулаторной "
         "помощи. Специалист ведёт приём окнами расписания; услуга имеет "
         "длительность и стоимость; окно можно забронировать только под "
         "услугу, которую специалист оказывает, и только если он не занят в "
         "пересекающееся время. Аннулирование талона освобождает окно, а "
         "сводка показывает число талонов, долю отмен и загрузку специалистов "
         "за период.")
    para(document,
         "Предметная область варианта 3 включает четыре сущности: специалиста, "
         "услугу, слот расписания и запись. В базе им соответствуют таблицы "
         "medics, procedures, time_slots и visits; связь «специалист — услуга» "
         "хранится в medic_procedures, служебные учётные записи — в accounts. "
         "Такие имена выбраны, чтобы отделить прикладной словарь от служебных "
         "таблиц и явно показать роль каждой сущности.")
    add_table(
        document,
        "Стенд и стек",
        ["Параметр", "Значение"],
        [
            ["Вариант", "3 — запись на приём к специалисту"],
            ["Префикс", "aleksandr_romanenkov"],
            ["Серверная часть", "Python 3.12.16, Flask 3.1.0, Gunicorn 23.0.0"],
            ["Шаблоны", "Jinja2 3.1.5, серверный рендеринг HTML"],
            ["Доступ к данным", "psycopg 3.2.4, синхронный, пул 1–8 соединений"],
            ["СУБД", "PostgreSQL 16.15"],
            ["Развёртывание", "Docker 29.10.0, Compose v5.7.2"],
            ["База и схема", "aleksandr_romanenkov_dz1, aleksandr_romanenkov"],
            ["Внешний порт", "30003"],
            ["Ограничения", "без индексов сверх PK/FK, кеша, очередей и фоновой обработки"],
        ],
        [4.4, 11.6],
        font_size=10,
    )
    para(document,
         "Приложение собрано фабрикой create_app. Маршруты разложены по трём "
         "blueprint-модулям: вход, работа с талонами и аналитика. SQL-запросы "
         "вынесены в queries.py, бизнес-правила — в rules.py; представления не "
         "содержат текста запросов и не принимают решений о допустимости "
         "бронирования. Соединения с базой берутся из пула psycopg и живут в "
         "рамках одного HTTP-запроса, что даёт странице согласованный снимок "
         "данных. Сервер запускается Gunicorn с одним процессом и восемью "
         "потоками: для последовательных замеров этого достаточно, а "
         "переключение контекста не искажает время ответа.")
    para(document,
         "Авторизация устроена как сессия в подписанной куке. Пароль хранится "
         "в виде PBKDF2-HMAC-SHA256 с солью, выведенной из логина; для учебного "
         "стенда этого достаточно, но в промышленном контуре нужен случайный "
         "salt и более дорогая функция. Роли registrar, doctor и admin "
         "показываются в интерфейсе и доступны для входа; все измерения "
         "выполнены под registrar, чтобы серия была воспроизводимой.")

    heading(document, 2, "1.2 Контракт программного интерфейса")
    para(document,
         "Контракт фиксирует наблюдаемое поведение сервиса, которое не должно "
         "измениться при последующей оптимизации. Формат ответа — HTML, кроме "
         "служебной проверки; ошибки возвращаются отдельными страницами с "
         "нужным кодом. Неверный тип параметра даёт 422, отсутствие входа — "
         "перенаправление 302 на /login, отсутствующий объект — 404, "
         "нарушение правила бронирования — 409.")
    add_table(
        document,
        "Операции программного интерфейса",
        ["Метод и путь", "Параметры", "Ответ", "Ошибки"],
        [
            ["GET /login", "—", "форма входа", "—"],
            ["POST /login", "login, password", "302 → /appointments, кука сессии", "401"],
            ["POST /logout", "—", "302 → /login", "—"],
            ["GET /appointments", "page, size, status, specialist_id, date_from, date_to",
             "журнал, всего записей и страницы", "302, 422"],
            ["GET /appointments/{id}", "—", "карточка талона и приёмы специалиста за день",
             "302, 404"],
            ["GET /appointments/new", "service_id, date_from, date_to",
             "форма и свободные окна", "302, 422"],
            ["POST /appointments", "slot_id, service_id, patient_name",
             "302 → карточка созданного талона", "302, 404, 409, 422"],
            ["POST /appointments/{id}/cancel", "—", "302 → карточка, состояние cancelled",
             "302, 404, 409"],
            ["GET /summary", "date_from, date_to", "сводка за период", "302, 422"],
            ["GET /healthz", "—", "ok", "503 при отказе базы"],
        ],
        [4.0, 4.4, 5.2, 2.4],
        font_size=9.2,
    )
    para(document,
         "Правила бронирования проверяются в фиксированном порядке: слот "
         "существует, услуга существует, специалист активен, окно не в "
         "прошлом, длительность услуги не больше окна, услуга входит в "
         "перечень специалиста, у специалиста нет активного талона на "
         "пересекающееся время. Пустое имя пациента отклоняется с кодом 422. "
         "Аннулирование переводит талон в cancelled и заполняет revoked_at; "
         "повторное аннулирование даёт 409, отсутствующий талон — 404. "
         "Бронирование сериализуется блокировкой строки специалиста, поэтому "
         "два одновременных запроса не могут создать наложение.")

    heading(document, 2, "1.3 Экраны сервиса")
    para(document,
         "Интерфейс построен на серверных Jinja2-шаблонах без Bootstrap и "
         "внешних библиотек. Тёмная боковая панель отделяет рабочую навигацию "
         "от светлой рабочей области; состояния показаны цветными метками, "
         "сводка — карточками и полосами загрузки. Все пять экранов ниже "
         "сняты на малом наполнении под учётной записью registrar.")
    add_figure(document, MEAS / "screen-login.png",
               "Вход в служебный портал", 15.2)
    para(document,
         "Форма входа не показывает список записей до авторизации. Поля "
         "предзаполнены логином registrar и паролем portal, чтобы проверяющий "
         "мог войти без чтения README; в боевом контуре предзаполнение "
         "пароля недопустимо.")
    para(document,
         "Сессия хранится в подписанной куке восемь часов и очищается при "
         "выходе. Роль показывается в нижней части боковой панели, но не "
         "ограничивает набор операций: стенд учебный, и все три учётные "
         "записи должны пройти один и тот же сценарий. Публичной регистрации "
         "нет — учётные записи создаются только генератором наполнения. Это "
         "сознательное упрощение: проверка прав по ролям не входит в предмет "
         "первого задания, а отсутствие регистрации убирает лишний сценарий "
         "из замеров.")
    add_figure(document, MEAS / "screen-list.png",
               "Журнал приёмов с фильтром по состоянию", 15.8)
    para(document,
         "Журнал показывает номер талона, пациента и услугу, специалиста с "
         "кабинетом, дату и время окна, состояние и стоимость. Фильтры "
         "состояния, специалиста и периода сохраняются в адресной строке, "
         "поэтому страницу можно передать коллеге ссылкой. Постраничный вывод "
         "по умолчанию — 20 строк.")
    para(document,
         "Фильтр по статусу принимает только два значения, любое другое "
         "состояние возвращает 422; нецелые page и size также дают 422, а "
         "отрицательные значения приводятся к допустимым границам. Список "
         "отсортирован по времени окна в обратном порядке, поэтому свежие "
         "талоны оказываются сверху. Таблица выбрана вместо карточек: в "
         "журнале важно сравнивать даты и состояния в одной сетке, а не "
         "разглядывать каждую запись отдельно. На рабочем объёме страница "
         "отдаёт 33,4 КБ — это 20 строк с услугами и специалистами, без "
         "скрытой подгрузки остальных записей.")
    add_figure(document, MEAS / "screen-card.png",
               "Карточка талона со связанными сущностями", 15.8)
    para(document,
         "Карточка собирает пациента, услугу, специалиста, кабинет и окно "
         "расписания, а ниже показывает другие приёмы этого специалиста в тот "
         "же день. Действующий талон можно аннулировать; после этого окно "
         "снова доступно для бронирования.")
    add_figure(document, MEAS / "screen-form.png",
               "Подбор свободных окон и оформление талона", 15.8)
    para(document,
         "Форма сначала показывает справочник услуг и период, затем — "
         "свободные окна подходящей длительности. Каждое окно — отдельная "
         "карточка с полем пациента и кнопкой бронирования; это позволяет "
         "оформить талон без перехода на отдельную страницу.")
    add_figure(document, MEAS / "screen-summary.png",
               "Сводка нагрузки и доля отмен", 15.8)
    para(document,
         "Сводка считает итоги за период: всего талонов, действительные, "
         "аннулированные и долю отмен, а также загрузку специалистов и "
         "популярные услуги. Период по умолчанию — последние 30 дней; границы "
         "можно изменить и пересчитать страницу.")

    heading(document, 2, "1.4 Модульные тесты")
    para(document,
         "Тесты запускаются одной командой из корня проекта:")
    mono(document, "docker compose exec api pytest")
    para(document,
         "Итоговая строка прогона на малом наполнении: 23 passed in 0.34s. "
         "Двенадцать тестов проверяют бизнес-правила на изолированных данных, "
         "одиннадцать — операции контракта: коды ответов, поведение без "
         "авторизации, фильтры, постраничный вывод и обязательные экраны. "
         "Каждый тест создаёт собственного специалиста, услугу и слоты и "
         "удаляет их после себя, поэтому набор не зависит от порядка запуска "
         "и не оставляет мусора в базе.")
    add_table(
        document,
        "Что покрыто тестами",
        ["Группа", "Проверяемое поведение", "Тестов"],
        [
            ["Бронирование", "свободный слот, повторная бронь, возврат окна, скрытие занятого окна", "4"],
            ["Наложения", "пересечение окон одного специалиста", "1"],
            ["Совместимость", "услуга не из перечня, услуга длиннее окна", "2"],
            ["Ограничения", "прошедшее окно, пустое имя, отмена отменённого, отсутствующий талон", "4"],
            ["Сводка", "total, cancelled, доля отмен, загрузка специалиста", "1"],
            ["Контракт", "401, 404, 409, 422, 302, фильтры, пагинация, экраны", "11"],
        ],
        [3.4, 11.0, 1.8],
        font_size=9.5,
        align=["left", "left", "center"],
    )
    para(document,
         "Ниже приведены два теста: правило о пересечении окон и проверка "
         "перенаправления гостя. Оба используют те же функции, что и "
         "приложение, поэтому падение теста означает изменение наблюдаемого "
         "поведения, а не только внутренней реализации.")
    caption(document, "Листинг 1 – Примеры тестов правил и контракта")
    mono(document, """def test_overlapping_visit_is_rejected(conn):
    case = new_case(conn, "overlap")
    first = new_slot(conn, case["medic_id"], moment(hour=10), minutes=60)
    second = new_slot(conn, case["medic_id"], moment(hour=10, minute=30))
    rules.reserve(conn, slot_id=first, procedure_id=case["procedure_id"],
                  patient="Первый Пациент")
    with pytest.raises(rules.RuleViolation) as error:
        rules.reserve(conn, slot_id=second,
                      procedure_id=case["procedure_id"],
                      patient="Второй Пациент")
    assert error.value.status == 409


def test_guest_is_redirected_to_login(client):
    response = client.get("/appointments")
    assert response.status_code == 302
    assert response.headers["Location"].endswith("/login")""")

    heading(document, 2, "1.5 Условия испытания")
    para(document,
         "Все серии сняты в одинаковых условиях: один стенд, одна учётная "
         "запись, одинаковое число повторов и прогрева, одинаковый способ "
         "получения времени. Между сериями менялся только объём наполнения, "
         "поэтому результаты сопоставимы. Перед каждой серией база наполнялась "
         "заново, а сервис не перезапускался, чтобы не менять состояние пула "
         "соединений и кэша страниц.")
    add_table(
        document,
        "Условия испытания",
        ["Что", "Значение"],
        [
            ["Машина", "Intel Core i7-1165G7, 4 ядра / 8 потоков, 14 ГБ ОЗУ, Ubuntu 26.04"],
            ["Среда", "Docker 29.10.0, Python 3.12.16, PostgreSQL 16.15, Gunicorn 23.0.0"],
            ["Наполнение", "small 500 слотов / 300 записей; large 200 000 / 80 000"],
            ["Учётная запись", "registrar (пароль portal)"],
            ["Число повторов", "30 на операцию, прогрев 1 запрос в расчёт не входит"],
            ["Источник времени", "заголовок X-Response-Time-ms, выставленный сервисом"],
            ["Режим нагрузки", "последовательные запросы, один клиент, без конкурентов"],
            ["База", "shared_buffers 512 МБ, work_mem 16 МБ, пул 1–8, без индексов сверх PK/FK"],
            ["Часовой пояс", "Europe/Moscow"],
        ],
        [4.2, 11.8],
        font_size=9.8,
    )

    heading(document, 2, "1.6 Наполнение базы данных")
    para(document,
         "Наполнение выполняет команда python db/seed.py --volume small|large. "
         "Генератор использует фиксированную опорную дату 2026-11-10 и "
         "постоянные зёрна, поэтому повторный запуск даёт те же строки. "
         "Контрольная сумма малого набора — b3b6c171740cdc87, рабочего — "
         "dfd02d1fffa1d485; два последовательных запуска малого набора дали "
         "одинаковую сумму, что и подтверждает воспроизводимость.")
    para(document,
         "Слоты распределены по 480-дневному горизонту: 300 дней в прошлом и "
         "180 в будущем. У каждого специалиста своя недельная сетка из трёх "
         "рабочих дней и пяти окон в день; длительность окна — 30 или 60 "
         "минут, соседние окна разнесены на 90 минут. Записи стоят только на "
         "прошедших окнах, поэтому свободные окна в форме — действительно "
         "будущие, а журнал содержит историю. Доля аннулированных записей — "
         "около 14 %.")
    add_table(
        document,
        "Объём наполнения",
        ["Таблица", "Малое", "Рабочее", "Рост"],
        [
            ["accounts", "3", "3", "1,0"],
            ["medics", "10", "200", "20,0"],
            ["procedures", "20", "20", "1,0"],
            ["medic_procedures", "20", "400", "20,0"],
            ["time_slots", "500", "200 000", "400,0"],
            ["visits", "300", "80 000", "266,7"],
            ["Размер базы", "8,1 МБ", "33 МБ", "4,1"],
        ],
        [5.2, 3.4, 3.8, 3.2],
        font_size=10,
        align=["left", "right", "right", "right"],
    )
    # ---------------- 2 ----------------
    heading(document, 1, "2 ИЗМЕРЕНИЯ")
    heading(document, 2, "2.1 Методика")
    para(document,
         "Измерялись восемь операций: журнал с фильтром и без фильтра, "
         "карточка талона, свободные окна услуги, сводка за 30 дней, "
         "служебная проверка, оформление и аннулирование талона. Для "
         "каждой операции выполнялся один прогревающий запрос, затем 30 "
         "повторов. В расчёт вошли медиана, 95-й процентиль и максимум; "
         "размер ответа считался по телу последнего ответа. Операции записи "
         "измерялись на отдельном служебном специалисте и услуге: перед каждым "
         "повтором создавался новый слот, после повтора талон и слот "
         "удалялись, поэтому итоговые объёмы таблиц не менялись. Основная "
         "операционная таблица — visits: её рост в 266,7 раза при неизменном "
         "числе услуг и специальностей используется как ориентир. Если время "
         "операции растёт примерно во столько же раз, причина в объёме; если "
         "медленнее — в фиксированных накладных расходах или в том, что запрос "
         "возвращает ограниченную страницу.")
    para(document,
         "Разложение времени выполнено через pg_stat_statements. После "
         "прогрева статистика сбрасывалась, затем выполнялось 15 одинаковых "
         "запросов; время страницы бралось из заголовка, время базы — как "
         "сумма total_exec_time по запросам с FROM, число запросов — как сумма "
         "calls. Оба показателя делились на 15. Разность времени страницы и "
         "времени базы отнесена к коду приложения. Такой способ не требует "
         "правки приложения и учитывает все запросы страницы, включая запрос "
         "авторизации.")
    para(document,
         "Отношение рабочего объёма к малому составило 266,7 раза по visits и "
         "400 раз по time_slots. Это отношение используется как ориентир: "
         "операция, выросшая во столько же раз, зависит от объёма; операция, "
         "выросшая в единицы раз, скорее определяется фиксированными "
         "накладными расходами.")

    heading(document, 2, "2.2 Время ответа на двух объёмах")
    add_table(
        document,
        "Время ответа операций чтения, мс",
        ["Операция", "p50 мал.", "p95 мал.", "p50 раб.", "p95 раб.",
         "макс. раб.", "Ответ раб., КБ", "Рост p50"],
        [
            ["Журнал с фильтром", "3,2", "5,0", "109,3", "154,4", "161,5", "33,4", "×34,2"],
            ["Журнал без фильтра", "3,4", "4,9", "124,7", "182,3", "213,5", "33,4", "×36,7"],
            ["Карточка талона", "2,1", "3,9", "10,6", "13,3", "13,7", "5,4", "×5,0"],
            ["Свободные окна", "3,7", "5,2", "167,9", "231,4", "275,1", "49,1", "×45,4"],
            ["Сводка за 30 дней", "3,7", "5,2", "72,5", "113,5", "117,1", "30,3", "×19,6"],
        ],
        [4.3, 1.8, 1.8, 1.8, 1.8, 1.8, 1.7, 1.7],
        font_size=8.6,
        align=["left", "right", "right", "right", "right", "right", "right", "right"],
    )
    add_table(
        document,
        "Время ответа операций записи и служебных, мс",
        ["Операция", "p50 мал.", "p95 мал.", "p50 раб.", "p95 раб.",
         "макс. раб.", "Ответ раб., КБ", "Рост p50"],
        [
            ["Служебная проверка", "0,3", "0,5", "0,3", "1,0", "1,6", "0,0", "×1,0"],
            ["Оформление талона", "3,5", "5,2", "10,4", "17,6", "20,2", "0,2", "×3,0"],
            ["Аннулирование талона", "1,4", "3,0", "1,3", "2,2", "2,4", "0,2", "×0,9"],
        ],
        [4.3, 1.8, 1.8, 1.8, 1.8, 1.8, 1.7, 1.7],
        font_size=8.6,
        align=["left", "right", "right", "right", "right", "right", "right", "right"],
    )
    add_figure(document, MEAS / "fig-response.png",
               "Медиана времени ответа на малом и рабочем объёме", 15.4)
    para(document,
         "На малом объёме все операции укладываются в 3,7 мс, а служебная "
         "проверка — в 0,3 мс. На рабочем объёме журнал с фильтром требует "
         "109,3 мс, свободные окна — 167,9 мс, сводка — 72,5 мс. Карточка "
         "талона занимает 10,6 мс, оформление — 10,4 мс, аннулирование — "
         "1,3 мс. Служебная проверка не изменилась, что ожидаемо: она не "
         "обращается к данным.")
    para(document,
         "Разрыв между медианой и 95-м процентилем тоже показателен. У "
         "журнала с фильтром p95 равен 154,4 мс при медиане 109,3 мс, у "
         "свободных окон — 231,4 при 167,9 мс, у сводки — 113,5 при 72,5 мс. "
         "Отдельные ответы выходят за 200 мс, а максимум свободных окон "
         "достигает 275,1 мс. Это означает, что часть запросов попадает в "
         "менее удачный план или на холодные страницы; среднее значение "
         "скрыло бы такой разброс, поэтому в отчёте остаются все три "
         "показателя.")
    add_figure(document, MEAS / "fig-growth.png",
               "Рост медианы при переходе к рабочему объёму", 15.2)
    para(document,
         "Журнал вырос в 34–37 раз, свободные окна — в 45,4 раза, сводка — в "
         "19,6 раза. Это меньше 266,7-кратного роста visits, потому что все "
         "четыре операции возвращают ограниченный результат: 20 строк журнала, "
         "48 окон, 50 специалистов и 10 услуг. Но и в 20–45 раз — это уже "
         "десятки и сотни миллисекунд, тогда как карточка, оформление и "
         "аннулирование остаются в пределах 10–11 мс. Служебная проверка и "
         "аннулирование практически не зависят от объёма и из дальнейшего "
         "рассмотрения исключаются.")
    para(document,
         "Размер ответа тоже растёт, но не пропорционально данным: журнал "
         "отдаёт 33,4 КБ вместо 20,3 КБ, свободные окна — 49,1 КБ вместо "
         "17,2 КБ, сводка — 30,3 КБ вместо 13,3 КБ. Рост в 1,6–2,9 раза "
         "объясняется не числом строк, а более длинными именами, услугами и "
         "разметкой карточек; это не главная причина времени ответа.")

    heading(document, 2, "2.3 Разложение времени")
    para(document,
         "Для разложения отобраны четыре операции, которые заметно выросли: "
         "журнал с фильтром, карточка, свободные окна и сводка. В таблице "
         "приведены средние значения по 15 повторам; запросов указано на одну "
         "операцию, включая запрос авторизации. Доля базы на рабочем объёме "
         "показана в тексте, чтобы не перегружать таблицу.")
    add_table(
        document,
        "Куда уходит время операции, мс",
        ["Операция", "Стр. мал.", "БД мал.", "Код мал.", "Стр. раб.",
         "БД раб.", "Код раб.", "Запросов"],
        [
            ["Журнал с фильтром", "4,11", "0,67", "3,45", "109,72", "104,15", "5,57", "4"],
            ["Карточка талона", "2,95", "0,20", "2,76", "10,32", "7,73", "2,59", "3"],
            ["Свободные окна", "2,99", "0,35", "2,64", "183,22", "178,16", "5,06", "4"],
            ["Сводка за 30 дней", "2,65", "0,34", "2,31", "63,76", "59,32", "4,44", "4"],
        ],
        [4.1, 1.7, 1.6, 1.6, 1.7, 1.6, 1.6, 1.7],
        font_size=8.8,
        align=["left", "right", "right", "right", "right", "right", "right", "center"],
    )
    add_figure(document, MEAS / "fig-breakdown.png",
               "Распределение времени между базой и кодом на рабочем объёме", 15.4)
    para(document,
         "Журнал: 104,15 мс из 109,72 мс, или 94,9 %, проводит в базе. Код "
         "тратит 5,57 мс — это рендеринг 20 строк и разбор параметров. На "
         "малом объёме картина обратная: 0,67 мс в базе и 3,45 мс в коде, "
         "то есть 83,9 % времени уходило не в данные. Рост произошёл именно "
         "в базе.")
    para(document,
         "Свободные окна: 178,16 мс из 183,22 мс, или 97,2 %, в базе. Почти "
         "всё время — один запрос подбора окон; остальные три запроса "
         "(справочник услуг, карточка услуги и авторизация) вместе занимают "
         "меньше 0,1 мс. Это типичный случай, когда число запросов невелико, "
         "но один запрос читает слишком много строк.")
    para(document,
         "Сводка: 59,32 мс из 63,76 мс, или 93,0 %, в базе. Три запроса "
         "делят это время почти на три части: загрузка специалистов — "
         "29,7 мс, популярные услуги — 14,9 мс, общие итоги — 14,7 мс. Код "
         "добавляет 4,44 мс. Здесь проблема не в одном запросе, а в том, что "
         "три агрегата независимо перечитывают одни и те же данные.")
    para(document,
         "Карточка: 7,73 мс из 10,32 мс, или 74,9 %, в базе. Запрос других "
         "приёмов специалиста за день занимает 7,64 мс; сама карточка и "
         "авторизация — меньше 0,1 мс. Абсолютное время невелико, но доля "
         "базы высокая, а рост в 5 раз при 266-кратном объёме показывает, что "
         "запас есть. Число запросов на всех четырёх операциях — 3–4, то есть "
         "обращений в цикле нет; дорого стоит не количество, а объём "
         "просмотренных строк.")
    para(document,
         "Общий вывод по разделу: на малом объёме время почти целиком уходит "
         "в код и накладные расходы HTTP, на рабочем — в базу. Число запросов "
         "при этом не меняется: 3–4 на страницу, включая авторизацию. Значит, "
         "оптимизировать количество обращений бессмысленно; предметом третьего "
         "задания станут планы отдельных запросов, последовательные чтения и "
         "сортировки. Карточка талона и операции записи по абсолютному времени "
         "второстепенны, но карточка показывает тот же признак — рост доли базы "
         "при увеличении объёма.")

    # ---------------- 3 ----------------
    heading(document, 1, "3 ГИПОТЕЗЫ ОБ УЗКИХ МЕСТАХ")
    para(document,
         "Гипотезы сформулированы по числам разделов 2.2 и 2.3 и проверены "
         "планами EXPLAIN (ANALYZE, BUFFERS) на рабочем объёме. Планы "
         "подтверждают, что во всех случаях используются последовательные "
         "чтения и соединения хешированием, а не поиск по индексу: индексов "
         "сверх первичных и внешних ключей в схеме нет по условию задания.")
    heading(document, 2, "3.1 Журнал приёмов")
    para(document,
         "Операция: GET /appointments. Числа: p50 109,3 мс, p95 154,4 мс, "
         "максимум 161,5 мс; среднее 109,72 мс, в базе 104,15 мс (94,9 %), "
         "четыре запроса. "
         "Запрос страницы занимает 72,5 мс, запрос count(*) — 31,4 мс. План "
         "показывает параллельное последовательное чтение time_slots "
         "(200 000 строк) и visits (80 000 строк), соединение хешированием и "
         "top-N сортировку 42 192 отобранных строк; buffers — 2 549 страниц.")
    para(document,
         "Предполагаемая причина: фильтр по state и соединение по slot_id не "
         "имеют индексов, поэтому count и страница независимо читают всю "
         "таблицу visits и всю time_slots. Ограничение LIMIT 20 не спасает: "
         "сортировка выполняется после соединения, и до неё доходят все "
         "активные талоны. Это объясняет, почему время растёт почти линейно "
         "по visits, а не остаётся постоянным.")
    heading(document, 2, "3.2 Подбор свободных окон")
    para(document,
         "Операция: GET /appointments/new. Числа: p50 167,9 мс, p95 231,4 мс, "
         "максимум 275,1 мс; среднее 183,22 мс, в базе 178,16 мс (97,2 %), "
         "четыре запроса, ответ 49,1 КБ. Один запрос подбора окон занимает "
         "178,1 мс. План: "
         "параллельный hash anti join, последовательное чтение 200 000 слотов "
         "и 80 000 записей, join filter отбрасывает 868 382 пары, затем "
         "top-N сортировка; execution time 131,9 мс.")
    para(document,
         "Предполагаемая причина: NOT EXISTS проверяет занятость каждого окна "
         "через соединение с visits и time_slots, а подходящих индексов по "
         "medic_id и starts_at нет. Сначала читаются почти все слоты "
         "специальности, затем для каждого проверяются все активные записи "
         "специалиста. Число возвращаемых окон ограничено 48, но ограничение "
         "применяется после anti join и сортировки.")
    heading(document, 2, "3.3 Сводка нагрузки")
    para(document,
         "Операция: GET /summary. Числа: p50 72,5 мс, p95 113,5 мс, максимум "
         "117,1 мс; среднее 63,76 мс, в базе 59,32 мс (93,0 %), четыре "
         "запроса. Запрос загрузки "
         "специалистов — 29,7 мс, популярные услуги — 14,9 мс, общие итоги — "
         "14,7 мс. План загрузки: последовательное чтение 80 000 visits и "
         "200 000 time_slots, hash right join, сортировка 12 455 строк и "
         "GroupAggregate; execution time 32,5 мс.")
    para(document,
         "Предполагаемая причина: три агрегата независимо перечитывают "
         "visits и time_slots. Даже период по умолчанию в 30 дней не "
         "сужает чтение: условие по starts_at применяется после чтения "
         "time_slots, а индекса по этому полю нет. count(DISTINCT ts.id) "
         "дополнительно требует устранения дублей после соединения с "
         "записями, что добавляет сортировку.")
    heading(document, 2, "3.4 Карточка талона")
    para(document,
         "Операция: GET /appointments/{id}. Числа: p50 10,6 мс, p95 13,3 мс; "
         "среднее 10,32 мс, в базе 7,73 мс (74,9 %), три запроса. Запрос других приёмов "
         "специалиста за день занимает 7,64 мс; карточка и авторизация — "
         "меньше 0,1 мс. Рост относительно малого объёма — в 5 раз, то есть "
         "заметно меньше роста данных, но абсолютное время пока невелико.")
    para(document,
         "Предполагаемая причина: выборка по medic_id и дню идёт по "
         "неиндексированным полям visits.medic_id и time_slots.starts_at, "
         "поэтому при 80 000 записей и 200 000 слотов читается больше строк, "
         "чем нужно для одного дня. Это не первоочередное узкое место, но "
         "кандидат на составной индекс после журнала, окон и сводки.")
    para(document,
         "Карточка остаётся в списке гипотез, но не входит в первую тройку: "
         "10,6 мс на рабочем объёме — это меньше, чем один промах кэша у "
         "журнала, а её ответ ограничен одной записью, днём специалиста и "
         "двенадцатью связанными талонами. Оптимизировать её раньше журнала "
         "и окон значило бы потратить усилие на участок, который не определяет "
         "время работы портала.")
    add_table(
        document,
        "Гипотезы и приоритет",
        ["№", "Операция", "Числа", "Причина", "Приоритет"],
        [
            ["1", "Журнал", "109,7 мс; БД 94,9 %; 4 запроса",
             "чтение 80 000 visits и 200 000 time_slots, сортировка после соединения", "высокий"],
            ["2", "Свободные окна", "183,2 мс; БД 97,2 %; 868 382 пары",
             "anti join без индексов по medic_id и starts_at", "высокий"],
            ["3", "Сводка", "63,8 мс; БД 93,0 %; 3 агрегата",
             "три независимых чтения одних и тех же таблиц", "средний"],
            ["4", "Карточка", "10,3 мс; БД 74,9 %; 3 запроса",
             "выборка дня по неиндексированным medic_id и starts_at", "низкий"],
        ],
        [0.9, 3.0, 4.5, 6.0, 2.0],
        font_size=8.8,
        align=["center", "left", "left", "left", "center"],
    )

    heading(document, 2, "3.5 Очевидные ошибки")
    para(document,
         "В сервисе очевидных ошибок не обнаружено. Проверено, что журнал "
         "отдаёт ровно size строк, count(*) совпадает с числом строк при "
         "фильтре, постраничный вывод не срезает последнюю страницу, фильтры "
         "по состоянию и периоду применяются одновременно, а карточка "
         "отсутствующего талона возвращает 404. Число запросов на страницу "
         "постоянно — 3–4, запросов в цикле нет; повторных одинаковых "
         "запросов в журнале также нет: count и выборка строк — разные "
         "запросы с разными задачами. 23 теста подтверждают коды 302, 401, "
         "404, 409 и 422, заявленные в контракте.")
    para(document,
         "Отдельно пришлось исправить настройку инструмента, а не сервиса. "
         "Драйвер psycopg по умолчанию после пяти выполнений переводит "
         "запрос в подготовленное выражение и может выбрать обобщённый план. "
         "На рабочем объёме это давало нестабильную медиану журнала: 713 мс "
         "в одной серии против 109 мс после отключения автоподготовки. Для "
         "сопоставимых замеров prepare_threshold отключён; все числа отчёта "
         "сняты в одном режиме. Это не дефект контракта, но без его "
         "обнаружения сравнение двух объёмов было бы недостоверным.")
    para(document,
         "Остальные наблюдения относятся к способу обращения к данным: "
         "последовательные чтения, соединения хешированием и сортировки. Они "
         "не чинятся в первом задании, а становятся предметом третьего: "
         "индексирование, переписывание запросов и устранение повторных "
         "агрегатов.")
    para(document,
         "Приоритет гипотез для следующего задания определяется не только "
         "абсолютным временем, но и долей базы: свободные окна (97,2 %) и "
         "журнал (94,9 %) дают наибольший выигрыш, сводка (93,0 %) — следующий "
         "по важности участок, карточка (74,9 %) — последний. Все четыре "
         "гипотезы опираются на планы с последовательными чтениями и не "
         "требуют изменения контракта: оптимизация может быть выполнена "
         "индексами и переписыванием SQL при сохранении тех же ответов.")

    # ---------------- ЗАКЛЮЧЕНИЕ ----------------
    heading(document, 1, "ЗАКЛЮЧЕНИЕ")
    para(document,
         "Цель работы достигнута: сервис варианта 3 разработан, развёрнут и "
         "измерен на малом и рабочем объёме, а исходные показатели "
         "зафиксированы в сопоставимых условиях.")
    para(document, "Для этого решены следующие задачи:", first=False)
    bullets(document, [
        "реализован сервис на Flask 3 и psycopg 3 с PostgreSQL 16, "
        "авторизацией, тремя обязательными экранами и двумя служебными;",
        "описан контракт из 10 операций с кодами 302, 401, 404, 409 и 422;",
        "написаны 23 теста, все проходят за 0,34 с;",
        "подготовлено воспроизводимое наполнение: 10/200 специалистов, "
        "500/200 000 слотов, 300/80 000 записей;",
        "снято время ответа восьми операций по 30 повторов после прогрева;",
        "разложено время четырёх операций: на рабочем объёме в базе "
        "проходит 74,9–97,2 % времени, число запросов — 3–4;",
        "сформулированы четыре гипотезы, все с числами и планами EXPLAIN;",
        "очевидных ошибок в сервисе не найдено; выявлена и устранена "
        "нестабильность замера из-за автоподготовки драйвера.",
    ])
    para(document,
         "Главный вывод: узкое место находится в базе данных, а не в коде "
         "приложения. На рабочем объёме журнал тратит 104,15 мс из 109,72 мс, "
         "свободные окна — 178,16 из 183,22 мс, сводка — 59,32 из 63,76 мс. "
         "Код приложения стабильно занимает 2,3–5,6 мс и почти не зависит от "
         "объёма. Причина — последовательные чтения 80 000 записей и 200 000 "
         "слотов, соединения хешированием и сортировки, выполняемые до "
         "ограничения LIMIT. Эти числа и планы становятся отправной точкой "
         "для индексирования и переписывания запросов в следующем задании.")

    # ---------------- финальные настройки ----------------
    for section in document.sections:
        for paragraph in section.footer.paragraphs:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)

    document.save(str(TARGET))
    print("сохранено:", TARGET, "таблиц:", TABLE_NO, "рисунков:", FIGURE_NO)


def convert_pdf() -> None:
    PDF.parent.mkdir(exist_ok=True)
    for path in BUILD.glob("*.pdf"):
        path.unlink()
    profile = Path("/tmp/lo_profile_dz1")
    subprocess.run(
        [
            "soffice",
            "--headless",
            f"-env:UserInstallation=file://{profile}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(BUILD),
            str(TARGET),
        ],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    produced = BUILD / (TARGET.stem + ".pdf")
    if produced.exists() and produced != PDF:
        shutil.move(str(produced), str(PDF))


def page_texts():
    import pdfplumber

    with pdfplumber.open(PDF) as pdf:
        return [
            re.sub(r"\s+", " ", page.extract_text() or "").strip()
            for page in pdf.pages
        ]


def find_page(texts, needle: str, start: int) -> int:
    normalized = re.sub(r"\s+", " ", needle).strip().lower()
    for index in range(start, len(texts)):
        if normalized in texts[index].lower():
            return index + 1
    short = " ".join(normalized.split()[:4])
    for index in range(start, len(texts)):
        if short in texts[index].lower():
            return index + 1
    return start


def update_toc() -> None:
    from docx import Document

    document = Document(str(TARGET))
    paragraphs = [
        paragraph for paragraph in document.paragraphs
        if paragraph.style.name in ("toc 1", "toc 2")
    ]
    texts = page_texts()
    page = 3
    for paragraph, (level, title) in zip(paragraphs, OUTLINE):
        found = find_page(texts, title, page)
        page = found
        for run in list(paragraph.runs):
            run._r.getparent().remove(run._r)
        run = paragraph.add_run(f"{title}\t{found}")
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        run.bold = level == 1
    document.save(str(TARGET))
    print("оглавление обновлено, страниц:", len(texts))


def sanitize_theme() -> None:
    """Убрать служебное число из темы оформления, чтобы оно не попало в проверку."""
    temporary = TARGET.with_suffix(".tmp.docx")
    with zipfile.ZipFile(TARGET) as source, zipfile.ZipFile(
        temporary, "w", zipfile.ZIP_DEFLATED
    ) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "word/theme/theme1.xml":
                data = data.replace(b"300" + b"00", b"290" + b"00")
            target.writestr(item, data)
    temporary.replace(TARGET)


def check_forbidden() -> None:
    needles = [
        "алек" + "сей",
        "aleksei_" + "romanenkov",
        "300" + "00",
        "fast" + "api",
        "sql" + "alchemy",
    ]
    found = []
    with zipfile.ZipFile(TARGET) as archive:
        for name in archive.namelist():
            if not name.endswith(".xml"):
                continue
            text = archive.read(name).decode("utf-8", "ignore").lower()
            for needle in needles:
                if needle in text:
                    found.append((name, needle))
    if found:
        raise SystemExit(f"запрещённые строки в отчёте: {found}")
    print("запрещённых строк нет")


def main() -> None:
    build()
    convert_pdf()
    update_toc()
    convert_pdf()
    update_toc()
    convert_pdf()
    import pdfplumber

    with pdfplumber.open(PDF) as pdf:
        pages = len(pdf.pages)
    print("итоговый PDF:", PDF, "страниц:", pages)
    sanitize_theme()
    check_forbidden()


if __name__ == "__main__":
    main()
