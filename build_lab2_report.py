#!/usr/bin/env python3
"""Generate lab report DOCX for lab2 (DSTU 3008:2015)."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "report_assets"
OUTPUT = ROOT / "Звіт_лаб2_Перетворення_Фур'є.docx"

FONT = "Times New Roman"
FONT_SIZE = 14
LINE_SPACING = 1.5
FIRST_LINE_INDENT = Cm(1.25)
MARGIN_LEFT = Mm(25)
MARGIN_RIGHT = Mm(10)
MARGIN_TOP = Mm(20)
MARGIN_BOTTOM = Mm(20)
IMAGE_WIDTH = Cm(16)


def set_run_font(run, *, bold: bool = False, size: int = FONT_SIZE) -> None:
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold


def configure_document(doc: Document) -> None:
    section = doc.sections[0]
    section.left_margin = MARGIN_LEFT
    section.right_margin = MARGIN_RIGHT
    section.top_margin = MARGIN_TOP
    section.bottom_margin = MARGIN_BOTTOM
    section.different_first_page_header_footer = True

    header = section.header
    header_para = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    header_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header_para.clear()
    run = header_para.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run._r.append(fld)

    first_header = section.first_page_header
    first_header.is_linked_to_previous = False
    if first_header.paragraphs:
        first_header.paragraphs[0].clear()


def paragraph_format(paragraph, *, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent: bool = True) -> None:
    fmt = paragraph.paragraph_format
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    fmt.line_spacing = LINE_SPACING
    fmt.alignment = align
    fmt.space_after = Pt(0)
    fmt.space_before = Pt(0)
    if indent:
        fmt.first_line_indent = FIRST_LINE_INDENT
    else:
        fmt.first_line_indent = Cm(0)


def add_text(
    doc: Document,
    text: str,
    *,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    indent: bool = True,
    size: int = FONT_SIZE,
) -> None:
    p = doc.add_paragraph()
    paragraph_format(p, align=align, indent=indent)
    run = p.add_run(text)
    set_run_font(run, bold=bold, size=size)


def add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
    run = p.add_run(title)
    set_run_font(run, bold=True)


def add_figure(doc: Document, image_path: Path, caption: str, number: int) -> None:
    p = doc.add_paragraph()
    paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
    run = p.add_run()
    run.add_picture(str(image_path), width=IMAGE_WIDTH)

    cap = doc.add_paragraph()
    paragraph_format(cap, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
    cap_run = cap.add_run(f"Рис.{number}. {caption}")
    set_run_font(cap_run)


def add_title_page(doc: Document) -> None:
    blocks = [
        ("МІНІСТЕРСТВО ОСВІТИ І НАУКИ УКРАЇНИ", False, 14),
        ('НАЦІОНАЛЬНИЙ УНІВЕРСИТЕТ "ЛЬВІВСЬКА ПОЛІТЕХНІКА"', False, 14),
        ("Кафедра систем штучного інтелекту", False, 14),
        ("", False, 14),
        ("Лабораторна робота № 2", False, 14),
        ('з дисципліни «Комп\'ютерний зір»', False, 14),
        ("на тему:", False, 14),
        ("«Перетворення Фур'є»", True, 14),
        ("", False, 14),
        ("Львів – 2026 р.", False, 14),
        ("", False, 14),
        ("Виконав:", False, 14),
        ("ст. гр. КНСШ-12", False, 14),
        ("Постовий О.В.", False, 14),
        ("", False, 14),
        ("Викладач:", False, 14),
        ("Пукач П.П.", False, 14),
    ]
    for text, bold, size in blocks:
        if not text:
            doc.add_paragraph()
            continue
        p = doc.add_paragraph()
        paragraph_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
        run = p.add_run(text)
        set_run_font(run, bold=bold, size=size)


def build_report() -> Path:
    doc = Document()
    configure_document(doc)
    add_title_page(doc)
    doc.add_page_break()

    add_section_heading(doc, "ТЕМА РОБОТИ")
    add_text(doc, "Перетворення Фур'є та його застосування для аналізу зображень, фільтрації в частотній області й редагування зображень.")

    add_section_heading(doc, "МЕТА РОБОТИ")
    add_text(
        doc,
        "Ознайомитися з дискретним перетворенням Фур'є (ДПФ) для двовимірних зображень, "
        "дослідити роль амплітуди та фази спектра, реалізувати фільтрацію в частотній області "
        "та виконати редагування зображення шляхом придушення окремих частотних компонентів.",
    )

    add_section_heading(doc, "ЗАВДАННЯ")
    tasks = [
        "Підготувати набір тестових зображень і обчислити для них двовимірне ДПФ.",
        "Побудувати та проаналізувати карти амплітуди й фази спектра.",
        "Провести експерименти зі зміною фази, випадковою фазою, постійною амплітудою та обнуленням чверті спектра.",
        "Реалізувати згорткові фільтри через множення спектрів у частотній області.",
        "Застосувати радіальні маски (НЧ-, смуговий та ВЧ-фільтр) і порівняти результати з просторовою згорткою.",
        "Виконати частотне редагування зображення шляхом придушення піків у спектрі.",
    ]
    for i, task in enumerate(tasks, start=1):
        p = doc.add_paragraph(style="List Number")
        paragraph_format(p, indent=False)
        p.paragraph_format.left_indent = Cm(0)
        run = p.add_run(task)
        set_run_font(run)

    add_section_heading(doc, "ХІД РОБОТИ")

    body_sections = [
        (
            "1. Підготовка середовища та базові функції",
            "У Python налаштовано бібліотеки NumPy, SciPy, scikit-image та Matplotlib. "
            "Реалізовано допоміжні функції перетворення зображень у відтінки сірого, обчислення "
            "спектра ДПФ, логарифмічного відображення амплітуди, реконструкції зображення з амплітуди "
            "та фази, а також застосування радіальних масок у частотній області.",
        ),
        (
            "2. Блок 1. Базові операції перетворення Фур'є",
            "Для десяти тестових зображень з набору scikit-image (camera, coins, moon, page, clock, "
            "text, astronaut, coffee, chelsea, horse) виконано нормалізацію до розміру 128×128 пікселів "
            "і обчислено двовимірне ДПФ. На рис. 1 наведено вихідні зображення.",
        ),
    ]
    for title, text in body_sections:
        add_text(doc, title, bold=True, indent=True)
        add_text(doc, text)

    figures = [
        ("fig_01_cell4_out0.png", "Вихідні тестові зображення після нормалізації"),
        ("fig_02_cell5_out0.png", "Логарифмічні спектри амплітуди для тестових зображень"),
        ("fig_03_cell5_out1.png", "Спектри фази (зсунуті fftshift) для тестових зображень"),
        ("fig_04_cell6_out0.png", "Реконструкція з амплітудою одного зображення та фазою іншого"),
        ("fig_05_cell6_out1.png", "Реконструкція з вихідною амплітудою та випадковою фазою"),
        ("fig_06_cell6_out2.png", "Реконструкція з постійною амплітудою та вихідною фазою"),
        ("fig_07_cell6_out3.png", "Реконструкція після обнулення випадкової чверті спектра амплітуди"),
        ("fig_08_cell8_out0.png", "Спектри оптичних передавальних функцій згорткових ядер"),
        ("fig_09_cell9_out0.png", "Результат фільтрації Sobel (вертикальний) через ДПФ"),
        ("fig_10_cell9_out1.png", "Результат фільтрації Sobel (горизонтальний) через ДПФ"),
        ("fig_11_cell9_out2.png", "Результат гаусового згладжування через ДПФ"),
        ("fig_12_cell9_out3.png", "Результат усереднювального фільтра 5×5 через ДПФ"),
        ("fig_13_cell9_out4.png", "Результат лапласіанового фільтра через ДПФ"),
        ("fig_14_cell9_out5.png", "Результат фільтра Scharr (вертикальний) через ДПФ"),
        ("fig_15_cell9_out6.png", "Результат фільтра Scharr (горизонтальний) через ДПФ"),
        ("fig_16_cell10_out0.png", "Радіальні маски НЧ-, смугового та ВЧ-фільтрів у частотній області"),
        ("fig_17_cell10_out1.png", "Відповідні просторові ядра, отримані з масок"),
        ("fig_18_cell10_out2.png", "Результат НЧ-фільтрації (радіус до 20) для тестових зображень"),
        ("fig_19_cell10_out3.png", "Результат смугової фільтрації (радіуси 18–42)"),
        ("fig_20_cell10_out4.png", "Результат ВЧ-фільтрації (радіус від 40)"),
        ("fig_21_cell11_out1.png", "Порівняння НЧ-фільтрації через ДПФ і просторову згортку"),
        ("fig_22_cell11_out2.png", "Порівняння смугової фільтрації через ДПФ і просторову згортку"),
        ("fig_23_cell11_out3.png", "Порівняння ВЧ-фільтрації через ДПФ і просторову згортку"),
        ("fig_24_cell13_out0.png", "Частотне редагування: придушення піків у спектрі періодичного об'єкта"),
    ]

    add_text(
        doc,
        "Для кожного зображення побудовано логарифмічні карти амплітуди та фази (рис. 2–3). "
        "Експерименти показали, що фаза визначає структуру зображення: обмін фаз між зображеннями "
        "дає гібридні візуальні ефекти (рис. 4), випадкова фаза руйнує впізнаваність (рис. 5), "
        "постійна амплітуда зберігає лише низькочастотну складову (рис. 6), а обнулення чверті "
        "спектра спричиняє артефакти (рис. 7).",
    )
    for idx, (fname, caption) in enumerate(figures[:7], start=1):
        add_figure(doc, ASSETS / fname, caption, idx)

    add_text(doc, "3. Блок 2. Фільтрація зображень через ДПФ", bold=True)
    add_text(
        doc,
        "Сформовано набір згорткових ядер (Sobel, Gaussian, mean, Laplacian, Scharr). "
        "Для кожного ядра обчислено оптичну передавальну функцію (OTF) та виконано фільтрацію "
        "множенням спектрів у частотній області. Результати для різних ядер наведено на рис. 8–15.",
    )
    for idx, (fname, caption) in enumerate(figures[7:15], start=8):
        add_figure(doc, ASSETS / fname, caption, idx)

    add_text(
        doc,
        "Далі застосовано радіальні маски низьких, смугових і високих частот (рис. 16–20). "
        "Порівняння фільтрації через ДПФ і через signal.convolve2d показало дуже малі похибки "
        "(MAE порядку 10⁻¹⁴–10⁻¹³), що підтверджує еквівалентність обох підходів (рис. 21–23).",
    )
    for idx, (fname, caption) in enumerate(figures[15:23], start=16):
        add_figure(doc, ASSETS / fname, caption, idx)

    add_text(doc, "4. Блок 3. Редагування зображення в частотній області", bold=True)
    add_text(
        doc,
        "Створено синтетичне зображення з періодичним об'єктом. У зсунутому спектрі амплітуди "
        "виявлено та придушено 12 найсильніших піків (окрім центральної ДП-компоненти). "
        "Після зворотного перетворення Фур'є періодична структура зменшена, а втрачена інформація "
        "відображена на різниці між оригіналом і відновленим зображенням (рис. 24).",
    )
    add_figure(doc, ASSETS / figures[23][0], figures[23][1], 24)

    add_section_heading(doc, "ВИСНОВКИ")
    conclusions = [
        "У результаті лабораторної роботи я ознайомився з двовимірним дискретним перетворенням Фур'є "
        "та його застосуванням до аналізу зображень.",
        "На основі отриманих знань було налаштовано програмну реалізацію обчислення амплітуди й фази "
        "спектра, експериментів із реконструкцією зображень, фільтрації через ДПФ і частотного редагування.",
        "Експерименти підтвердили, що фаза спектра критично важлива для збереження структури зображення, "
        "а фільтрація в частотній області еквівалентна згортці в просторовій області за умови коректного "
        "перетворення ядра в OTF.",
        "Мету роботи досягнуто: виконано повний цикл дослідження ДПФ — від аналізу спектра до практичної "
        "фільтрації та придушення частотних компонентів на синтетичному зображенні.",
    ]
    for text in conclusions:
        add_text(doc, text)

    doc.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    path = build_report()
    print(f"Saved: {path}")
