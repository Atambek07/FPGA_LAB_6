"""Генерация отчёта по лабораторной работе (оформление по ГОСТ 7.32-2017).

Запуск: uv run --with python-docx python make_report.py
"""
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

ROOT = Path(__file__).resolve().parent
PROJ = ROOT / "Primus"
SHOTS = PROJ / "screenshots"
OUT = ROOT / "Lab_6_Report.docx"

LAB_NO = 6
TOPIC = "Создание базового проекта"
STUDENT = "____________________"
GROUP = "__________"
TEACHER = "____________________"
CITY_YEAR = "2026"

doc = Document()

# базовый стиль: TNR 14, интервал 1.5, абзацный отступ 1.25, по ширине
normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(14)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
pf = normal.paragraph_format
pf.line_spacing = 1.5
pf.first_line_indent = Cm(1.25)
pf.space_before = Pt(0)
pf.space_after = Pt(0)
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.left_margin, sec.right_margin = Cm(3), Cm(1.5)
sec.top_margin, sec.bottom_margin = Cm(2), Cm(2)


def para(text="", align=None, bold=False, indent=True, size=None, after=0):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_after = Pt(after)
    if text:
        r = p.add_run(text)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
    return p


def heading(text):
    """Заголовок раздела: прописные, полужирный, по центру, без точки."""
    p = para(text.upper(), WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=False, after=12)
    p.paragraph_format.keep_with_next = True
    return p


def subheading(text):
    p = para(text, WD_ALIGN_PARAGRAPH.LEFT, bold=True, after=6)
    p.paragraph_format.keep_with_next = True
    return p


fig_no = 0


def figure(path, caption, width_cm=15.5):
    global fig_no
    fig_no += 1
    p = para(align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    para(f"Рисунок {fig_no} – {caption}", WD_ALIGN_PARAGRAPH.CENTER, indent=False, after=12)
    return fig_no


def code(text):
    for line in text.rstrip("\n").split("\n"):
        p = para(indent=False)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(line.replace("\t", "    ") if line else " ")
        r.font.name = "Courier New"
        r.font.size = Pt(12)
    para()


def page_number_footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run()
    for tag, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tag)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = txt
        run._r.append(el)
    run.font.size = Pt(12)


# ================= Титульный лист (без номера страницы) =================
C = WD_ALIGN_PARAGRAPH.CENTER
R = WD_ALIGN_PARAGRAPH.RIGHT
para("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ", C, indent=False)
para("Наименование учебного заведения", C, indent=False)
para("Кафедра ______________________________", C, indent=False)
for _ in range(6):
    para(indent=False)
para("ОТЧЁТ", C, bold=True, indent=False, size=16)
para(f"по лабораторной работе № {LAB_NO}", C, indent=False)
para(f"«{TOPIC}»", C, indent=False)
para("по дисциплине «Микроконтроллеры и ПЛИС»", C, indent=False)
for _ in range(5):
    para(indent=False)
para(f"Выполнил: студент гр. {GROUP}", R, indent=False)
para(STUDENT, R, indent=False)
para(indent=False)
para("Проверил:", R, indent=False)
para(TEACHER, R, indent=False)
for _ in range(6):
    para(indent=False)
para(CITY_YEAR, C, indent=False)

body = doc.add_section(WD_SECTION.NEW_PAGE)
body.footer.is_linked_to_previous = False
page_number_footer(body)

# ================= Основная часть =================
heading("1 Цель и задачи работы")
para("Цель работы – научиться создавать базовый микроконтроллерный проект, "
     "компилировать программу и запускать моделирование устройства.")
para("Задачи работы:")
for t in ("создание папки проекта;", "создание файла Makefile;",
          "создание файла программы;", "компиляция программы;",
          "запуск моделирования устройства."):
    para(f"– {t}")
para()

heading("2 Используемые программные средства")
para("Работа выполнялась в операционной системе Ubuntu Linux. Пакет WinAVR, "
     "указанный в методических указаниях, предназначен для Windows, поэтому "
     "использованы его функциональные аналоги:")
para("– avr-gcc 7.3.0, binutils-avr, avr-libc – компилятор языка С и "
     "библиотеки для микроконтроллеров AVR (аналог компилятора WinAVR);")
para("– GNU Make и вручную составленный Makefile (аналог программы Mfile);")
para("– текстовый редактор (аналог Programmers Notepad);")
para("– SimulIDE 1.1.0 – программа моделирования электронных схем "
     "с микроконтроллерами (используется вместо Proteus ISIS, который "
     "не работает в Linux; методические указания допускают оба варианта).")
para()

heading("3 Ход работы")
subheading("3.1 Задание 1 – создание папки проекта и Makefile")
para("Создана папка проекта Primus. Путь к ней не содержит русских букв, "
     "что требуется для корректной работы SimulIDE:")
code(str(PROJ).replace(str(Path.home()), "~"))
para("Файл Makefile содержит инструкции для компилятора: тип микроконтроллера "
     "(ATmega8), тактовую частоту, ключи оптимизации и порядок получения "
     "файла прошивки main.hex. Содержимое созданного файла Makefile:")
code((PROJ / "Makefile").read_text(encoding="utf-8"))

subheading("3.2 Задание 2 – создание пустой программы и её компиляция")
n = fig_no + 1
para("В папке проекта создан файл main.c с текстом пустой программы. "
     "Программа подключает описание регистров микроконтроллера и выполняет "
     f"бесконечный цикл (рисунок {n}).")
figure(SHOTS / "00_main_c.png", "Текст пустой программы на языке С", 9)
para("Программа скомпилирована командой make (аналог пункта меню "
     f"«Tools – Make all»). Отчёт о компиляции приведён на рисунке {fig_no + 1}.")
n = figure(SHOTS / "01_build.png", "Отчёт об успешной компиляции программы")
para(f"Из отчёта (рисунок {n}) следует, что программа занимает 62 байта "
     "памяти программ (0,8 %) и 0 байт памяти данных; код завершения "
     "равен нулю (Process Exit Code: 0), то есть компиляция прошла успешно.")
para("После компиляции в папке проекта появились файлы main.elf и main.hex. "
     "Файл main.hex содержит машинный код программы в формате Intel HEX "
     f"(рисунок {fig_no + 1}).")
figure(SHOTS / "01b_main_hex.png", "Файлы проекта и машинный код пустой программы", 13)

subheading("3.3 Задание 3 – моделирование проекта в SimulIDE")
para("Запущена программа SimulIDE. На панели компонентов найден "
     "микроконтроллер ATmega8 (раздел «Микроконтроллеры – AVR – atmega») "
     f"и перенесён на схему (рисунок {fig_no + 1}).")
figure(SHOTS / "02_mcu_placed.png", "Размещение микроконтроллера ATmega8 на схеме", 13)
para("Для загрузки прошивки на микроконтроллере вызвано контекстное меню "
     f"и выбран пункт «Загрузить прошивку» (рисунок {fig_no + 1}).")
figure(SHOTS / "03_context_menu.png", "Контекстное меню микроконтроллера", 13)
para(f"В диалоговом окне выбран файл main.hex из папки проекта (рисунок {fig_no + 1}).")
figure(SHOTS / "04_select_hex.png", "Выбор файла прошивки main.hex")
para("После загрузки в окне сообщений появилось сообщение "
     "«Firmware successfully loaded» – прошивка загружена без ошибок "
     f"(рисунок {fig_no + 1}).")
figure(SHOTS / "05_firmware_loaded.png", "Сообщение об успешной загрузке прошивки", 13)
para("Нажата кнопка «Запустить симуляцию». Индикатор состояния сменился "
     "на «Симуляция», время симуляции увеличивается, в окне сообщений "
     "выводится «Simulation Running...», сообщений об ошибках нет "
     f"(рисунок {fig_no + 1}).")
figure(SHOTS / "06_simulation_running.png", "Выполнение моделирования устройства", 13)
para(f"Схема сохранена в папке проекта под именем primus.sim1 (рисунок {fig_no + 1}). "
     "В файле схемы для микроконтроллера указан файл прошивки "
     "Program=\"main.hex\".")
figure(SHOTS / "07_save_circuit.png", "Сохранение схемы в папке проекта")
para("Полученный пустой проект сохранён и может использоваться как шаблон: "
     "для нового проекта достаточно скопировать папку Primus.")
para()

heading("4 Ответы на контрольные вопросы")
subheading("4.1 Для чего нужны языки программирования высокого уровня?")
para("Языки высокого уровня (например, С) позволяют описывать алгоритм "
     "понятными человеку конструкциями – переменными, условиями, циклами, "
     "функциями – без ручной работы с отдельными машинными командами и "
     "регистрами процессора. Это сокращает время разработки, уменьшает число "
     "ошибок, упрощает чтение и сопровождение программ и позволяет переносить "
     "программу на другие микроконтроллеры с минимальными изменениями.")
subheading("4.2 Что такое компилятор? Какую функцию он выполняет?")
para("Компилятор – это программа, которая переводит исходный текст программы "
     "на языке высокого уровня в машинный код конкретного процессора. "
     "Компилятор проверяет программу на синтаксические ошибки, оптимизирует "
     "код и формирует исполняемый файл. В данной работе компилятор avr-gcc "
     "преобразовал файл main.c в машинный код микроконтроллера ATmega8, "
     "который затем записан в файл main.hex для загрузки в микроконтроллер.")
subheading("4.3 Для чего нужно моделировать устройства на микроконтроллерах?")
para("Моделирование позволяет проверить работу схемы и программы до "
     "изготовления реального устройства: найти ошибки в программе и в "
     "схеме, наблюдать состояние выводов и регистров, не рискуя повредить "
     "компоненты. Это сокращает время и стоимость разработки, а также "
     "позволяет выполнять работу при отсутствии реального оборудования.")
para()

heading("Заключение")
para("В ходе лабораторной работы создан базовый проект для микроконтроллера "
     "ATmega8: папка проекта, файл Makefile и файл программы main.c. "
     "Программа успешно скомпилирована (62 байта памяти программ, код "
     "завершения 0), получен файл прошивки main.hex. Прошивка загружена "
     "в модель микроконтроллера в программе SimulIDE, моделирование "
     "запущено и выполняется без ошибок. Полученный проект используется "
     "как шаблон для следующих работ.")

doc.save(OUT)
print(f"saved {OUT} ({fig_no} figures)")
