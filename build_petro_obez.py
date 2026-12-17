#!/usr/bin/env python3
"""Полный реестр обученных лиц Петроинжиниринг.

Штатное расписание не применяется. Недостаток считается по всем людям реестра.
Пустой код, пробел, «нет данных», #N/A и None в итог входят.
Если другого идентификатора нет, такая строка получает код «Без кода N»
и не склеивается с другими строками без кода.
Горизонт расчёта 18.12.2026.
"""

from __future__ import annotations

import calendar
import os
import re
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table as PdfTable

SOURCE = "/cursor/stores/bc-7e1f2cc1-4c9a-4ac6-b172-1a8100ae9b83/uploads/Петроинжиниринг обез.xlsx"
OUT_XLSX = "/agent/repos/-/Анализ РОЛ Петроинжиниринг обез.xlsx"
OUT_PDF = "/agent/repos/-/Анализ РОЛ Петроинжиниринг обез.pdf"
HORIZON = date(2026, 12, 18)
HORIZON_TEXT = "18.12.2026"
INTRO = ""

NAVY = "1F4E79"
PALE_GREEN = "E2EFDA"
GREEN = "C6EFCE"
GREEN_FONT = "006100"
RED = "FFC7CE"
RED_FONT = "9C0006"
BLUE = "BDD7EE"
YELLOW = "FFF2CC"
AMBER_FONT = "833C0C"
WHITE = "FFFFFF"
ZEBRA_NOTE = "FFF8E8"
MONEY = "[$-419]#,##0.00"

BANNED = (
    "уральск",
    "промэнерго",
    "горно-нефтян",
    "пермь-нефть",
    "стройэнергомонтаж",
    "городской учебно",
    "156-785-537",
    "156785537",
)
SOURCE_SECRETS: set[str] = set()

PROGRAM_BY_NAME = {
    "Общие вопросы охраны труда и функционирования системы управления охраной труда": "a46",
    "Безопасные методы и приемы выполнения работ при воздействии вредных и (или) опасных производственных факторов, источников опасности, идентифицированных в рамках специальной оценки условий труда и оценки профессиональных рисков": "b46",
    "Оказание первой помощи пострадавшим": "pp",
    "Использование (применение) средств индивидуальной защиты": "siz",
    "Безопасные методы и приемы выполнения работ на высоте": "height",
    "Безопасные методы и приемы выполнения огневых работ": "fire",
    "Безопасные методы и приемы выполнения работ в ограниченных и замкнутых пространствах (ОЗП)": "ozp",
    "Безопасные методы и приемы выполнения работ, связанные с эксплуатацией подъемных сооружений": "lift",
    "Безопасные методы и приемы выполнения работ, связанные с эксплуатацией сосудов, работающих под избыточным давлением": "vessel",
    "Безопасные методы и приемы выполнения работ при размещении, монтаже, техническом обслуживании и ремонте технологического оборудования (включая технологическое оборудование)": "equip",
    "Безопасные методы и приемы выполнения работ в электроустановках": "electro",
    "Безопасные методы и приемы выполнения строительных работ, в том числе: - окрасочные работы - электросварочные и газосварочные работы": "build",
    "Безопасные методы и приемы выполнения ремонтных, монтажных и демонтажных работ зданий и сооружений": "building",
    "Безопасные методы и приемы выполнения земляных работ": "earth",
    "Безопасные методы и приемы выполнения газоопасных работ": "gas",
    "Безопасные методы и приемы работ с ручным инструментом, в том числе с пиротехническим": "hand",
    "Безопасные методы и приемы выполнения пожароопасных работ": "pfire",
    "Безопасные методы и приемы работ в непосредственной близости от полотна или проезжей части эксплуатируемых автомобильных и железных дорог": "road",
    "Безопасные методы и приемы выполнения работ, связанные с эксплуатацией тепловых энергоустановок": "heat",
    "Безопасные методы и приемы выполнения работ, связанных с опасностью воздействия сильнодействующих и ядовитых веществ": "poison",
    "Безопасные методы и приемы работ с радиоактивными веществами и источниками ионизирующих излучений": "radio",
    "Безопасные методы и приемы работ по перемещению тяжеловесных и крупногабаритных грузов при отсутствии машин соответствующей грузоподъемности и разборке покосившихся и опасных (неправильно уложенных) штабелей круглых лесоматериалов": "cargo",
    "Безопасные методы и приемы при выполнении водолазных работ": "dive",
    "Безопасные методы и приемы работ по поиску, идентификации, обезвреживанию и уничтожению взрывоопасных предметов": "explosive",
    "Безопасные методы и приемы работ в театрах": "theatre",
    "Безопасные методы и приемы работ по валке леса в особо опасных условиях": "forest",
    "Безопасные методы и приемы работ, на участках с патогенным заражением почвы": "soil",
}

PROGRAMS = [
    ("a46", "46а. Общие вопросы охраны труда", "46а", "a46", 3),
    ("b46", "46б. Безопасные методы при вредных и опасных факторах", "46б", "b46", 3),
    ("pp", "Первая помощь пострадавшим", "Первая помощь", "pp", 3),
    ("siz", "Применение СИЗ", "СИЗ", "siz", 3),
    ("height", "46в. Работы на высоте", "Высота", "v46", 3),
    ("fire", "46в. Огневые работы", "Огневые", "v46", 1),
    ("ozp", "46в. Работы в ОЗП", "ОЗП", "v46", 3),
    ("lift", "46в. Подъемные сооружения", "Подъемные сооружения", "v46", 1),
    ("vessel", "46в. Сосуды под давлением", "Сосуды", "v46", 1),
    ("equip", "46в. Технологическое оборудование", "Оборудование", "v46", 1),
    ("electro", "46в. Электроустановки", "Электроустановки", "v46", 1),
    ("build", "46в. Строительные работы", "Стройка", "v46", 1),
    ("building", "46в. Ремонт зданий и сооружений", "Здания", "v46", 1),
    ("earth", "46в. Земляные работы", "Земля", "v46", 1),
    ("gas", "46в. Газоопасные работы", "Газоопасные", "v46", 1),
    ("hand", "46в. Ручной инструмент", "Ручной инструмент", "v46", 1),
    ("pfire", "46в. Пожароопасные работы", "Пожароопасные", "v46", 1),
    ("road", "46в. Работы у полотна дорог", "Дороги", "v46", 1),
    ("heat", "46в. Тепловые энергоустановки", "Тепло", "v46", 1),
    ("poison", "46в. Ядовитые вещества", "Ядовитые", "v46", 1),
    ("radio", "46в. Радиоактивные вещества", "Радиоактивные", "v46", 1),
    ("cargo", "46в. Тяжеловесные грузы", "Грузы", "v46", 1),
    ("dive", "46в. Водолазные работы", "Водолазные", "v46", 1),
    ("explosive", "46в. Взрывоопасные предметы", "Взрывоопасные", "v46", 1),
    ("theatre", "46в. Работы в театрах", "Театры", "v46", 1),
    ("forest", "46в. Валка леса", "Лес", "v46", 1),
    ("soil", "46в. Участки с патогенным заражением почвы", "Патогенная почва", "v46", 1),
]
PROG = {k: {"col": col, "short": short, "kind": kind, "years": years} for k, col, short, kind, years in PROGRAMS}
CORE_KEYS = ["a46", "b46", "pp", "siz"]
V46_KEYS = [k for k, _, _, kind, _ in PROGRAMS if kind == "v46"]
RED_PROTOCOL = {"siz", "pp", "height", "ozp"}
UC_KEYS = [k for k, _, _, _, _ in PROGRAMS if k not in ("pp", "siz")]
KEY_ORDER = {k: i for i, (k, _, _, _, _) in enumerate(PROGRAMS)}

THIN = Border(
    left=Side(style="thin", color="D0D7E2"),
    right=Side(style="thin", color="D0D7E2"),
    top=Side(style="thin", color="D0D7E2"),
    bottom=Side(style="thin", color="D0D7E2"),
)
HEADER_BORDER = Border(
    left=Side(style="thin", color=NAVY),
    right=Side(style="thin", color=NAVY),
    top=Side(style="thin", color=NAVY),
    bottom=Side(style="thin", color=NAVY),
)
FONT = "Calibri"
F_TITLE = Font(name=FONT, size=20, bold=True, color=NAVY)
F_INTRO = Font(name=FONT, size=12, color="1A1A1A")
F_SECTION = Font(name=FONT, size=14, bold=True, color=NAVY)
F_NOTE = Font(name=FONT, size=11, italic=True, color="333333")
F_HEADER = Font(name=FONT, size=10, bold=True, color=WHITE)
F_TEXT = Font(name=FONT, size=10, color="1A1A1A")
F_BOLD = Font(name=FONT, size=10, bold=True, color="1A1A1A")
F_BLUE = Font(name=FONT, size=11, bold=True, color=NAVY)
F_BIG = Font(name=FONT, size=17, bold=True, color=NAVY)
F_GREEN = Font(name=FONT, size=10, color=GREEN_FONT)
F_RED = Font(name=FONT, size=10, color=RED_FONT)
F_YELLOW = Font(name=FONT, size=10, color=AMBER_FONT)
FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_PALE = PatternFill("solid", fgColor=PALE_GREEN)
FILL_GREEN = PatternFill("solid", fgColor=GREEN)
FILL_RED = PatternFill("solid", fgColor=RED)
FILL_BLUE = PatternFill("solid", fgColor=BLUE)
FILL_YELLOW = PatternFill("solid", fgColor=YELLOW)
FILL_TOTAL = PatternFill("solid", fgColor="EEF3F8")
FILL_NOTE = PatternFill("solid", fgColor=ZEBRA_NOTE)
WRAP = Alignment(wrap_text=True, vertical="center", horizontal="left")
WRAP_C = Alignment(wrap_text=True, vertical="center", horizontal="center")
LEFT = Alignment(vertical="center", horizontal="left", wrap_text=False)
CENTER = Alignment(vertical="center", horizontal="center", wrap_text=False)

SHEET_ORDER = [
    "Как читать",
    "Итог",
    "Исходные данные",
    "Сводная",
    "Профессии",
    "Недостаток и избыток обучения",
    "Повторное обучение и просрочка",
    "Распределение внешний внутр УЦ",
    "Протоколы",
    "Экономика",
]


WORKER_STEM = re.compile(
    r"(?<![а-я])("
    r"оператор|электрослесар|слесар|насыпщик|электромонтер|электрогазосвар|электросвар|"
    r"сварщик|машинист|станочник|автоэлектрик|вулканизаторщик|смазчик|"
    r"монтажник|дробильщик|огнеупорщик|футеровщик|пробоотборщик|пробоотбор|формовщик|"
    r"разнорабочий|кладовщик|маркировщик|монтировщик|отделочник|бригадир|лаборант|"
    r"горнорабоч|проходчик|взрывник|крепильщик|вальщик|плотник|бетонщик|"
    r"концентраторщик|плавильщик|рамщик|ламповщик|токар|кузнец|истопник|"
    r"подсобн|путев|кухон|повар|сторож|аппаратчик|регулировщик|кочегар|"
    r"пекар|мойщик|уборщик|уборк|кернорезчик|бункеровщик|стропальщик|плиточник|растворщик|"
    r"весовщик|фрезеровщик|грузчик|медник|грохотовщик|агрегатчик|овощевод|"
    r"шлифовщик|жестянщик|охранник|столяр|флотатор|фильтровальщик|доводчик|"
    r"съемщик|съёмщик|буфетчик|бренд-шеф|работник|наладчик|"
    r"моторист|аккумуляторщик|дефектоскопист|"
    r"рабоч"
    r")"
)
SPECIALIST_WORD = re.compile(
    r"(?<![а-я])("
    r"инженер|технолог|механик|конструктор|проектировщик|метролог|химик|"
    r"эксперт|менеджер|специалист|директор|начальник|руководитель|мастер|техник|"
    r"координатор|инспектор|диспетчер|маркшейдер|геомеханик|управляющий"
    r")(?![а-я])"
)
STRONG_PROD = re.compile(
    r"цемент|клинкер|карьер|мельниц|обжиг|помол|дробил|насып|"
    r"электр|энерго|механик|технолог|химик|химическ|"
    r"лаборатор|лаборант|метролог|рентген|"
    r"ремонт|диагност|наладк|смаз|"
    r"оборудован|гидравлич|компрессор|"
    r"отгруз|склад|диспетчер|"
    r"маркшейдер|геомеханик|горн(?!ич)|"
    r"футер|огнеупор|"
    r"бетон|качеств|"
    r"промышленн|пожарн|окружающ|экологическ|"
    r"строитель|благоустрой|здани|сооружен|"
    r"мобильн|автоматизац|автоматизир|(?<![а-я])асу|"
    r"контрольно-измеритель|(?<![а-я])кип|"
    r"(?<![а-я])техник|техническ|"
    r"упаков|силос|"
    r"производств|цех|участк|смен|"
    r"коммуникац|инженерного обеспечения|"
    r"(?<![а-я])ппр|планово-предупредительн|"
    r"завод|топлив|инспектор|инфраструктур|"
    r"производитель работ|средств охраны|(?<![а-я])тсо(?![а-я])|"
    r"надежност|"
    r"геолог|обогатител|рудник|шахт|подземн|(?<![а-я])зиф(?![а-я])|золотоизвлекател|"
    r"фабрик|хвостов|буров|взрыв|лесн|эксплуатац|аварийн|спасательн|"
    r"(?<![а-я])связ|(?<![а-я])пто(?![а-я])|(?<![а-я])доц(?![а-я])|(?<![а-я])баз|"
    r"фельдшер|гидрометаллург|энергетик|"
    r"техн(?:\.|\s)*контрол|техническ\w*\s+контрол|"
    r"релей|теплотехник|металлург|геодезист|геофизик|гидротехник|бурен|землеустрой|"
    r"наладч|испытан|изыскател|агроном|(?<![а-я])рмм(?![а-я])|гараж|(?<![а-я])тон(?![а-я])|"
    r"обогащ|дробл|извлеч|электроснабжен|(?<![а-я])кип(?![а-я])|кипиа|измерительн|"
    r"входн|здравпункт|(?<![а-я])асд(?![а-я])|(?<![а-я])пб(?![а-я])|"
    r"уборк|(?<![а-я])отк(?![а-я])|(?<![а-я])окс(?![а-я])|"
    r"обустрой|установк|операцион|"
    r"скважин|креплен|обсадн|дефектоскоп|радиацион|сложн\w*\s+работ"
)


def apply_typos(text: str) -> str:
    text = text.replace("водиетль", "водитель").replace("Водиетль", "Водитель")
    text = text.replace("электор", "электро").replace("Электор", "Электро")
    text = text.replace("машиинст", "машинист").replace("Машиинст", "Машинист")
    text = text.replace("маишинист", "машинист").replace("Маишинист", "Машинист")
    text = text.replace("пробоотпрощик", "пробоотборщик").replace("Пробоотпрощик", "Пробоотборщик")
    text = text.replace("аппартчик", "аппаратчик").replace("Аппартчик", "Аппаратчик")
    text = text.replace("электрослерарь", "электрослесарь").replace("Электрослерарь", "Электрослесарь")
    text = text.replace("электрослсесарь", "электрослесарь").replace("Электрослсесарь", "Электрослесарь")
    text = text.replace("фельдшнр", "фельдшер").replace("Фельдшнр", "Фельдшер")
    text = text.replace("благостройств", "благоустройств").replace("Благостройств", "Благоустройств")
    text = text.replace("профессиональй", "профессиональной").replace("Профессиональй", "Профессиональной")
    text = text.replace("инженр", "инженер").replace("Инженр", "Инженер")
    text = text.replace("заведуюшщ", "заведующ").replace("Заведуюшщ", "Заведующ")
    text = text.replace("заведуюший", "заведующий").replace("Заведуюший", "Заведующий")
    text = text.replace("анрегатчик", "агрегатчик").replace("Анрегатчик", "Агрегатчик")
    text = text.replace("манеджер", "менеджер").replace("Манеджер", "Менеджер")
    text = text.replace("землеутр", "землеустр").replace("Землеутр", "Землеустр")
    text = re.sub(r"(?<![А-Яа-яЁё])[Сс]астер(?![А-Яа-яЁё])", "мастер", text)
    text = re.sub(r"(?<![оО])тгрузк", "отгрузк", text)
    text = re.sub(r"(?<![оО])Тгрузк", "Отгрузк", text)
    text = text.replace("ремнонт", "ремонт").replace("Ремнонт", "Ремонт")
    text = text.replace("админимтрир", "администрир").replace("Админимтрир", "Администрир")
    text = text.replace("машинст", "машинист").replace("Машинст", "Машинист")
    text = text.replace("сваржик", "сварщик").replace("Сваржик", "Сварщик")
    text = text.replace("энергтик", "энергетик").replace("Энергтик", "Энергетик")
    text = text.replace("золотоискательн", "золотоизвлекательн").replace("Золотоискательн", "Золотоизвлекательн")
    text = re.sub(r"(?<![сС])пециалист", "специалист", text)
    text = re.sub(r"(?<![сС])Пециалист", "Специалист", text)
    text = text.replace("*", "")
    text = re.sub(r"(?<![А-Яа-яЁё])ст(?![А-Яа-яЁё])", "старший", text)
    text = re.sub(r"(?<![А-Яа-яЁё])Ст(?![А-Яа-яЁё])", "Старший", text)
    text = re.sub(r"вращающих(?!ся)", "вращающихся", text)
    text = re.sub(r"Вращающих(?!ся)", "Вращающихся", text)
    return text


def norm(title: str) -> str:
    s = apply_typos(collapse(title).lower().replace("ё", "е"))
    s = re.sub(r"\s*/[^/]*/\s*", " ", s)
    s = re.sub(r"\s*-\s*", "-", s)
    s = re.sub(r"\s*,\s*", ", ", s)
    s = re.sub(r"\s+", " ", s).strip(" ,.")
    return s


def is_driver(low: str) -> bool:
    # «водитель» внутри «руководитель» водителем не является. «производитель» тоже не водитель.
    return re.search(r"(?<!руко)(?<!из)водитель", low) is not None


def is_worker(low: str) -> bool:
    if is_driver(low):
        return True
    # Подземный электромеханик на ГОК — рабочая профессия, не специалист-механик.
    if re.search(r"(?<![а-я])электромеханик", low) and not re.search(r"инженер|начальник|главн", low):
        return True
    # «газоэлектросварщик»: «сварщик» приклеен к предыдущему слову.
    if re.search(r"свар", low) and not SPECIALIST_WORD.search(low):
        return True
    if re.search(r"(?<![а-я])маш\.", low) and not SPECIALIST_WORD.search(low):
        return True
    # «Контролер продукции» — рабочий. «Финансовый контролер» — нет.
    if re.search(r"контрол[её]р", low) and "финанс" not in low and not SPECIALIST_WORD.search(low):
        return True
    if not WORKER_STEM.search(low):
        return False
    if SPECIALIST_WORD.search(low):
        return False
    return True


def is_master(low: str) -> bool:
    return re.search(r"(?<![а-яе])мастер(?!ск)", low) is not None


def is_deputy(low: str) -> bool:
    if low.startswith("помощник ") or low.startswith("секретарь "):
        return False
    if re.search(r"(?<![а-яе])заместител", low):
        return True
    # «зам» без точки: «зам начальника», но не «замена» и не «замкнутый».
    return re.search(r"(?<![а-яе])зам(?:\.|(?![а-яе]))", low) is not None


def is_head(low: str) -> bool:
    if low.startswith("помощник ") or low.startswith("секретарь "):
        return False
    if re.search(r"(?<![а-яе])зав\.", low):
        return True
    return re.search(
        r"(?<![а-яе])(начальник|руководитель|заведующ|директор|управляющ)",
        low,
    ) is not None


def is_ot(low: str) -> bool:
    if any(s in low for s in ("охране труда", "охраны труда", "охрана труда")):
        return True
    # «Инженер по ОТ», в том числе без расшифровки и рядом с ПБ: «по ОТи ПБ».
    if re.search(r"(?<![а-я])от(?![а-я])", low):
        return True
    if re.search(r"(?<![а-я])оти(?![а-я])", low) and re.search(r"(?<![а-я])пб(?![а-я])", low):
        return True
    return False


def is_chief(low: str, role: str) -> bool:
    return re.search(rf"(?<![а-яе])главн\w*\s+{role}", low) is not None


def is_deputy_of_chief(low: str, role: str) -> bool:
    """«Заместитель главного энергетика» — заместитель, не сам главный энергетик."""
    return re.search(rf"заместител\w*\s+главн\w*\s+{role}", low) is not None


def is_named_chief(low: str, role: str) -> bool:
    return is_chief(low, role) and not is_deputy_of_chief(low, role)


def office_override(low: str, ot: bool) -> str | None:
    """46б не нужна: офис и коммерция, даже если в должности есть производственное слово."""
    if ot:
        return None
    if "документооборот" in low or "делопроизвод" in low:
        return "docs_office"
    if re.search(r"техник по учет", low):
        return "accounting_office"
    if "магазин" in low or "товаровед" in low:
        return "shop"
    if any(s in low for s in ("ассессор", "оспариван", "call-центр", "колл-центр", "call центра", "колл центра")):
        return "office_example"
    if "маркетолог" in low:
        return "commercial"
    if "персональн" in low and "менеджер" in low:
        return "commercial"
    if ("гражданск" in low and "оборон" in low) or "чрезвычайн" in low or "го и чс" in low:
        if re.search(r"(?<![а-я])пб(?![а-я])", low) or "промышленн" in low:
            return None
        return "civil_defense"
    if "защите актива" in low or "защита актива" in low or "по режиму" in low:
        return "security_office"
    if "отдых" in low:
        return "recreation"
    if "комплектац" in low or re.search(r"(?<![а-я])мтс(?![а-я])", low) or (
        "снабжен" in low and "электроснабжен" not in low and "водоснабжен" not in low
    ):
        return "procurement"
    if "материально-техническ" in low:
        return "procurement"
    if "комендант" in low:
        return "admin"
    if re.search(r"(?<![а-я])ахо(?![а-я])", low):
        return "admin"
    if "управленческ" in low and "учет" in low:
        return "accounting_office"
    if "системн" in low and "администратор" in low and "техник" not in low and "связ" not in low:
        return "it"
    if "поддержк" in low and not re.search(r"ремонт|оборудован|горн|аварийн|производ|связ", low):
        return "support_office"
    if "программист" in low:
        return "programmer"
    if "маркетинг" in low or "мерчендайзер" in low:
        return "commercial"
    if "продаж" in low or "клиент" in low or "партнер" in low:
        return "commercial"
    if "закуп" in low:
        return "procurement"
    if any(s in low for s in ("кадр", "персонал", "заработн", "талант", "обучению и развитию")):
        return "hr"
    if any(s in low for s in ("бухгалтер", "юрист", "архивар", "делопроизводитель", "секретар")):
        return "admin_staff"
    if "офис" in low or "административн" in low:
        return "admin"
    if any(s in low for s in ("финанс", "налогов", "декарбониз", "корпоративн")):
        return "corporate"
    if "правов" in low and "производ" not in low:
        return "legal"
    if "логистик" in low and "отгруз" not in low:
        return "logistics"
    if "информационн" in low or "сетев" in low:
        return "it"
    if "базовых сервисов" in low or "поддержки пользователей" in low:
        return "it"
    if "рабочих мест" in low or "пользовател" in low:
        return "it"
    if "цифровизац" in low and "производ" not in low and "автоматизац" not in low:
        return "it"
    if "аналитик" in low and "производ" not in low and "автоматизац" not in low:
        return "analyst"
    if "дюкталь" in low or "бизнес инженер" in low or "бизнес-инженер" in low:
        return "commercial_product"
    if "поддержки бизнеса" in low or "портфеля проектов" in low:
        return "office_projects"
    if "инвестиц" in low:
        return "investment"
    if re.search(r"менеджер по проектам", low):
        return "project_manager"
    if "поддержки проектов" in low:
        return "project_support"
    if re.search(r"руководитель направления,\s*инфраструктура", low):
        return "infra_office"
    if "банками" in low or "с банками" in low:
        return "banks"
    if "столов" in low:
        return "canteen"
    if "пропусков" in low:
        return "pass_office"
    if "транспортной безопасности" in low:
        return "transport_security"
    if "корпоративной безопасности" in low or "объектовой безопасности" in low:
        return "security_office"
    if re.search(r"директор по безопасности", low):
        return "security_office"
    if re.search(r"служб[аы] безопасности", low) and "промышлен" not in low and "пожарн" not in low:
        return "security_office"
    if "го и чс" in low:
        return "civil_defense"
    if "общественн" in low or "государственн" in low:
        return "public_relations"
    if (
        "планирован" in low
        and "электроснабжен" not in low
        and not re.search(r"ремонт|диагност|обслуживан|оборудован|горн", low)
    ):
        return "planning_office"
    if re.search(r"(?<![а-я])экономист", low) or "переводчик" in low or "ревизор" in low or "методолог" in low:
        return "office_example"
    return None


def production_status(low: str, ot: bool, master: bool, worker: bool, chiefs: tuple[bool, bool, bool, bool]) -> tuple[bool, str]:
    if worker:
        return True, "worker"
    if master:
        return True, "master"
    if any(chiefs):
        return True, "chief"
    if ot:
        return True, "ot"
    if low in {"инженер", "инженер-механик"} or re.fullmatch(
        r"(старший |ведущий |главный |младший )?инженер(?:\s+\d+\s+категории)?",
        low,
    ):
        return True, "bare_engineer"
    override = office_override(low, ot)
    if override:
        return False, override
    # Директор филиала ведёт производственную площадку, а не офисную функцию.
    if "директор" in low and re.search(r"(?<![а-я])филиал", low):
        return True, "branch_director"
    if STRONG_PROD.search(low):
        return True, "prod"
    return False, "office_default"


@dataclass
class Role:
    needs_46a: bool
    needs_46b: bool
    needs_pp: bool
    production: bool
    is_office: bool
    must_external: bool
    siz_exception: bool
    reason: str


def siz_exception_of(low: str) -> bool:
    if any(s in low for s in ("горничн", "продавец", "клерк", "делопроизводитель", "прачеч", "стиральн", "стирк", "бренд-шеф")):
        return True
    if "пекар" in low:
        return True
    if "мойщик" in low and "лаборатор" not in low:
        return True
    if is_driver(low) and any(s in low for s in ("автобус", "категории d", "категории д", "категория d", "категория д")):
        return True
    kitchen = any(s in low for s in ("повар", "буфетчик", "кухон", "столов", "пекар"))
    if not kitchen:
        return False
    stripped = low
    for token in ("повар", "буфетчик", "кухонн", "кухон", "столов", "пекар"):
        stripped = stripped.replace(token, " ")
    # «кухонный рабочий» — кухня. «разнорабочий» остаётся второй профессией.
    stripped = re.sub(r"(?<![а-я])рабоч\w*", " ", stripped)
    if WORKER_STEM.search(stripped) or is_driver(stripped):
        return False
    return True


def classify(title: str) -> Role:
    low = norm(title)
    ot = is_ot(low)
    chief_m = is_chief(low, "механик")
    chief_t = is_chief(low, "технолог")
    chief_p = is_chief(low, "энергетик")
    chief_e = is_chief(low, "инженер")
    master = is_master(low)
    deputy = is_deputy(low)
    head = is_head(low)
    worker = is_worker(low)
    needs_46a = head or deputy or master or ot or chief_m or chief_t or chief_p or chief_e
    production, reason = production_status(low, ot, master, worker, (chief_m, chief_t, chief_p, chief_e))
    return Role(
        needs_46a=needs_46a,
        needs_46b=production,
        needs_pp=worker or is_driver(low) or ot or is_named_chief(low, "технолог") or is_named_chief(low, "энергетик"),
        production=production,
        is_office=not production,
        must_external=needs_46a,
        siz_exception=siz_exception_of(low),
        reason=reason,
    )


def needs_siz(role: Role, has_height: bool, has_ozp: bool) -> bool:
    if has_height or has_ozp:
        return True
    if role.siz_exception:
        return False
    return role.production

def add_months(d: date, months: int) -> date:
    y = d.year + (d.month - 1 + months) // 12
    m = (d.month - 1 + months) % 12 + 1
    last = calendar.monthrange(y, m)[1]
    return date(y, m, min(d.day, last))


def quota_split(rows: list, years: int) -> tuple[list, list]:
    ordered = sorted(rows, key=lambda r: (r.date, str(r.reg)))
    if not ordered:
        return [], []
    kept = [ordered[0]]
    extra = []
    for row in ordered[1:]:
        prev = kept[-1].date
        anniversary = add_months(prev, years * 12)
        window = add_months(anniversary, -3)
        if window <= row.date <= anniversary or row.date > anniversary:
            kept.append(row)
        else:
            extra.append(row)
    return kept, extra


def overdue_pair(dates: list[date], years: int) -> bool:
    uniq = sorted(set(dates))
    if not uniq:
        return False
    months = years * 12
    for left, right in zip(uniq, uniq[1:]):
        if right > add_months(left, months):
            return True
    return HORIZON > add_months(uniq[-1], months)


DATE_FIXES: list[str] = []


def plausible_year(year: int) -> bool:
    return 2018 <= year <= HORIZON.year


def parse_date(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        serial = int(value)
        if serial > 20000:
            return date(1899, 12, 30) + timedelta(days=serial)
    text = str(value).strip()
    if re.fullmatch(r"\d+(\.0+)?", text):
        serial = int(float(text))
        if serial > 20000:
            return date(1899, 12, 30) + timedelta(days=serial)
    head = text[:10]
    if "-" in head:
        return datetime.strptime(head, "%Y-%m-%d").date()
    return datetime.strptime(head, "%d.%m.%Y").date()


def protocol_year(protocol: str) -> int | None:
    match = re.search(r"(?:/|-)(\d{2})(?:\D|$)", str(protocol or ""))
    if not match:
        return None
    year = 2000 + int(match.group(1))
    return year if plausible_year(year) else None


def fix_garbage(parsed: date | None, donors: list[date | None], protocol: str, field: str) -> date | None:
    """Мусорный год (например 8023) заменяется годом даты внесения или номером протокола."""
    if parsed is None or plausible_year(parsed.year):
        return parsed
    year = None
    reason = ""
    for donor in donors:
        if donor is not None and plausible_year(donor.year):
            year = donor.year
            reason = "по дате внесения или дате протокола"
            break
    if year is None:
        hinted = protocol_year(protocol)
        if hinted is not None:
            year = hinted
            reason = "по номеру протокола"
    if year is None and parsed.year == 8023:
        year = 2023
        reason = "год 8023 заменён на 2023"
    if year is None:
        DATE_FIXES.append(f"{field}: год {parsed:%d.%m.%Y} не исправлен, нет опорной даты")
        return parsed
    fixed = date(year, parsed.month, min(parsed.day, calendar.monthrange(year, parsed.month)[1]))
    DATE_FIXES.append(f"{field}: {parsed:%d.%m.%Y} → {fixed:%d.%m.%Y}, {reason}")
    return fixed


def remember_secret(value) -> None:
    text = collapse(value)
    if not text:
        return
    compact = re.sub(r"\s+", "", text)
    if re.fullmatch(r"\d{10}|\d{12}", compact):
        SOURCE_SECRETS.add(compact)
        return
    lowered = text.lower().replace("ё", "е")
    if len(lowered) >= 12:
        SOURCE_SECRETS.add(lowered)


def normalize_program(name: str) -> str:
    text = collapse(name).replace("ё", "е").replace("Ё", "Е")
    return text.replace("–", "-").replace("—", "-").replace("«", '"').replace("»", '"')


def build_labels(codes_in_order: list) -> dict:
    labels = {}
    used = set()
    pending = []
    for code in codes_in_order:
        text = collapse(code)
        if not text or text in labels:
            continue
        match = re.fullmatch(r"работник\s+(\d+)", text, flags=re.IGNORECASE)
        if match or re.fullmatch(r"\d+", text):
            number = int(match.group(1) if match else text)
            labels[text] = (number, f"Работник {number}")
            used.add(number)
        elif text not in pending:
            pending.append(text)
    nxt = 1
    for text in pending:
        while nxt in used:
            nxt += 1
        labels[text] = (nxt, f"Работник {nxt}")
        used.add(nxt)
        nxt += 1
    return labels


def code_sort(code):
    if isinstance(code, int):
        return (0, code, "")
    text = str(code)
    match = re.search(r"(\d+)$", text)
    return (1, int(match.group(1)) if match else 0, text)


def person_label(code) -> str:
    if isinstance(code, int):
        return f"Работник {code}"
    text = collapse(code)
    match = re.fullmatch(r"работник\s+(\d+)", text, flags=re.IGNORECASE)
    if match:
        return f"Работник {int(match.group(1))}"
    if re.fullmatch(r"\d+", text):
        return f"Работник {int(text)}"
    return text


def known_label(value) -> bool:
    text = str(value or "")
    return text.startswith("Работник ") or text.startswith("Без кода ")


def clean_title(title: str) -> str:
    """Номер, похожий на личный идентификатор, в должность не переносим."""
    text = collapse(title)
    compact = re.sub(r"\D", "", text)
    if re.search(r"\d{3}-\d{3}-\d{3}", text) or re.fullmatch(r"\d{11}", compact):
        return "Должность не указана"
    return text


def collapse(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def profession_group(title: str) -> str:
    cleaned = apply_typos(collapse(title).replace("ё", "е").replace("Ё", "Е"))
    cleaned = re.sub(r"\s*/[^/]*/\s*", " ", cleaned)
    cleaned = re.sub(r",?\s*\d+\s+разряда\b", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\(\s*\)", "", cleaned)
    cleaned = re.sub(r",\s*\d+\s*$", "", cleaned)
    cleaned = re.sub(r"\s*-\s*", "-", cleaned)
    cleaned = re.sub(r"\s*,\s*", ", ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" ,.")
    if cleaned:
        cleaned = cleaned[0].upper() + cleaned[1:]
    return cleaned


def place_of(employer_inn, trainer_inn) -> str:
    emp = re.sub(r"\D", "", str(employer_inn or ""))
    trn = re.sub(r"\D", "", str(trainer_inn or ""))
    if emp and trn and emp == trn:
        return "у работодателя"
    return "внешний учебный центр"


def place_of_text(value) -> str:
    text = collapse(value).lower().replace("ё", "е")
    if not text:
        return "внешний учебный центр"
    if "работодател" in text or text in {"внутр", "внутреннее", "внутренний", "у работодателя"}:
        return "у работодателя"
    return "внешний учебный центр"


def is_success(result: str) -> bool:
    text = collapse(result).lower().replace("ё", "е")
    if text.startswith("не"):
        return False
    return text in {"успешно", "удовлетворительно", "сдал"} or text.startswith("успешно")


def is_annulled(value) -> bool:
    text = collapse(value).lower().replace("ё", "е")
    if text in {"", "нет", "no", "false", "0"}:
        return False
    if text in {"да", "yes", "true", "1"} or text.startswith("аннулир"):
        return True
    return False


def ru_rows(n: int) -> str:
    n = abs(int(n))
    if 11 <= n % 100 <= 14:
        return "строк"
    if n % 10 == 1:
        return "строка"
    if n % 10 in (2, 3, 4):
        return "строки"
    return "строк"


def uniq_keep(items) -> list:
    out = []
    for item in items:
        if item not in out:
            out.append(item)
    return out


@dataclass
class Rec:
    reg: object
    pack: object
    code: int | None
    label: str
    title: str
    group: str
    program: str
    key: str
    date: date
    result: str
    annulled: bool
    annul_date: date | None
    place: str
    protocol: str
    credit: bool
    entry_date: date | None
    on_staff: bool
    trainer: str


SS_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def code_missing(value) -> bool:
    if value is None:
        return True
    text = collapse(value).replace("ё", "е")
    if text == "":
        return True
    return text.lower() in {"none", "nan", "n/a", "#n/a", "#n/a!", "#н/д", "н/д", "н/а", "нет данных"}


def _cell_value(cell, strings: list[str]):
    kind = cell.attrib.get("t")
    node = cell.find(f"{SS_NS}v")
    inline = cell.find(f"{SS_NS}is")
    if kind == "s" and node is not None and node.text:
        return strings[int(node.text)]
    if kind == "inlineStr" and inline is not None:
        return "".join(part.text or "" for part in inline.iter(f"{SS_NS}t"))
    if node is not None:
        return node.text
    return None


def _col_index(ref: str) -> int:
    number = 0
    for char in ref:
        if char.isalpha():
            number = number * 26 + (ord(char.upper()) - 64)
        else:
            break
    return number


NO_CODE = {"rows": 0, "people": 0}
REDACTED = {"rows": 0}


def place_of_inns(employer_inn, trainer_inn) -> str:
    emp = re.sub(r"\D", "", str(employer_inn or ""))
    trn = re.sub(r"\D", "", str(trainer_inn or ""))
    if emp and trn and emp == trn:
        return "у работодателя"
    return "внешний учебный центр"


def read_registry_rows() -> list[dict]:
    """Поток листа «Реестр» (sheet2). Штатку не читаем."""
    with zipfile.ZipFile(SOURCE) as book:
        root = ET.fromstring(book.read("xl/sharedStrings.xml"))
        strings = []
        for item in root.findall(f"{SS_NS}si"):
            strings.append("".join(part.text or "" for part in item.iter(f"{SS_NS}t")))
        records = []
        with book.open("xl/worksheets/sheet2.xml") as handle:
            for _event, elem in ET.iterparse(handle, events=("end",)):
                if elem.tag != f"{SS_NS}row":
                    continue
                cells = {}
                row_number = int(elem.attrib.get("r", "0"))
                for cell in elem.findall(f"{SS_NS}c"):
                    cells[_col_index(cell.attrib.get("r", "A1"))] = _cell_value(cell, strings)
                elem.clear()
                if row_number == 1:
                    records.append(cells)
                    continue
                if any(value not in (None, "") for value in cells.values()):
                    records.append(cells)
    if not records:
        raise SystemExit("Выгрузка пустая")
    return records


def load_rows() -> list[Rec]:
    """Лист выгрузки. Штатное расписание отдельным источником не читается."""
    DATE_FIXES.clear()
    SOURCE_SECRETS.clear()
    NO_CODE["rows"] = 0
    NO_CODE["people"] = 0
    REDACTED["rows"] = 0
    wb = load_workbook(SOURCE, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    grid = [tuple(row) for row in ws.iter_rows(values_only=True)]
    wb.close()
    if not grid:
        raise SystemExit("Выгрузка пустая")
    header = [collapse(cell) for cell in grid[0]]
    idx = {name: position for position, name in enumerate(header) if name}
    org_header = "Наименование организации проводившей обучение"
    needed = [
        "Номер в реестре",
        "Id пакета",
        "ФИО КОД",
        "Наименование работодателя",
        "ИНН работодателя",
        "Должность",
        org_header,
        "ИНН организации проводившей обучение",
        "Номер протокола",
        "Программа обучения",
        "Дата проверки знаний",
        "Результат",
        "Дата внесения в реестр",
        "Аннулировано",
        "Дата аннулирования",
    ]
    missing = [name for name in needed if name not in idx]
    if missing:
        raise SystemExit(f"В выгрузке нет колонок: {missing}")
    known = {normalize_program(name): key for name, key in PROGRAM_BY_NAME.items()}
    pending = grid[1:]
    labels = build_labels(
        [raw[idx["ФИО КОД"]] for raw in pending if not code_missing(raw[idx["ФИО КОД"]])]
    )
    out = []
    unknown = []
    no_code_rows = 0
    for raw in pending:
        if not any(value not in (None, "") for value in raw):
            continue
        employer = collapse(raw[idx["Наименование работодателя"]])
        trainer = collapse(raw[idx[org_header]])
        remember_secret(employer)
        remember_secret(raw[idx["ИНН работодателя"]])
        remember_secret(trainer)
        remember_secret(raw[idx["ИНН организации проводившей обучение"]])
        program = normalize_program(raw[idx["Программа обучения"]])
        key = known.get(program)
        if key is None:
            unknown.append(program)
            continue
        annulled = is_annulled(raw[idx["Аннулировано"]])
        result = collapse(raw[idx["Результат"]])
        raw_title = collapse(raw[idx["Должность"]])
        title = clean_title(raw_title)
        if title != raw_title:
            remember_secret(raw_title)
            remember_secret(re.sub(r"\D", "", raw_title))
            REDACTED["rows"] += 1
        protocol_raw = raw[idx["Номер протокола"]]
        protocol = "" if protocol_raw is None else str(protocol_raw).strip()
        entry_raw = parse_date(raw[idx["Дата внесения в реестр"]])
        checked_raw = parse_date(raw[idx["Дата проверки знаний"]])
        annul_raw = parse_date(raw[idx["Дата аннулирования"]])
        entry_date = fix_garbage(entry_raw, [checked_raw], protocol, "дата внесения")
        checked = fix_garbage(checked_raw, [entry_date, entry_raw], protocol, "дата проверки знаний")
        annul_date = fix_garbage(annul_raw, [entry_date, checked], protocol, "дата аннулирования")
        if checked is None:
            raise SystemExit(f"Пустая дата проверки знаний, реестр {raw[idx['Номер в реестре']]}")
        # Id внешней системы пустой, номер реестра — на строку, а не на человека.
        # Пустой код не склеиваем: каждая такая строка — отдельный «Без кода N».
        if code_missing(raw[idx["ФИО КОД"]]):
            no_code_rows += 1
            label = f"Без кода {no_code_rows}"
            code_value = label
        else:
            code_key = collapse(raw[idx["ФИО КОД"]])
            code_value, label = labels[code_key]
            if not label.startswith("Работник "):
                raise SystemExit("Код работника не обезличен")
        out.append(
            Rec(
                reg=raw[idx["Номер в реестре"]],
                pack=raw[idx["Id пакета"]],
                code=code_value,
                label=label,
                title=title,
                group=profession_group(title),
                program=program,
                key=key,
                date=checked,
                result=result,
                annulled=annulled,
                annul_date=annul_date,
                place=place_of_inns(raw[idx["ИНН работодателя"]], raw[idx["ИНН организации проводившей обучение"]]),
                protocol=protocol,
                credit=(not annulled) and is_success(result),
                entry_date=entry_date,
                on_staff=True,
                trainer="",
            )
        )
    if unknown:
        raise SystemExit("Не сопоставлена программа:\n" + "\n".join(sorted(set(unknown))))
    # Другого идентификатора нет, поэтому люди без кода равны числу таких строк.
    NO_CODE["rows"] = no_code_rows
    NO_CODE["people"] = no_code_rows
    return out


def assert_roles(rows: list[Rec]) -> None:
    seen = set()
    for title in (r.title for r in rows):
        if title in seen:
            continue
        seen.add(title)
        role = classify(title)
        low = norm(title)
        if is_worker(low) and not is_master(low) and not is_head(low):
            assert role.needs_46b and role.needs_pp and not role.needs_46a, (title, role)
        if is_named_chief(low, "технолог"):
            assert role.needs_46a and role.needs_46b and role.needs_pp and role.must_external, title
        if is_deputy_of_chief(low, "технолог"):
            assert role.needs_46a and role.needs_46b and not role.needs_pp and role.must_external, title
        if is_named_chief(low, "энергетик"):
            assert role.needs_46a and role.needs_46b and role.needs_pp and role.must_external, title
        if is_deputy_of_chief(low, "энергетик"):
            assert role.needs_46a and role.needs_46b and not role.needs_pp and role.must_external, title
        if is_chief(low, "механик"):
            assert role.needs_46a and role.needs_46b and not role.needs_pp and role.must_external, title
        if is_chief(low, "инженер"):
            assert role.needs_46a and role.needs_46b and not role.needs_pp, title
        if (
            re.search(r"(?<![а-яе])руководитель", low)
            and not low.startswith("секретарь ")
            and not low.startswith("помощник ")
        ):
            assert not is_driver(low), title
            assert role.needs_46a and role.must_external, title
    samples = {
        "Электрогазосварщик 5 разряда": dict(b=True, pp=True, a=False),
        "Лаборант рентгеноспектрального анализа": dict(b=True, pp=True, a=False),
        "Инженер-лаборант": dict(b=True, pp=False, a=False),
        "Кладовщик": dict(b=True, pp=True, a=False),
        "Водитель автомобиля": dict(b=True, pp=True, a=False, siz=False),
        "Водитель автобуса": dict(b=True, pp=True, a=False, siz=True),
        "Главный технолог": dict(b=True, pp=True, a=True, ext=True),
        "Главный энергетик": dict(b=True, pp=True, a=True, ext=True),
        "Главный механик": dict(b=True, pp=False, a=True, ext=True),
        "Главный электрик": dict(b=True, pp=False, a=False, ext=False),
        "Специалист по охране труда 1 категории": dict(b=True, pp=True, a=True, ext=True),
        "Инженер по планированию": dict(b=False, pp=False, a=False),
        "Бухгалтер": dict(b=False, a=False, pp=False),
        "Юрист": dict(b=False, a=False, pp=False),
        "Архивариус": dict(b=False, a=False, pp=False),
        "Офис-менеджер": dict(b=False, a=False, pp=False),
        "Ведущий менеджер по проектам": dict(b=False, a=False, pp=False),
        "Директор по персоналу": dict(b=False, a=True),
        "Директор по закупкам": dict(b=False, a=True),
        "Директор по корпоративным отношениям и устойчивому развитию": dict(b=False, a=True),
        "Директор завода": dict(b=True, a=True, pp=False),
        "Технический директор": dict(b=True, a=True, pp=False),
        "Заведующий столовой": dict(b=False, a=True, pp=False),
        "Начальник смены": dict(b=True, a=True, pp=False),
        "Помощник начальника смены": dict(b=True, a=False, pp=False),
        "Мастер по ремонту": dict(b=True, a=True, pp=False),
        "Руководитель производства": dict(b=True, a=True, pp=False),
        "Начальник отдела продаж": dict(b=False, a=True),
        "Финансовый контролер производственного кластера": dict(b=False, a=False, pp=False),
        "Инженер-программист по автоматизированным системам управления производством": dict(b=False, a=False, pp=False),
        "Инженер-технолог": dict(b=True, a=False, pp=False),
        "Секретарь руководителя": dict(b=False, a=False, pp=False),
        "Заместитель директора по связям с государственными органами и общественностью": dict(b=False, a=True),
        "Горнорабочий с полным рабочим днем под землей": dict(b=True, pp=True, a=False),
        "Проходчик с полным рабочим днем под землей": dict(b=True, pp=True, a=False),
        "Проходчику": dict(b=True, pp=True, a=False),
        "Геолог 2 категории": dict(b=True, pp=False, a=False),
        "Главный геолог": dict(b=True, pp=False, a=False, ext=False),
        "Главный обогатитель": dict(b=True, pp=False, a=False, ext=False),
        "Главный маркшейдер": dict(b=True, pp=False, a=False, ext=False),
        "Повар": dict(b=True, pp=True, a=False, siz=True),
        "Кухонный рабочий": dict(b=True, pp=True, a=False, siz=True),
        "Разнорабочий с правом работы кухонным рабочим": dict(b=True, pp=True, a=False, siz=False),
        "Инвестиционный менеджер": dict(b=False, pp=False, a=False),
        "Инспектор отдела кадров": dict(b=False, pp=False, a=False),
        "Заведующая складом": dict(b=True, a=True, pp=False, ext=True),
        "Зам. Начальника ЗИФ": dict(b=True, a=True, pp=False, ext=True),
        "Начальник рудника": dict(b=True, a=True, pp=False, ext=True),
        "Ведущий специалист по охране труда и промышленной безопасности": dict(b=True, pp=True, a=True, ext=True),
        "Секретарь-делопроизводитель": dict(b=False, a=False, pp=False),
        "Водитель погрузчика": dict(b=True, pp=True, a=False, siz=False),
        "Аналитик по материально-техническим запасам": dict(b=False, a=False, pp=False),
        "Ведущий инженер по горному планированию": dict(b=True, a=False, pp=False),
        "Фельдшер": dict(b=True, pp=False, a=False),
        "Подземный электромеханик с полным рабочим днем под землей": dict(b=True, pp=True, a=False),
        "Механик": dict(b=True, pp=False, a=False),
        "Специалист по гражданской обороне и чрезвычайным ситуациям": dict(b=False, a=False, pp=False),
        "Ведущий инженер": dict(b=True, a=False, pp=False),
        "Кладовщик с вмененными обязанностями бухгалтера по учету материалов": dict(b=True, pp=True, a=False),
        "Управляющий базой отдыха": dict(b=False, a=True, pp=False),
        "Электрослесарь по обслуживанию и ремонту оборудования": dict(b=True, pp=True, a=False),
        "Подземный электрослесарь (дежурный) по ремонту оборудования с полным рабочим днем под землей": dict(b=True, pp=True, a=False),
        "Инженер-энергетик": dict(b=True, pp=False, a=False),
        "зам начальника дробильно-сортир. комплекса": dict(b=True, a=True, pp=False, ext=True),
        "зам директора по МТС": dict(b=False, a=True, pp=False, ext=True),
        "зам директора по безопасности и сохранности": dict(b=False, a=True, pp=False, ext=True),
        "Главный энергтик": dict(b=True, a=True, pp=True, ext=True),
        "Пекарь": dict(b=True, pp=True, a=False, siz=True),
        "Водитель вахтового автобуса": dict(b=True, pp=True, a=False, siz=True),
        "Машинист по стирке и ремонту спецодежды": dict(b=True, pp=True, a=False, siz=True),
        "ведущий инженер по ПБ, ОТ и ООС": dict(b=True, pp=True, a=True, ext=True),
        "Инженер технической поддержки": dict(b=False, a=False, pp=False),
        "Главный экономист": dict(b=False, a=False, pp=False),
        "Кернорезчик": dict(b=True, pp=True, a=False),
        "Бункеровщик": dict(b=True, pp=True, a=False),
        "Стропальщик": dict(b=True, pp=True, a=False),
        "Плиточник": dict(b=True, pp=True, a=False),
        "Мойщик посуды": dict(b=True, pp=True, a=False, siz=True),
        "Мойщик лабораторной посуды": dict(b=True, pp=True, a=False, siz=False),
        "Уборщик производственных и служебных помещений": dict(b=True, pp=True, a=False),
        "Начальник отдела": dict(b=False, a=True, pp=False, ext=True),
        "Начальник отдела техн контроля": dict(b=True, a=True, pp=False, ext=True),
        "Заместитель директора по производству": dict(b=True, a=True, pp=False, ext=True),
        "Главный геолог": dict(b=True, pp=False, a=False, ext=False),
        "Инженер по планированию ремонтов": dict(b=True, a=False, pp=False),
        "ст мастер перерабатывающего комплекса": dict(b=True, a=True, pp=False, ext=True),
        "Руководитель транспортного отдела": dict(b=False, a=True, pp=False, ext=True),
    }
    for title, expect in samples.items():
        role = classify(title)
        if "b" in expect:
            assert role.needs_46b is expect["b"], (title, role)
        if "a" in expect:
            assert role.needs_46a is expect["a"], (title, role)
        if "pp" in expect:
            assert role.needs_pp is expect["pp"], (title, role)
        if "siz" in expect:
            assert role.siz_exception is expect["siz"], (title, role)
        if "ext" in expect:
            assert role.must_external is expect["ext"], (title, role)


def events_by_date(rows: list[Rec]) -> list[Rec]:
    """Одна дата проверки знаний одного человека по программе — одно обучение."""
    chosen = {}
    for row in sorted(rows, key=lambda r: (code_sort(r.code), r.date, str(r.reg))):
        chosen.setdefault((row.code, row.date), row)
    return [chosen[key] for key in sorted(chosen, key=lambda item: (code_sort(item[0]), item[1]))]


def build_model(rows: list[Rec]) -> dict:
    check_dates = [r.date for r in rows if r.date]
    entry_dates = [r.entry_date for r in rows if r.entry_date]
    date_range = f"{min(check_dates):%d.%m.%Y}–{max(check_dates):%d.%m.%Y}"
    if entry_dates:
        entry_range = f"{min(entry_dates):%d.%m.%Y}–{max(entry_dates):%d.%m.%Y}"
    else:
        entry_range = "нет в выгрузке"

    by_person = defaultdict(list)
    for row in rows:
        if row.on_staff:
            by_person[row.code].append(row)

    people = {}
    for code, group in by_person.items():
        titles = uniq_keep(r.title for r in group)
        roles = [classify(t) for t in titles]
        credit = [r for r in group if r.credit]
        passed = {r.key for r in credit}
        has_height = "height" in passed
        has_ozp = "ozp" in passed
        needs = {
            "a46": any(role.needs_46a for role in roles),
            "b46": any(role.needs_46b for role in roles),
            "pp": any(role.needs_pp for role in roles),
            "siz": any(needs_siz(role, has_height, has_ozp) for role in roles),
        }
        people[code] = {
            "label": person_label(code),
            "titles": titles,
            "groups": uniq_keep(profession_group(t) for t in titles),
            "roles": roles,
            "credit": credit,
            "passed": passed,
            "has_height": has_height,
            "has_ozp": has_ozp,
            "needs": needs,
            "office": not needs["b46"],
            "must": any(role.must_external for role in roles),
            "records": len(group),
        }

    def triggering(code: int, key: str) -> str:
        person = people[code]
        picked = []
        for title, role in zip(person["titles"], person["roles"]):
            take = False
            if key == "a46":
                take = role.needs_46a
            elif key == "b46":
                take = role.needs_46b
            elif key == "pp":
                take = role.needs_pp
            elif key == "siz":
                take = needs_siz(role, person["has_height"], person["has_ozp"])
            if take:
                picked.append(profession_group(title))
        if not picked:
            picked = person["groups"]
        return " | ".join(uniq_keep(picked))

    personal = []
    for code in sorted(people, key=code_sort):
        person = people[code]
        for key in CORE_KEYS:
            if person["needs"][key] and key not in person["passed"]:
                personal.append(
                    {
                        "code": code,
                        "label": person["label"],
                        "title": triggering(code, key),
                        "key": key,
                        "program": PROG[key]["short"],
                    }
                )
    short_counts = {key: sum(1 for item in personal if item["key"] == key) for key in CORE_KEYS}
    short_people = len({item["code"] for item in personal})

    def is_excess(code: int, key: str) -> bool:
        person = people[code]
        if key == "a46":
            return not person["needs"]["a46"]
        if key == "b46":
            return (not person["needs"]["b46"]) and (not person["office"])
        if key == "pp":
            # Офисная первая помощь не избыток, как и офисная 46б.
            return (not person["needs"]["pp"]) and (not person["office"])
        if key == "siz":
            return not person["needs"]["siz"]
        return False

    excess_groups = defaultdict(list)
    for code, person in people.items():
        by_key = defaultdict(list)
        for row in person["credit"]:
            if is_excess(code, row.key):
                by_key[row.key].append(row)
        for key, subset in by_key.items():
            excess_groups[(code, key)] = events_by_date(subset)
    excess_detail = []
    for (code, key), group in sorted(excess_groups.items(), key=lambda kv: (KEY_ORDER[kv[0][1]], code_sort(kv[0][0]))):
        ext = sum(1 for row in group if row.place != "у работодателя")
        excess_detail.append(
            {
                "code": code,
                "label": people[code]["label"],
                "title": " | ".join(people[code]["groups"]),
                "key": key,
                "program": PROG[key]["short"],
                "n": len(group),
                "ext": ext,
                "inn": len(group) - ext,
            }
        )
    excess_by_prog = []
    for key in CORE_KEYS:
        items = [item for item in excess_detail if item["key"] == key]
        n = sum(item["n"] for item in items)
        ext = sum(item["ext"] for item in items)
        excess_by_prog.append(
            {
                "key": key,
                "program": PROG[key]["short"],
                "people": len({item["code"] for item in items}),
                "n": n,
                "ext": ext,
                "inn": n - ext,
            }
        )
    excess_people = len({item["code"] for item in excess_detail})
    excess_trainings = sum(item["n"] for item in excess_detail)

    repeat_detail = []
    repeat_extra_by_prog = defaultdict(lambda: [0, 0])
    overdue = []
    for code, person in people.items():
        by_key = defaultdict(list)
        for row in person["credit"]:
            by_key[row.key].append(row)
        for key, subset in by_key.items():
            dated = events_by_date(subset)
            years = PROG[key]["years"]
            if overdue_pair([row.date for row in dated], years):
                overdue.append(
                    {
                        "code": code,
                        "label": person["label"],
                        "title": " | ".join(uniq_keep(row.group for row in subset)),
                        "key": key,
                        "program": PROG[key]["short"],
                        "norm": "раз в 3 года" if years == 3 else "раз в год",
                        "last": max(row.date for row in dated),
                    }
                )
            kept, extra = quota_split(dated, years)
            if not extra:
                continue
            ext = sum(1 for row in extra if row.place != "у работодателя")
            repeat_detail.append(
                {
                    "code": code,
                    "label": person["label"],
                    "title": " | ".join(uniq_keep(row.group for row in subset)),
                    "key": key,
                    "program": PROG[key]["short"],
                    "norm": "раз в 3 года" if years == 3 else "раз в год",
                    "need": len(kept),
                    "actual": len(dated),
                    "extra": len(extra),
                    "ext": ext,
                    "inn": len(extra) - ext,
                }
            )
            repeat_extra_by_prog[key][0] += len(extra)
            repeat_extra_by_prog[key][1] += ext
    overdue.sort(key=lambda x: (x["last"], code_sort(x["code"]), KEY_ORDER[x["key"]]))
    repeat_detail.sort(key=lambda x: (-x["extra"], code_sort(x["code"]), KEY_ORDER[x["key"]]))
    overdue_people = len({x["code"] for x in overdue})
    repeat_people = len({x["code"] for x in repeat_detail})
    repeat_need = sum(x["need"] for x in repeat_detail)
    repeat_actual = sum(x["actual"] for x in repeat_detail)
    repeat_extra = sum(x["extra"] for x in repeat_detail)

    actual_by_prog = {}
    for key, _, short, _, _ in PROGRAMS:
        subset = events_by_date([r for r in rows if r.credit and r.key == key])
        if not subset and key not in CORE_KEYS:
            continue
        ext = sum(1 for r in subset if r.place != "у работодателя")
        actual_by_prog[key] = {
            "program": short,
            "n": len(subset),
            "ext": ext,
            "inn": len(subset) - ext,
            "kind": PROG[key]["kind"],
        }

    prot = defaultdict(lambda: {"rows": 0, "people": set()})
    prot_number_rows = defaultdict(int)
    for row in rows:
        if not row.on_staff:
            continue
        prot[(row.protocol, row.key)]["rows"] += 1
        prot[(row.protocol, row.key)]["people"].add(row.code)
        prot_number_rows[row.protocol] += 1
    protocols = []
    for (number, key), info in prot.items():
        people_n = len(info["people"])
        protocols.append(
            {
                "number": number,
                "program": PROG[key]["col"],
                "key": key,
                "rows": info["rows"],
                "people": people_n,
                "red": key in RED_PROTOCOL and people_n > 20,
            }
        )
    protocols.sort(key=lambda x: (-x["people"], -x["rows"], x["number"], x["program"]))
    max_rows = max(prot_number_rows.values()) if prot_number_rows else 0
    max_numbers = sorted(n for n, c in prot_number_rows.items() if c == max_rows)

    uc_rows = []
    green_people = set()
    red_people = set()
    green_trainings = 0
    red_trainings = 0
    for code in sorted(people, key=code_sort):
        person = people[code]
        dated = defaultdict(list)
        for row in person["credit"]:
            if row.key in UC_KEYS:
                dated[row.key].append(row)
        cells = {}
        for key in UC_KEYS:
            places = {row.place for row in events_by_date(dated[key])}
            if not places:
                cells[key] = None
            elif places == {"у работодателя"}:
                cells[key] = "внутр"
            elif places == {"внешний учебный центр"}:
                cells[key] = "внеш"
            else:
                cells[key] = "внутр+внеш"
        must = person["must"]
        for key in UC_KEYS:
            for row in events_by_date(dated[key]):
                external = row.place != "у работодателя"
                if must and not external:
                    red_trainings += 1
                    red_people.add(code)
                elif (not must) and external:
                    green_trainings += 1
                    green_people.add(code)
        uc_rows.append(
            {
                "code": code,
                "label": person["label"],
                "title": " | ".join(person["titles"]),
                "must": "да" if must else None,
                "cells": cells,
            }
        )

    summary = []
    for code in sorted(people, key=code_sort):
        person = people[code]
        counts = defaultdict(int)
        for row in person["credit"]:
            counts[row.key] += 1
        summary.append(
            {
                "code": code,
                "label": person["label"],
                "title": " | ".join(person["titles"]),
                "records": person["records"],
                "credit": len(person["credit"]),
                "counts": counts,
            }
        )

    prof = {}
    for row in rows:
        if not row.on_staff:
            continue
        bucket = prof.setdefault(
            row.group,
            {"titles": [], "people": set(), "trainings": 0, "passed": defaultdict(set), "need_roles": defaultdict(list)},
        )
        if row.title not in bucket["titles"]:
            bucket["titles"].append(row.title)
        bucket["people"].add(row.code)
        if row.credit:
            bucket["trainings"] += 1
    for code, person in people.items():
        groups = uniq_keep(person["groups"])
        for group in groups:
            bucket = prof[group]
            for key in person["passed"]:
                bucket["passed"][key].add(code)
            roles_here = [classify(title) for title in person["titles"] if profession_group(title) == group]
            bucket["need_roles"][code] = roles_here

    professions = []
    short_prof_rows = []
    for name, bucket in prof.items():
        passed = {key: len(bucket["passed"].get(key, ())) for key in PROG}
        need = {key: 0 for key in CORE_KEYS}
        covered = {key: 0 for key in CORE_KEYS}
        for code, roles_here in bucket["need_roles"].items():
            person = people[code]
            flags = {
                "a46": any(role.needs_46a for role in roles_here),
                "b46": any(role.needs_46b for role in roles_here),
                "pp": any(role.needs_pp for role in roles_here),
                "siz": any(needs_siz(role, person["has_height"], person["has_ozp"]) for role in roles_here),
            }
            for key in CORE_KEYS:
                if flags[key]:
                    need[key] += 1
                    if key in person["passed"]:
                        covered[key] += 1
        shortage = {}
        for key in CORE_KEYS:
            shortage[key] = None if need[key] == 0 else need[key] - covered[key]
        v_positive = [passed[key] for key in V46_KEYS if passed[key] > 0]
        mode = max(v_positive) if v_positive else 0
        gap = {}
        yellow = {}
        for key in V46_KEYS:
            count = passed[key]
            yellow[key] = bool(mode and 0 < count < mode)
            gap[key] = (mode - count) if yellow[key] else 0
        item = {
            "name": name,
            "titles": " | ".join(bucket["titles"]),
            "people": len(bucket["people"]),
            "trainings": bucket["trainings"],
            "passed": passed,
            "shortage": shortage,
            "gap": gap,
            "yellow": yellow,
            "mode": mode,
            "real_short": sum(v or 0 for v in shortage.values()),
        }
        professions.append(item)
        if item["real_short"] or any(gap.values()):
            short_prof_rows.append(item)
    professions.sort(key=lambda x: (-x["people"], x["name"]))
    short_prof_rows.sort(key=lambda x: (-x["real_short"], -sum(x["gap"].values()), x["name"]))

    credit_rows = [r for r in rows if r.credit]
    credit_dates = []
    for key in PROG:
        credit_dates.extend(events_by_date([r for r in credit_rows if r.key == key]))
    external_dates = sum(1 for r in credit_dates if r.place != "у работодателя")
    office_people = [code for code, person in people.items() if person["office"]]
    office_without_b = [code for code in office_people if "b46" not in people[code]["passed"]]
    n_no_code = NO_CODE["rows"]
    coded_rows = list(rows)
    n_failed = sum(1 for r in coded_rows if not is_success(r.result))
    n_annulled = sum(1 for r in coded_rows if r.annulled)
    n_annulled_all = n_annulled
    no_code_people = NO_CODE["people"]
    staff_phrase = (
        f"Расчёт без штатного расписания, строки без кода в итог входят: {n_no_code}"
    )
    intro = (
        f"Полный реестр обученных лиц Петроинжиниринг. Горизонт расчёта {HORIZON_TEXT}. "
        f"{staff_phrase}."
    )

    org_stats = defaultdict(lambda: {"rows": 0, "excess": 0})
    person_orgs = defaultdict(set)
    for row in coded_rows:
        org_stats[row.trainer]["rows"] += 1
        if is_excess(row.code, row.key):
            org_stats[row.trainer]["excess"] += 1
        if row.trainer:
            person_orgs[row.code].add(row.trainer)
    shortage_by_org = defaultdict(int)
    shortage_people_by_org = defaultdict(set)
    mixed_short = 0
    mixed_people = set()
    for item in personal:
        orgs = person_orgs.get(item["code"], set())
        if len(orgs) == 1:
            org = next(iter(orgs))
            shortage_by_org[org] += 1
            shortage_people_by_org[org].add(item["code"])
        else:
            mixed_short += 1
            mixed_people.add(item["code"])
    centers = []
    for name, info in org_stats.items():
        centers.append(
            {
                "name": name or "без названия",
                "rows": info["rows"],
                "excess": info["excess"],
                "shortage": shortage_by_org.get(name, 0),
                "short_people": len(shortage_people_by_org.get(name, ())),
            }
        )
    centers.sort(key=lambda x: (-x["excess"], -x["shortage"], -x["rows"], x["name"]))
    top_excess = max(centers, key=lambda x: (x["excess"], -x["rows"], x["name"])) if centers else None
    top_short = max(centers, key=lambda x: (x["shortage"], x["excess"], x["name"])) if centers else None

    return {
        "intro": intro,
        "horizon": HORIZON,
        "date_range": date_range,
        "entry_range": entry_range,
        "rows": rows,
        "n_rows": len(rows),
        "n_coded": len(coded_rows),
        "n_people": len(people),
        "n_annulled": n_annulled,
        "n_annulled_all": n_annulled_all,
        "excluded_phrase": staff_phrase,
        "staff_phrase": staff_phrase,
        "centers": centers,
        "center_mixed_shortage": mixed_short,
        "center_mixed_people": len(mixed_people),
        "center_top_excess": top_excess,
        "center_top_shortage": top_short,
        "n_credit_rows": len(credit_rows),
        "n_credit": len(credit_dates),
        "n_dup_dates": len(credit_rows) - len(credit_dates),
        "n_external": external_dates,
        "n_internal": len(credit_dates) - external_dates,
        "n_titles": len({r.title for r in rows if r.on_staff}),
        "n_no_code": n_no_code,
        "n_failed": n_failed,
        "no_code_people": no_code_people,
        "no_code_overlap": 0,
        "redacted_rows": REDACTED["rows"],
        "max_protocol_rows": max_rows,
        "max_protocol_numbers": max_numbers,
        "personal": personal,
        "short_counts": short_counts,
        "short_people": short_people,
        "short_total": len(personal),
        "excess_detail": excess_detail,
        "excess_by_prog": excess_by_prog,
        "excess_people": excess_people,
        "excess_trainings": excess_trainings,
        "overdue": overdue,
        "overdue_people": overdue_people,
        "repeat_detail": repeat_detail,
        "repeat_people": repeat_people,
        "repeat_need": repeat_need,
        "repeat_actual": repeat_actual,
        "repeat_extra": repeat_extra,
        "repeat_extra_by_prog": repeat_extra_by_prog,
        "actual_by_prog": actual_by_prog,
        "protocols": protocols,
        "uc_rows": uc_rows,
        "green_people": len(green_people),
        "red_people": len(red_people),
        "green_trainings": green_trainings,
        "red_trainings": red_trainings,
        "summary": summary,
        "professions": professions,
        "short_prof_rows": short_prof_rows,
        "office_people": len(office_people),
        "office_without_b": len(office_without_b),
        "date_fixes": list(DATE_FIXES),
        "need_people": {key: sum(1 for person in people.values() if person["needs"][key]) for key in CORE_KEYS},
        "passed_needed": {
            key: sum(1 for person in people.values() if person["needs"][key] and key in person["passed"])
            for key in CORE_KEYS
        },
    }


def put(cell, value, font=None, fill=None, fmt=None, align=None, border=None):
    cell.value = value
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    if align is not None:
        cell.alignment = align
    if border is not None:
        cell.border = border


def write_header(ws, row, headers):
    for col, text in enumerate(headers, 1):
        put(ws.cell(row, col), text, F_HEADER, FILL_NAVY, align=WRAP_C, border=HEADER_BORDER)
    ws.row_dimensions[row].height = 32


def add_table(ws, name, ref):
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=False,
        showColumnStripes=False,
    )
    ws.add_table(table)


def page_setup(ws):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.zoomScale = 110
    ws.oddHeader.left.text = ""
    ws.oddFooter.left.text = ""
    ws.page_setup.fitToHeight = 0
    ws.sheet_view.view = "pageBreakPreview"
    ws.sheet_view.view = "normal"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def widths(ws, spec):
    for col, width in spec.items():
        ws.column_dimensions[col if isinstance(col, str) else get_column_letter(col)].width = width


def paint_row_height(ws, row, height):
    ws.row_dimensions[row].height = height


def as_excel_number(value):
    if isinstance(value, int):
        return value
    text = str(value).strip()
    if text.isdigit():
        return int(text)
    return value


def build_how(wb, model):
    ws = wb.active
    ws.title = "Как читать"
    page_setup(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    widths(ws, {"A": 42, "B": 118})
    put(ws.cell(1, 1), "Как читать отчёт", F_TITLE, align=LEFT)
    ws.merge_cells("A1:B1")
    paint_row_height(ws, 1, 30)
    put(ws.cell(2, 1), model["intro"], F_INTRO, align=WRAP)
    ws.merge_cells("A2:B2")
    paint_row_height(ws, 2, 48)
    put(ws.cell(4, 1), "Как читать", F_SECTION)
    put(ws.cell(5, 1), "Начните с вкладки «Итог», затем откройте лист, который отвечает на вопрос.", F_TEXT, align=WRAP)
    ws.merge_cells("A5:B5")
    put(ws.cell(6, 1), "Фильтры на таблицах включены. Итоги и примечания стоят вне фильтра.", F_TEXT, align=WRAP)
    ws.merge_cells("A6:B6")
    put(ws.cell(8, 1), "Цвета", F_SECTION)
    legend = [
        (9, "Бледно-зелёный", "Ненулевое число людей, которые прошли программу, и недостатка нет.", FILL_PALE, F_TEXT),
        (10, "Красный", "Недостаток. Либо внешнее обучение обязательно, а его прошли у работодателя. Либо в протоколе по СИЗ, первой помощи, высоте или ОЗП больше 20 человек.", FILL_RED, F_RED),
        (11, "Жёлтый", "Разрыв по 46в: программу в профессии уже проходили, но людей меньше, чем по самой частой программе 46в этой профессии.", FILL_YELLOW, F_YELLOW),
        (12, "Голубой", "Исходные данные модели на листе «Экономика», их можно изменять.", FILL_BLUE, F_BLUE),
    ]
    for row, name, text, fill, font in legend:
        put(ws.cell(row, 1), name, font, fill, align=WRAP, border=THIN)
        put(ws.cell(row, 2), text, F_TEXT, align=WRAP, border=THIN)
        paint_row_height(ws, row, 36)
    put(ws.cell(14, 1), "Структура вкладок", F_SECTION)
    write_header(ws, 15, ["Вкладка", "Что на ней смотреть"])
    body = [
        ("Итог", "Люди, строки, даты, недостаток 46а, 46б, первой помощи и СИЗ, избыток, просрочка, лишние повторы, протокол с максимумом строк, пункт 44."),
        ("Исходные данные", "Выгрузка, одна строка на запись. Место обучения без названий организации и учебных центров. ФИО повторяет код. Строки без кода входят в итог."),
        ("Сводная", "Один работник с кодом и сколько действующих записей по каждой программе."),
        ("Профессии", "Сколько человек прошли программу и недостаток там, где она положена. Жёлтый — разрыв 46в к самой частой программе профессии."),
        ("Недостаток и избыток обучения", "Недостаток по профессиям, избыток по программам и по работникам, внизу персональный список недостающих программ."),
        ("Повторное обучение и просрочка", "Просроченные сроки и лишние повторы. Повтор за 3 месяца до годовщины входит в норму."),
        ("Распределение внешний внутр УЦ", "Пункт 44 для 46а, 46б и 46в. Красный — нужно было вовне, а прошли у работодателя. Зелёный — могли у работодателя, а прошли вовне."),
        ("Протоколы", "Номер, программа, строки и люди. Все строки реестра, включая аннулированные и строки без кода. Красным — СИЗ, первая помощь, высота и ОЗП, если человек больше 20."),
        ("Экономика", "Затраты и потерянное время. Голубые ячейки можно менять."),
    ]
    for i, (name, text) in enumerate(body):
        put(ws.cell(16 + i, 1), name, F_BOLD, align=WRAP, border=THIN)
        put(ws.cell(16 + i, 2), text, F_TEXT, align=WRAP, border=THIN)
        paint_row_height(ws, 16 + i, 32)
    last = 15 + len(body)
    ws.auto_filter.ref = f"A15:B{last}"
    ws.freeze_panes = "A16"
    ws.print_title_rows = "1:2"
    ws.page_setup.fitToHeight = 1


def build_summary_sheet(wb, model):
    ws = wb.create_sheet("Итог")
    page_setup(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "C65911"
    widths(ws, {"A": 78, "B": 42, "C": 24})
    put(ws.cell(1, 1), "Анализ реестра обученных лиц Петроинжиниринг", F_TITLE)
    ws.merge_cells("A1:C1")
    paint_row_height(ws, 1, 30)
    put(ws.cell(2, 1), model["intro"], F_INTRO, align=WRAP)
    ws.merge_cells("A2:C2")
    paint_row_height(ws, 2, 48)

    put(ws.cell(4, 1), "Общие сведения", F_SECTION)
    write_header(ws, 5, ["Показатель", "Значение"])
    numbers = ", ".join(model["max_protocol_numbers"])
    general = [
        ("Горизонт расчёта", HORIZON_TEXT),
        ("Диапазон дат проверки знаний", model["date_range"]),
        ("Диапазон дат внесения в реестр", model["entry_range"]),
        ("Строк в реестре", model["n_rows"]),
        ("Строк без кода, в итог входят", model["n_no_code"]),
        ("Людей без кода, в итог входят", model["no_code_people"]),
        ("Людей в реестре", model["n_people"]),
        ("Расчёт", "без штатного расписания"),
        ("Формулировок должностей у действующих", model["n_titles"]),
        ("Аннулировано строк, в зачёт не входят", model["n_annulled"]),
        ("Строк «Неуспешно», в зачёт не входят", model["n_failed"]),
        ("Действующих записей", model["n_credit_rows"]),
        ("Действующих обучений, одна дата — одно", model["n_credit"]),
        ("Повторных строк той же даты", model["n_dup_dates"]),
        ("Обучений во внешнем учебном центре", model["n_external"]),
        ("Обучений у работодателя", model["n_internal"]),
        ("Максимальное количество строк реестра на один номер протокола", model["max_protocol_rows"]),
        ("Номер протокола с этим максимумом", numbers),
        ("Работников, которым 46б не требуется", model["office_people"]),
        ("Из них без 46б, в недостаток не включены", model["office_without_b"]),
    ]
    for i, (name, value) in enumerate(general):
        row = 6 + i
        put(ws.cell(row, 1), name, F_TEXT, align=LEFT, border=THIN)
        num_fmt = "#,##0" if isinstance(value, int) else None
        align = LEFT if isinstance(value, str) else CENTER
        put(ws.cell(row, 2), value, F_TEXT, fmt=num_fmt, align=align, border=THIN)
        long_value = isinstance(value, str) and len(value) > 40
        if name.startswith("Номер протокола") or name.startswith("Сверка") or len(name) > 70 or long_value:
            ws.cell(row, 1).alignment = WRAP
            ws.cell(row, 2).alignment = WRAP
            paint_row_height(ws, row, 48 if long_value else 36)
    add_table(ws, "PetroGeneral", f"A5:B{5 + len(general)}")

    row = 7 + len(general)
    put(ws.cell(row, 1), "Недостаток обучения", F_SECTION)
    header = row + 1
    write_header(ws, header, ["Программа", "Недостаток", "Работников"])
    for i, key in enumerate(CORE_KEYS):
        r = header + 1 + i
        value = model["short_counts"][key]
        fill = FILL_RED if value else None
        font = F_RED if value else F_TEXT
        put(ws.cell(r, 1), PROG[key]["short"], font, fill, align=LEFT, border=THIN)
        put(ws.cell(r, 2), value, font, fill, fmt="#,##0", align=CENTER, border=THIN)
        put(ws.cell(r, 3), value, font, fill, fmt="#,##0", align=CENTER, border=THIN)
    last = header + len(CORE_KEYS)
    add_table(ws, "PetroShort", f"A{header}:C{last}")
    put(ws.cell(last + 1, 1), "Итого человеко-программ", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 1, 2), model["short_total"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(last + 2, 1), "Уникальных работников с недостатком", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 2, 2), model["short_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = last + 4
    put(ws.cell(row, 1), "Избыток назначения", F_SECTION)
    header = row + 1
    write_header(ws, header, ["Программа", "Работников", "Обучений"])
    for i, item in enumerate(model["excess_by_prog"]):
        r = header + 1 + i
        put(ws.cell(r, 1), item["program"], F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(r, 2), item["people"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
        put(ws.cell(r, 3), item["n"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
    last = header + len(model["excess_by_prog"])
    add_table(ws, "PetroExcess", f"A{header}:C{last}")
    put(ws.cell(last + 1, 1), "Итого обучений", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 1, 3), model["excess_trainings"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(last + 2, 1), "Уникальных работников с избытком", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 2, 2), model["excess_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = last + 4
    put(ws.cell(row, 1), "Просрочка", F_SECTION)
    header = row + 1
    write_header(ws, header, ["Показатель", "Значение"])
    over_lines = [
        ("Случаев, одна на пару человек и программа", len(model["overdue"])),
        ("Уникальных работников", model["overdue_people"]),
    ]
    for i, (name, value) in enumerate(over_lines):
        r = header + 1 + i
        put(ws.cell(r, 1), name, F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(r, 2), value, F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
    add_table(ws, "PetroOver", f"A{header}:B{header + len(over_lines)}")

    row = header + len(over_lines) + 2
    put(ws.cell(row, 1), "Лишние повторы", F_SECTION)
    header = row + 1
    write_header(ws, header, ["Показатель", "Значение"])
    repeat_lines = [
        ("Пар «человек + программа» с лишним повтором", len(model["repeat_detail"])),
        ("Уникальных работников", model["repeat_people"]),
        ("Нужно обучений", model["repeat_need"]),
        ("Фактически обучений", model["repeat_actual"]),
        ("Лишних обучений", model["repeat_extra"]),
    ]
    for i, (name, value) in enumerate(repeat_lines):
        r = header + 1 + i
        put(ws.cell(r, 1), name, F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(r, 2), value, F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
    add_table(ws, "PetroRepeat", f"A{header}:B{header + len(repeat_lines)}")

    row = header + len(repeat_lines) + 2
    put(ws.cell(row, 1), "Пункт 44, внешний и внутренний учебный центр", F_SECTION)
    header = row + 1
    write_header(ws, header, ["Показатель", "Значение"])
    p44 = [
        ("Красных строк", model["red_people"]),
        ("Красных обучений у работодателя", model["red_trainings"]),
        ("Зелёных строк, могли учиться у работодателя", model["green_people"]),
        ("Зелёных обучений во внешнем центре", model["green_trainings"]),
    ]
    for i, (name, value) in enumerate(p44):
        r = header + 1 + i
        fill = FILL_RED if i < 2 and value else (FILL_GREEN if i >= 2 and value else None)
        font = F_RED if i < 2 and value else (F_GREEN if i >= 2 and value else F_TEXT)
        put(ws.cell(r, 1), name, font, fill, align=LEFT, border=THIN)
        put(ws.cell(r, 2), value, font, fill, fmt="#,##0", align=CENTER, border=THIN)
    add_table(ws, "PetroP44", f"A{header}:B{header + len(p44)}")
    foot = header + len(p44) + 2
    put(ws.cell(foot, 1), model["staff_phrase"] + ".", F_NOTE, align=WRAP)
    ws.merge_cells(start_row=foot, start_column=1, end_row=foot, end_column=3)
    paint_row_height(ws, foot, 32)
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:2"
    ws.page_setup.fitToHeight = 1


def build_source(wb, model):
    ws = wb.create_sheet("Исходные данные")
    page_setup(ws)
    ws.sheet_properties.tabColor = "5B9BD5"
    headers = [
        "Номер в реестре",
        "Id пакета",
        "Работник",
        "ФИО",
        "Должность",
        "Программа обучения",
        "Дата проверки знаний",
        "Результат",
        "Аннулировано",
        "Дата аннулирования",
        "Место обучения",
        "Номер протокола",
    ]
    write_header(ws, 1, headers)
    for i, row in enumerate(model["rows"]):
        excel_row = 2 + i
        values = [
            as_excel_number(row.reg),
            as_excel_number(row.pack) if row.pack not in (None, "") else None,
            row.label,
            row.label,
            row.title,
            row.program,
            row.date,
            row.result,
            "да" if row.annulled else "нет",
            row.annul_date,
            row.place,
            row.protocol,
        ]
        for col, value in enumerate(values, 1):
            fmt = "DD.MM.YYYY" if col in (7, 10) and value else None
            put(ws.cell(excel_row, col), value, F_TEXT, fmt=fmt, align=LEFT, border=THIN)
    last = 1 + len(model["rows"])
    ws.auto_filter.ref = f"A1:L{last}"
    ws.freeze_panes = "A2"
    below = last + 2
    put(ws.cell(below, 1), "Строк в таблице", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below, 2), model["n_rows"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(below + 1, 1), "Аннулировано в таблице", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below + 1, 2), model["n_annulled_all"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(below + 2, 1), "Аннулировано, в зачёт не входят", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below + 2, 2), model["n_annulled"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(below + 3, 1), "Без кода, в итог входят", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below + 3, 2), model["n_no_code"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    counted = (
        "Люди посчитаны по столбцу «ФИО КОД»: число записано как «Работник N», столбец ФИО повторяет этот код. "
        "Фамилий в выгрузке нет. Пустой код, пробел, «нет данных» и #N/A получили бы отдельный код «Без кода N» "
        "на каждую строку, потому что другого идентификатора человека нет: внешний id пуст, номер реестра относится к строке. "
        f"Таких строк {model['n_no_code']}, людей без кода {model['no_code_people']}. Они входят в итог. "
        "Расчёт без штатного расписания."
    )
    if model["redacted_rows"]:
        counted += (
            " В 4 строках должности вместо номера, похожего на личный идентификатор, стоит «Должность не указана»."
            if model["redacted_rows"] == 4
            else f" В {model['redacted_rows']} строках должности вместо номера, похожего на личный идентификатор, стоит «Должность не указана»."
        )
    put(ws.cell(below + 4, 1), counted, F_NOTE, align=WRAP)
    ws.merge_cells(start_row=below + 4, start_column=1, end_row=below + 4, end_column=6)
    paint_row_height(ws, below + 4, 72)
    if model["date_fixes"]:
        put(
            ws.cell(below + 5, 1),
            "Мусорный год даты заменён по дате внесения и номеру протокола: " + "; ".join(model["date_fixes"][:12])
            + ("…" if len(model["date_fixes"]) > 12 else ""),
            F_NOTE,
            align=WRAP,
        )
        ws.merge_cells(start_row=below + 5, start_column=1, end_row=below + 5, end_column=6)
        paint_row_height(ws, below + 5, 48)
    else:
        put(
            ws.cell(below + 5, 1),
            "Мусорных годов в датах проверки знаний, внесения и аннулирования нет.",
            F_NOTE,
            align=WRAP,
        )
        ws.merge_cells(start_row=below + 5, start_column=1, end_row=below + 5, end_column=6)
    widths(ws, {"A": 18, "B": 14, "C": 16, "D": 16, "E": 62, "F": 64, "G": 22, "H": 14, "I": 16, "J": 22, "K": 28, "L": 22})


def build_matrix(wb, model):
    ws = wb.create_sheet("Сводная")
    page_setup(ws)
    ws.sheet_properties.tabColor = "548235"
    last_col = 5 + len(PROGRAMS)
    put(
        ws.cell(1, 1),
        "Все люди реестра, строки без кода входят. Один работник — одна строка. Число — сколько действующих записей. Аннулированные в зачёт не входят. Бледно-зелёным отмечено ненулевое число.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(last_col, 8))
    paint_row_height(ws, 1, 32)
    headers = ["Работник", "ФИО", "Должность", "Записей в реестре", "Действующих записей"] + [meta[1] for meta in PROGRAMS]
    write_header(ws, 2, headers)
    for i, person in enumerate(model["summary"]):
        row = 3 + i
        values = [person["label"], person["label"], person["title"], person["records"], person["credit"]]
        for col, value in enumerate(values, 1):
            fmt = "#,##0" if col in (4, 5) else None
            put(ws.cell(row, col), value, F_TEXT, fmt=fmt, align=LEFT if col <= 3 else CENTER, border=THIN)
        for j, (key, _, _, _, _) in enumerate(PROGRAMS):
            count = person["counts"].get(key) or None
            put(ws.cell(row, 6 + j), count, F_TEXT, FILL_PALE if count else None, fmt="#,##0" if count else None, align=CENTER, border=THIN)
    last = 2 + len(model["summary"])
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"
    ws.freeze_panes = "D3"
    below = last + 2
    put(ws.cell(below, 1), "Работников", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below, 2), model["n_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    widths(ws, {"A": 16, "B": 16, "C": 55, "D": 18, "E": 22})
    for j in range(len(PROGRAMS)):
        ws.column_dimensions[get_column_letter(6 + j)].width = 16


def build_professions(wb, model):
    ws = wb.create_sheet("Профессии")
    page_setup(ws)
    ws.sheet_properties.tabColor = "70AD47"
    headers = ["Профессия", "Исходные формулировки", "Работников", "Обучений"]
    for key in CORE_KEYS:
        headers.extend([PROG[key]["col"], f"Недостаток, {PROG[key]['short']}"])
    headers.extend(PROG[key]["col"] for key in V46_KEYS)
    last_col = len(headers)
    put(
        ws.cell(1, 1),
        "В столбце программы — сколько человек её прошли, включая тех, кому она была не нужна. "
        "Рядом недостаток: кому программа нужна, минус тех, кому она была нужна и кто её прошёл. "
        "Если недостаток больше нуля, красным отмечены обе ячейки. Если программа не нужна никому, ячейка недостатка пустая. "
        "Бледно-зелёным отмечено ненулевое число прошедших, когда недостатка нет. "
        "Жёлтым отмечено число прошедших программу 46в, если оно больше нуля и меньше самой частой программы 46в в этой профессии. "
        "Строки без кода входят в лист. Человек с двумя должностями учтён в каждой.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(last_col, 8))
    paint_row_height(ws, 1, 72)
    write_header(ws, 2, headers)
    for i, item in enumerate(model["professions"]):
        row = 3 + i
        base = [item["name"], item["titles"], item["people"], item["trainings"]]
        for col, value in enumerate(base, 1):
            fmt = "#,##0" if col in (3, 4) else None
            put(ws.cell(row, col), value, F_TEXT, fmt=fmt, align=LEFT if col <= 2 else CENTER, border=THIN)
        col = 5
        for key in CORE_KEYS:
            passed = item["passed"].get(key) or 0
            shortage = item["shortage"][key]
            if shortage:
                put(ws.cell(row, col), passed, F_RED, FILL_RED, fmt="#,##0", align=CENTER, border=THIN)
                put(ws.cell(row, col + 1), shortage, F_RED, FILL_RED, fmt="#,##0", align=CENTER, border=THIN)
            elif shortage == 0:
                if passed:
                    put(ws.cell(row, col), passed, F_TEXT, FILL_PALE, fmt="#,##0", align=CENTER, border=THIN)
                else:
                    put(ws.cell(row, col), None, F_TEXT, align=CENTER, border=THIN)
                put(ws.cell(row, col + 1), 0, F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
            else:
                if passed:
                    put(ws.cell(row, col), passed, F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
                else:
                    put(ws.cell(row, col), None, F_TEXT, align=CENTER, border=THIN)
                put(ws.cell(row, col + 1), None, F_TEXT, align=CENTER, border=THIN)
            col += 2
        for key in V46_KEYS:
            passed = item["passed"].get(key) or 0
            if item["yellow"].get(key):
                put(ws.cell(row, col), passed, F_YELLOW, FILL_YELLOW, fmt="#,##0", align=CENTER, border=THIN)
            elif passed:
                put(ws.cell(row, col), passed, F_TEXT, FILL_PALE, fmt="#,##0", align=CENTER, border=THIN)
            else:
                put(ws.cell(row, col), None, F_TEXT, align=CENTER, border=THIN)
            col += 1
    last = 2 + len(model["professions"])
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"
    ws.freeze_panes = "C3"
    below = last + 2
    put(ws.cell(below, 1), "Профессий в таблице", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below, 3), len(model["professions"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(
        ws.cell(below + 1, 1),
        "Сумма столбца «Работников» больше числа людей, если у человека две должности. Недостаток на «Итоге» считается по персональному списку, без такого повтора.",
        F_NOTE,
    )
    ws.merge_cells(start_row=below + 1, start_column=1, end_row=below + 1, end_column=6)
    widths(ws, {"A": 62, "B": 70, "C": 14, "D": 14})
    for col in range(5, last_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 16


def build_excess(wb, model):
    ws = wb.create_sheet("Недостаток и избыток обучения")
    page_setup(ws)
    ws.sheet_properties.tabColor = "C65911"
    headers = ["Профессия", "Работников"] + [PROG[key]["short"] for key in CORE_KEYS] + [PROG[key]["short"] for key in V46_KEYS] + ["Итого"]
    write_header(ws, 1, headers)
    if not model["short_prof_rows"]:
        for col in range(1, len(headers) + 1):
            put(ws.cell(2, col), "нет" if col == 1 else None, F_TEXT, border=THIN)
        prof_last = 2
    else:
        for i, item in enumerate(model["short_prof_rows"]):
            row = 2 + i
            put(ws.cell(row, 1), item["name"], F_TEXT, align=LEFT, border=THIN)
            put(ws.cell(row, 2), item["people"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
            col = 3
            for key in CORE_KEYS:
                value = item["shortage"][key]
                if value:
                    put(ws.cell(row, col), value, F_RED, FILL_RED, fmt="#,##0", align=CENTER, border=THIN)
                else:
                    put(ws.cell(row, col), None, F_TEXT, align=CENTER, border=THIN)
                col += 1
            for key in V46_KEYS:
                gap = item["gap"].get(key) or 0
                if gap:
                    put(ws.cell(row, col), gap, F_YELLOW, FILL_YELLOW, fmt="#,##0", align=CENTER, border=THIN)
                else:
                    put(ws.cell(row, col), None, F_TEXT, align=CENTER, border=THIN)
                col += 1
            real = item["real_short"]
            put(ws.cell(row, col), real or None, F_BOLD if real else F_TEXT, fmt="#,##0" if real else None, align=CENTER, border=THIN)
        prof_last = 1 + len(model["short_prof_rows"])
    add_table(ws, "PetroProfShort", f"A1:{get_column_letter(len(headers))}{prof_last}")
    foot = prof_last + 2
    put(ws.cell(foot, 1), "Персональный список, человеко-программ. Жёлтые числа 46в в этот итог не входят.", F_NOTE, align=WRAP)
    ws.merge_cells(start_row=foot, start_column=1, end_row=foot, end_column=6)
    put(ws.cell(foot + 1, 1), "Итого персонального списка", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot + 1, 2), model["short_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    for i, key in enumerate(CORE_KEYS):
        put(ws.cell(foot + 1, 3 + i), model["short_counts"][key], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    total_col = 3 + len(CORE_KEYS) + len(V46_KEYS)
    put(ws.cell(foot + 1, total_col), model["short_total"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = foot + 3
    put(ws.cell(row, 1), "Свод избытка по программам", F_SECTION)
    header = row + 1
    write_header(ws, header, ["Программа", "Работников", "Обучений", "Во внешнем центре", "У работодателя"])
    for i, item in enumerate(model["excess_by_prog"]):
        r = header + 1 + i
        vals = [item["program"], item["people"], item["n"], item["ext"], item["inn"]]
        for col, value in enumerate(vals, 1):
            put(ws.cell(r, col), value, F_TEXT, fmt=None if col == 1 else "#,##0", align=LEFT if col == 1 else CENTER, border=THIN)
    last = header + len(model["excess_by_prog"])
    add_table(ws, "PetroIzbytokSvod", f"A{header}:E{last}")
    put(ws.cell(last + 1, 1), "Итого", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 1, 2), model["excess_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(last + 1, 3), model["excess_trainings"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = last + 3
    put(ws.cell(row, 1), "Строки избытка", F_SECTION)
    head = row + 1
    write_header(ws, head, ["Код работника", "ФИО", "Профессия", "Программа", "Обучений", "Во внешнем центре", "У работодателя"])
    if not model["excess_detail"]:
        for col in range(1, 8):
            put(ws.cell(head + 1, col), "нет" if col == 1 else None, F_TEXT, border=THIN)
        detail_last = head + 1
    else:
        for i, item in enumerate(model["excess_detail"]):
            r = head + 1 + i
            vals = [item["label"], item["label"], item["title"], item["program"], item["n"], item["ext"], item["inn"]]
            for col, value in enumerate(vals, 1):
                put(ws.cell(r, col), value, F_TEXT, fmt="#,##0" if col >= 5 else None, align=LEFT if col <= 4 else CENTER, border=THIN)
        detail_last = head + len(model["excess_detail"])
    add_table(ws, "PetroIzbytokStroki", f"A{head}:G{detail_last}")
    put(ws.cell(detail_last + 2, 1), "Строк избытка", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(detail_last + 2, 2), len(model["excess_detail"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = detail_last + 4
    put(ws.cell(row, 1), "Недостаток по работникам: код, ФИО и программа, которой не хватает", F_SECTION)
    head = row + 1
    write_header(ws, head, ["Код работника", "ФИО", "Профессия", "Программа"])
    if not model["personal"]:
        for col in range(1, 5):
            put(ws.cell(head + 1, col), "нет" if col == 1 else None, F_TEXT, border=THIN)
        personal_last = head + 1
    else:
        for i, item in enumerate(model["personal"]):
            r = head + 1 + i
            vals = [item["label"], item["label"], item["title"], item["program"]]
            for col, value in enumerate(vals, 1):
                put(ws.cell(r, col), value, F_TEXT, FILL_RED, align=LEFT, border=THIN)
        personal_last = head + len(model["personal"])
    add_table(ws, "PetroPersonal", f"A{head}:D{personal_last}")
    put(ws.cell(personal_last + 2, 1), "Строк персонального списка", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(personal_last + 2, 2), len(model["personal"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(personal_last + 3, 1), "Уникальных работников", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(personal_last + 3, 2), model["short_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    widths(ws, {"A": 55, "B": 18, "C": 46, "D": 28, "E": 16, "F": 22, "G": 20})
    for col in range(8, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 16
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"


def build_repeats(wb, model):
    ws = wb.create_sheet("Повторное обучение и просрочка")
    page_setup(ws)
    ws.sheet_properties.tabColor = "ED7D31"
    widths(ws, {"A": 18, "B": 18, "C": 55, "D": 28, "E": 16, "F": 18, "G": 14, "H": 12})
    put(
        ws.cell(1, 1),
        f"Срок считается от дат проверки знаний до {HORIZON_TEXT}. 46а, 46б, первая помощь, СИЗ, высота и ОЗП — раз в 3 года, остальные 46в — раз в год. "
        "Повтор в пределах 3 месяцев до годовщины входит в норму. Просрочка — интервал между датами или хвост после последней даты строго длиннее периода. "
        "На пару «человек + программа» одна просрочка. Одна дата проверки знаний — одно обучение.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells("A1:H1")
    paint_row_height(ws, 1, 48)
    put(ws.cell(3, 1), "Просроченное обучение", F_SECTION)
    write_header(ws, 4, ["Код работника", "ФИО", "Профессия", "Программа", "Норма", "Последняя дата"])
    if not model["overdue"]:
        for col in range(1, 7):
            put(ws.cell(5, col), "нет" if col == 1 else None, F_TEXT, border=THIN)
        last = 5
    else:
        for i, item in enumerate(model["overdue"]):
            row = 5 + i
            vals = [item["label"], item["label"], item["title"], item["program"], item["norm"], item["last"]]
            for col, value in enumerate(vals, 1):
                fmt = "DD.MM.YYYY" if col == 6 else None
                put(ws.cell(row, col), value, F_TEXT, fmt=fmt, align=LEFT if col < 6 else CENTER, border=THIN)
        last = 4 + len(model["overdue"])
    add_table(ws, "PetroOverdueRows", f"A4:F{last}")
    put(ws.cell(last + 2, 1), "Итого случаев", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 2, 2), len(model["overdue"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(last + 3, 1), "Уникальных работников", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(last + 3, 2), model["overdue_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = last + 5
    put(ws.cell(row, 1), "Лишние повторы", F_SECTION)
    head = row + 1
    write_header(ws, head, ["Код работника", "ФИО", "Профессия", "Программа", "Норма", "Нужно", "Фактически", "Лишних"])
    if not model["repeat_detail"]:
        for col in range(1, 9):
            put(ws.cell(head + 1, col), "нет" if col == 1 else None, F_TEXT, border=THIN)
        detail_last = head + 1
    else:
        for i, item in enumerate(model["repeat_detail"]):
            r = head + 1 + i
            vals = [item["label"], item["label"], item["title"], item["program"], item["norm"], item["need"], item["actual"], item["extra"]]
            for col, value in enumerate(vals, 1):
                put(ws.cell(r, col), value, F_TEXT, fmt="#,##0" if col >= 6 else None, align=LEFT if col <= 5 else CENTER, border=THIN)
        detail_last = head + len(model["repeat_detail"])
    add_table(ws, "PetroRepeatRows", f"A{head}:H{detail_last}")
    foot = detail_last + 2
    put(ws.cell(foot, 1), "Итого по парам с лишним повтором", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 6), model["repeat_need"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot, 7), model["repeat_actual"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot, 8), model["repeat_extra"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    for col in range(2, 6):
        put(ws.cell(foot, col), None, F_BOLD, FILL_TOTAL, border=THIN)
    ws.freeze_panes = "A5"
    ws.print_title_rows = "1:1"


def build_uc(wb, model):
    ws = wb.create_sheet("Распределение внешний внутр УЦ")
    page_setup(ws)
    ws.sheet_properties.tabColor = "2F5496"
    keys = UC_KEYS
    last_col = 4 + len(keys)
    put(
        ws.cell(1, 1),
        "Красный: руководителю, заместителю, мастеру или специалисту по охране труда программа 46а, 46б или 46в должна быть внешней, а пройдена у работодателя. "
        "Зелёный: могли учиться у работодателя, а прошли во внешнем центре. Первая помощь и СИЗ по пункту 44 не оцениваются. Аннулированные в зачёт не входят.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(last_col, 10))
    paint_row_height(ws, 1, 48)
    headers = ["Работник", "ФИО", "Должность", "Нужен внешний центр"] + [PROG[k]["short"] for k in keys]
    write_header(ws, 2, headers)
    for i, person in enumerate(model["uc_rows"]):
        row = 3 + i
        base = [person["label"], person["label"], person["title"], person["must"]]
        for col, value in enumerate(base, 1):
            put(ws.cell(row, col), value, F_BOLD if col == 4 and value else F_TEXT, align=CENTER if col == 4 else LEFT, border=THIN)
        must = person["must"] == "да"
        for j, key in enumerate(keys):
            value = person["cells"][key]
            fill = None
            font = F_TEXT
            if value and must and "внутр" in value:
                fill = FILL_RED
                font = F_RED
            elif value and (not must) and "внеш" in value:
                fill = FILL_GREEN
                font = F_GREEN
            put(ws.cell(row, 5 + j), value, font, fill, align=CENTER, border=THIN)
    last = 2 + len(model["uc_rows"])
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"
    ws.freeze_panes = "E3"
    foot = last + 2
    put(ws.cell(foot, 1), "Красных строк", F_BOLD, FILL_RED if model["red_people"] else FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 2), model["red_people"], F_BOLD, FILL_RED if model["red_people"] else FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot + 1, 1), "Зелёных строк", F_BOLD, FILL_GREEN if model["green_people"] else FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot + 1, 2), model["green_people"], F_BOLD, FILL_GREEN if model["green_people"] else FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    widths(ws, {"A": 16, "B": 16, "C": 55, "D": 24})
    for j in range(len(keys)):
        ws.column_dimensions[get_column_letter(5 + j)].width = 14


def build_protocols(wb, model):
    ws = wb.create_sheet("Протоколы")
    page_setup(ws)
    ws.sheet_properties.tabColor = "C00000"
    widths(ws, {"A": 28, "B": 62, "C": 20, "D": 22})
    put(
        ws.cell(1, 1),
        "Одна строка — пара «протокол × программа». Считаются все строки реестра, включая аннулированные и строки без кода. "
        "Красным выделена вся строка по СИЗ, первой помощи, высоте или ОЗП, если человек больше 20.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells("A1:D1")
    paint_row_height(ws, 1, 48)
    write_header(ws, 2, ["Номер протокола", "Наименование программы", "Количество всего", "Количество человек"])
    for i, item in enumerate(model["protocols"]):
        row = 3 + i
        fill = FILL_RED if item["red"] else None
        font = F_RED if item["red"] else F_TEXT
        vals = [item["number"], item["program"], item["rows"], item["people"]]
        for col, value in enumerate(vals, 1):
            put(ws.cell(row, col), value, font, fill, fmt="#,##0" if col >= 3 else None, align=LEFT if col <= 2 else CENTER, border=THIN)
    last = 2 + max(len(model["protocols"]), 1)
    ws.auto_filter.ref = f"A2:D{last}"
    ws.freeze_panes = "A3"
    foot = last + 2
    put(ws.cell(foot, 1), "Пар «протокол × программа»", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 2), len(model["protocols"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot + 1, 1), "Красных строк", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot + 1, 2), sum(1 for x in model["protocols"] if x["red"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot + 2, 1), "Максимум строк реестра на один номер протокола", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot + 2, 2), model["max_protocol_rows"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot + 2, 3), ", ".join(model["max_protocol_numbers"]), F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    ws.merge_cells(start_row=foot + 2, start_column=3, end_row=foot + 2, end_column=4)


def econ_block(ws, start_header, title, rows_data, hour_of, price, fund, salary, table_name):
    put(ws.cell(start_header, 1), title, F_SECTION)
    header = start_header + 1
    headers = [
        "Программа",
        "Обучений",
        "Во внешнем центре",
        "У работодателя",
        "Затраты внешнему центру, руб.",
        "Затраты внутри, руб.",
        "Всего затрат, руб.",
        "Часов на одно",
        "Потерянное время, ч",
        "Стоимость времени, руб.",
    ]
    write_header(ws, header, headers)
    first = header + 1
    for i, item in enumerate(rows_data):
        row = first + i
        put(ws.cell(row, 1), item["program"], F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(row, 2), item["n"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
        put(ws.cell(row, 3), item["ext"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
        put(ws.cell(row, 4), f"=B{row}-C{row}", F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
        put(ws.cell(row, 5), f"=C{row}*{price}", F_TEXT, fmt=MONEY, align=CENTER, border=THIN)
        put(ws.cell(row, 6), f"=D{row}*{price}", F_TEXT, fmt=MONEY, align=CENTER, border=THIN)
        put(ws.cell(row, 7), f"=E{row}+F{row}", F_TEXT, fmt=MONEY, align=CENTER, border=THIN)
        put(ws.cell(row, 8), f"={hour_of(item)}", F_TEXT, fmt="0", align=CENTER, border=THIN)
        put(ws.cell(row, 9), f"=B{row}*H{row}", F_TEXT, fmt="#,##0.00", align=CENTER, border=THIN)
        put(ws.cell(row, 10), f"=IF({fund}=0,0,I{row}/{fund}*{salary})", F_TEXT, fmt=MONEY, align=CENTER, border=THIN)
    last = first + len(rows_data) - 1
    add_table(ws, table_name, f"A{header}:J{last}")
    total = last + 1
    put(ws.cell(total, 1), "Итого", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    for col, letter in enumerate("BCDEFG", 2):
        fmt = MONEY if col >= 5 else "#,##0"
        put(ws.cell(total, col), f"=SUM({letter}{first}:{letter}{last})", F_BOLD, FILL_TOTAL, fmt=fmt, align=CENTER, border=THIN)
    put(ws.cell(total, 8), None, F_BOLD, FILL_TOTAL, border=THIN)
    put(ws.cell(total, 9), f"=SUM(I{first}:I{last})", F_BOLD, FILL_TOTAL, fmt="#,##0.00", align=CENTER, border=THIN)
    put(ws.cell(total, 10), f"=SUM(J{first}:J{last})", F_BOLD, FILL_TOTAL, fmt=MONEY, align=CENTER, border=THIN)
    together = total + 1
    put(ws.cell(together, 1), "Затраты на обучение и потерянное время вместе, руб.", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(together, 2), f"=G{total}+J{total}", F_BOLD, FILL_TOTAL, fmt=MONEY, align=CENTER, border=THIN)
    return together


def build_centers(wb, model):
    ws = wb.create_sheet("Учебные центры")
    page_setup(ws)
    ws.sheet_properties.tabColor = "2F5496"
    widths(ws, {"A": 88, "B": 18, "C": 22, "D": 28, "E": 26})
    put(
        ws.cell(1, 1),
        "Наименование организации — колонка N листа «Реестр» («Наименование организации проводившей обучение»). "
        "На листе «Обезлич» это колонка D, строки совпадают. Названия оставлены как в выгрузке. "
        "Считаются только строки с кодом работника. Избыток — строка, которая сама является избыточным обучением "
        "(46а, 46б, первая помощь или СИЗ не положены; офисные 46б и офисная первая помощь избытком не считаются). "
        "Недостаток отнесён к организации только у людей с одним названием. Если названий несколько, он не делится "
        "и стоит отдельной строкой «несколько организаций» под таблицей.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells("A1:E1")
    paint_row_height(ws, 1, 72)
    headers = ["Организация", "Строк с кодом", "Избыточных строк", "Недостаток, человеко-программ", "Работников с недостатком"]
    write_header(ws, 2, headers)
    centers = model["centers"]
    if not centers:
        for col in range(1, 6):
            put(ws.cell(3, col), "нет" if col == 1 else None, F_TEXT, border=THIN)
        last = 3
    else:
        for i, item in enumerate(centers):
            row = 3 + i
            vals = [item["name"], item["rows"], item["excess"], item["shortage"], item["short_people"]]
            for col, value in enumerate(vals, 1):
                put(
                    ws.cell(row, col),
                    value,
                    F_TEXT,
                    fmt="#,##0" if col > 1 else None,
                    align=LEFT if col == 1 else CENTER,
                    border=THIN,
                )
        last = 2 + len(centers)
    ws.auto_filter.ref = f"A2:E{last}"
    ws.freeze_panes = "A3"
    foot = last + 2
    put(ws.cell(foot, 1), "несколько организаций", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 2), None, F_BOLD, FILL_TOTAL, border=THIN)
    put(ws.cell(foot, 3), None, F_BOLD, FILL_TOTAL, border=THIN)
    put(ws.cell(foot, 4), model["center_mixed_shortage"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot, 5), model["center_mixed_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(
        ws.cell(foot + 1, 1),
        "Недостаток людей с несколькими организациями не разделён между учебными центрами и в столбцы строк и избытка не входит.",
        F_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=foot + 1, start_column=1, end_row=foot + 1, end_column=5)
    paint_row_height(ws, foot + 1, 32)
    put(ws.cell(foot + 2, 1), model["staff_phrase"] + ".", F_NOTE, align=WRAP)
    ws.merge_cells(start_row=foot + 2, start_column=1, end_row=foot + 2, end_column=5)


def build_econ(wb, model):
    ws = wb.create_sheet("Экономика")
    page_setup(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "2F5496"
    for col, width in zip("ABCDEFGHIJ", [56, 16, 22, 20, 32, 28, 26, 16, 22, 30]):
        ws.column_dimensions[col].width = width
    put(ws.cell(1, 1), "Экономика обучения", F_TITLE)
    ws.merge_cells("A1:J1")
    paint_row_height(ws, 1, 30)
    put(
        ws.cell(2, 1),
        f"Модель по всем людям реестра, строки без кода входят в расчёт. Горизонт расчёта {HORIZON_TEXT}. "
        "Норма рабочего времени 168 часов. Потерянное время = часы / 168 × оклад. "
        "Одно обучение — одна отдельная дата проверки знаний. Аннулированные в зачёт не входят. "
        "Избыток и лишние повторы уже входят в фактически проведённые и показаны отдельно.",
        F_INTRO,
        align=WRAP,
    )
    ws.merge_cells("A2:J2")
    paint_row_height(ws, 2, 48)
    write_header(ws, 3, ["Показатель", "Значение"])
    inputs = [
        (4, "Заработная плата одного работника, руб. в месяц", 100000, MONEY),
        (5, "Норма рабочего времени, часов в месяц", 168, "0"),
        (6, "Стоимость одного обучения, руб.", 1500, MONEY),
    ]
    for row, label, value, fmt in inputs:
        put(ws.cell(row, 1), label, F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(row, 2), value, F_BLUE, FILL_BLUE, fmt=fmt, align=CENTER, border=THIN)
    add_table(ws, "PetroDopushcheniya", "A3:B6")
    put(
        ws.cell(7, 1),
        "Голубые ячейки можно изменять: это исходные данные модели. Длительность программ установлена нормативная, её можно заменить на фактическую.",
        F_BIG,
        FILL_BLUE,
        align=WRAP,
    )
    ws.merge_cells("A7:J7")
    paint_row_height(ws, 7, 48)
    write_header(ws, 8, ["Длительность одной программы, часов", "Часов"])
    durations = [("46а", 16, "a46"), ("46б", 16, "b46"), ("Первая помощь", 8, "pp"), ("СИЗ", 4, "siz"), ("46в", 16, "v46")]
    hour_cell = {}
    for i, (label, hours, kind) in enumerate(durations):
        row = 9 + i
        put(ws.cell(row, 1), label, F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(row, 2), hours, F_BLUE, FILL_BLUE, fmt="0", align=CENTER, border=THIN)
        hour_cell[kind] = f"$B${row}"
    add_table(ws, "PetroDlitelnost", "A8:B13")

    def hour_of(item):
        return hour_cell[item["kind"]]

    actual_rows = []
    for key, _, _, _, _ in PROGRAMS:
        if key not in model["actual_by_prog"]:
            continue
        item = dict(model["actual_by_prog"][key])
        if item["n"] == 0 and key not in CORE_KEYS:
            continue
        item["kind"] = PROG[key]["kind"]
        actual_rows.append(item)
    end_actual = econ_block(ws, 15, "Фактически проведённые обучения", actual_rows, hour_of, "$B$6", "$B$5", "$B$4", "PetroEconFact")
    excess_rows = [
        {"program": item["program"], "n": item["n"], "ext": item["ext"], "kind": PROG[item["key"]]["kind"]}
        for item in model["excess_by_prog"]
    ]
    end_excess = econ_block(
        ws,
        end_actual + 2,
        "Избыток назначения",
        excess_rows,
        hour_of,
        "$B$6",
        "$B$5",
        "$B$4",
        "PetroEconExcess",
    )
    repeat_rows = []
    for key, _, short, _, _ in PROGRAMS:
        n, ext = model["repeat_extra_by_prog"].get(key, (0, 0))
        if n == 0:
            continue
        repeat_rows.append({"program": short, "n": n, "ext": ext, "kind": PROG[key]["kind"]})
    if not repeat_rows:
        repeat_rows = [{"program": "нет", "n": 0, "ext": 0, "kind": "v46"}]
    econ_block(ws, end_excess + 2, "Лишние повторы", repeat_rows, hour_of, "$B$6", "$B$5", "$B$4", "PetroEconRepeat")
    ws.freeze_panes = "A3"
    ws.print_title_rows = "1:7"
    ws.page_setup.fitToHeight = 1


def patch_opening_xf(tag: str) -> str:
    def needs(attr):
        match = re.search(rf'\b{attr}="(\d+)"', tag)
        return bool(match and match.group(1) != "0")

    adds = []
    if needs("fillId") and "applyFill=" not in tag:
        adds.append('applyFill="1"')
    if needs("fontId") and "applyFont=" not in tag:
        adds.append('applyFont="1"')
    if needs("borderId") and "applyBorder=" not in tag:
        adds.append('applyBorder="1"')
    if not adds:
        return tag
    insert = " " + " ".join(adds)
    if tag.endswith("/>"):
        return tag[:-2] + insert + "/>"
    return tag[:-1] + insert + ">"


def patch_styles(data: bytes) -> bytes:
    text = data.decode("utf-8")
    match = re.search(r"<cellXfs\b[^>]*>.*?</cellXfs>", text, flags=re.S)
    if not match:
        return data
    block = match.group(0)
    block = re.sub(r"<xf\b[^>]*?/?>", lambda m: patch_opening_xf(m.group(0)), block)
    text = text[: match.start()] + block + text[match.end() :]
    return text.encode("utf-8")


def patch_table(data: bytes) -> bytes:
    text = data.decode("utf-8")

    def repl(match):
        tag = match.group(0)
        tag = re.sub(r'\sname="[^"]*"', "", tag)
        for attr in ("showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes"):
            if re.search(rf'\b{attr}="', tag):
                tag = re.sub(rf'{attr}="[^"]*"', f'{attr}="0"', tag)
            else:
                tag = tag[:-2] + f' {attr}="0"/>' if tag.endswith("/>") else tag[:-1] + f' {attr}="0">'
        return tag

    text = re.sub(r"<tableStyleInfo\b[^>]*/>", repl, text)
    return text.encode("utf-8")


def patch_excel_apply_flags(path: str) -> None:
    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                data = patch_styles(data)
            elif item.filename.startswith("xl/tables/") and item.filename.endswith(".xml"):
                data = patch_table(data)
            zout.writestr(item, data)
    import os

    os.replace(tmp, path)


def xml_escape(value) -> str:
    return str(value).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def spaced(value: int) -> str:
    return f"{value:,}".replace(",", " ")


def build_pdf(model):
    pdfmetrics.registerFont(TTFont("DejaVu", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"))
    pdfmetrics.registerFont(TTFont("DejaVuBold", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"))
    styles = {
        "title": ParagraphStyle("title", fontName="DejaVuBold", fontSize=16, leading=20, textColor="#1F4E79", spaceAfter=8),
        "body": ParagraphStyle("body", fontName="DejaVu", fontSize=9.5, leading=13, spaceAfter=8),
        "cell": ParagraphStyle("cell", fontName="DejaVu", fontSize=8.5, leading=11),
        "cellb": ParagraphStyle("cellb", fontName="DejaVuBold", fontSize=8.5, leading=11),
    }
    lines = [
        ("Горизонт расчёта", HORIZON_TEXT),
        ("Диапазон дат проверки знаний", model["date_range"]),
        ("Строк в файле", spaced(model["n_rows"])),
        ("Людей", spaced(model["n_people"])),
        ("Строк без кода, в итог входят", spaced(model["n_no_code"])),
        ("Людей без кода, в итог входят", spaced(model["no_code_people"])),
        ("Расчёт", "без штатного расписания"),
        ("Аннулировано, в зачёт не входят", spaced(model["n_annulled"])),
        ("Неуспешно, в зачёт не входят", spaced(model["n_failed"])),
        ("Максимум строк на один номер протокола", spaced(model["max_protocol_rows"])),
        ("Номер протокола с этим максимумом", ", ".join(model["max_protocol_numbers"])),
    ]
    for key in CORE_KEYS:
        lines.append((f"Недостаток, {PROG[key]['short']}", f"{spaced(model['short_counts'][key])} обучений, {spaced(model['short_counts'][key])} человек"))
    lines.append(("Недостаток, всего человеко-программ", spaced(model["short_total"])))
    lines.append(("Недостаток, уникальных работников", spaced(model["short_people"])))
    for item in model["excess_by_prog"]:
        lines.append((f"Избыток, {item['program']}", f"{spaced(item['n'])} обучений, {spaced(item['people'])} человек"))
    lines.append(("Избыток, всего обучений", spaced(model["excess_trainings"])))
    lines.append(("Избыток, уникальных работников", spaced(model["excess_people"])))
    lines.append(("Просрочка, случаев", spaced(len(model["overdue"]))))
    lines.append(("Просрочка, работников", spaced(model["overdue_people"])))
    lines.append(("Лишние повторы, пар", spaced(len(model["repeat_detail"]))))
    lines.append(("Лишние повторы, работников", spaced(model["repeat_people"])))
    lines.append(("Лишние повторы: нужно", spaced(model["repeat_need"])))
    lines.append(("Лишние повторы: фактически", spaced(model["repeat_actual"])))
    lines.append(("Лишние повторы: лишних", spaced(model["repeat_extra"])))
    data = [[Paragraph(xml_escape(name), styles["cellb"]), Paragraph(xml_escape(value), styles["cell"])] for name, value in lines]
    table = PdfTable(data, colWidths=[95 * mm, 80 * mm])
    table.setStyle(
        [
            ("FONTNAME", (0, 0), (-1, -1), "DejaVu"),
            ("BACKGROUND", (0, 0), (0, -1), "#F4F7FB"),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("GRID", (0, 0), (-1, -1), 0.3, "#D0D7E2"),
        ]
    )
    doc = SimpleDocTemplate(
        OUT_PDF,
        pagesize=A4,
        leftMargin=16 * mm,
        rightMargin=16 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title="Анализ реестра обученных лиц Петроинжиниринг",
        author="",
    )
    doc.build(
        [
            Paragraph("Анализ реестра обученных лиц Петроинжиниринг", styles["title"]),
            Paragraph(xml_escape(model["intro"]), styles["body"]),
            table,
            Spacer(1, 4 * mm),
        ]
    )


def cell_text(value) -> str:
    if value is None:
        return ""
    return str(value)


def verify(model):
    wb = load_workbook(OUT_XLSX)
    if wb.sheetnames != SHEET_ORDER:
        raise SystemExit(f"Порядок листов: {wb.sheetnames}")
    banned_hits = []
    secrets = {token for token in SOURCE_SECRETS if token}
    inn_needles = [token for token in secrets if token.isdigit()]
    phrase_needles = ("без записей рол", "в штатке без записей")
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for value in row:
                text = cell_text(value).lower().replace("ё", "е")
                if text in secrets:
                    banned_hits.append((ws.title, text[:40]))
                elif any(token in text for token in inn_needles):
                    banned_hits.append((ws.title, "инн"))
                elif any(token in text for token in BANNED):
                    banned_hits.append((ws.title, "название"))
                elif any(token in text for token in phrase_needles):
                    banned_hits.append((ws.title, "штатка"))
    if banned_hits:
        raise SystemExit(f"В книге есть фамилия, ИНН или лишняя штатка: {banned_hits[:6]}")
    if wb["Как читать"]["A2"].value != model["intro"] or wb["Итог"]["A2"].value != model["intro"]:
        raise SystemExit("Вводное предложение не совпало дословно")
    if str(model["n_no_code"]) not in model["intro"] or "в итог входят" not in model["intro"]:
        raise SystemExit("Во введении нет строк без кода")
    if model["staff_phrase"] not in model["intro"] or "без штатного расписания" not in model["intro"]:
        raise SystemExit("Во введении нет расчёта без штатного расписания")
    if "не рассчитывал" in model["intro"].lower() or "не считал" in model["intro"].lower():
        raise SystemExit("Во введении осталось ограничение среза")
    names = []
    for ws in wb.worksheets:
        names.extend(ws.tables.keys())
        if ws.title in {"Итог", "Недостаток и избыток обучения", "Повторное обучение и просрочка", "Экономика"} and ws.auto_filter.ref:
            raise SystemExit(f"На листе {ws.title} лишний автофильтр листа")
    if len(names) != len(set(names)):
        raise SystemExit(f"Имена таблиц повторяются: {names}")
    source = wb["Исходные данные"]
    blank_codes = 0
    data_rows = 0
    for row in range(2, source.max_row + 1):
        if source.cell(row, 1).value in (None, "Строк в таблице"):
            break
        data_rows += 1
        if source.cell(row, 3).value != source.cell(row, 4).value:
            raise SystemExit("В исходных данных ФИО не повторяет код")
        if str(source.cell(row, 3).value or "").startswith("Без кода"):
            blank_codes += 1
    if data_rows != model["n_rows"] or blank_codes != model["n_no_code"]:
        raise SystemExit(f"Исходные данные: строк {data_rows}, без кода {blank_codes}")
    econ = wb["Экономика"]
    note = econ["A7"]
    if note.font.size != 17 or not note.font.bold:
        raise SystemExit("На «Экономике» нет пометки 17pt bold")
    if not note.fill or not note.fill.fgColor or note.fill.fgColor.rgb[-6:].upper() != BLUE:
        raise SystemExit("Голубая пометка на «Экономике» не залита")
    if econ["B4"].value != 100000 or econ["B5"].value != 168 or econ["B6"].value != 1500:
        raise SystemExit("Исходные данные экономики не те")
    if [econ["B9"].value, econ["B10"].value, econ["B11"].value, econ["B12"].value, econ["B13"].value] != [16, 16, 8, 4, 16]:
        raise SystemExit("Нормативная длительность не та")
    for ws, minimum in (
        ("Итог", 6),
        ("Недостаток и избыток обучения", 4),
        ("Повторное обучение и просрочка", 2),
        ("Экономика", 5),
    ):
        if len(wb[ws].tables) < minimum:
            raise SystemExit(f"На листе {ws} таблиц {len(wb[ws].tables)}, нужно хотя бы {minimum}")
    for title in ("Как читать", "Исходные данные", "Сводная", "Профессии", "Распределение внешний внутр УЦ", "Протоколы"):
        if not wb[title].auto_filter.ref:
            raise SystemExit(f"Нет фильтра на листе {title}")
    if "Учебные центры" in wb.sheetnames:
        raise SystemExit("Лишняя вкладка учебных центров")
    personal = wb["Недостаток и избыток обучения"]
    found = {key: 0 for key in CORE_KEYS}
    header_row = None
    for row in range(1, personal.max_row + 1):
        if personal.cell(row, 1).value == "Код работника" and personal.cell(row, 4).value == "Программа":
            header_row = row
    if header_row is None:
        raise SystemExit("Нет персонального списка")
    seen_codes = set()
    listed = 0
    row = header_row + 1
    while personal.cell(row, 1).value not in (None, "Строк персонального списка"):
        program = personal.cell(row, 4).value
        if program == "нет":
            break
        key = next(k for k in CORE_KEYS if PROG[k]["short"] == program)
        found[key] += 1
        seen_codes.add(personal.cell(row, 1).value)
        if personal.cell(row, 1).value != personal.cell(row, 2).value:
            raise SystemExit("В персональном списке ФИО не повторяет код")
        if not known_label(personal.cell(row, 1).value):
            raise SystemExit("В персональном списке код не обезличен")
        listed += 1
        row += 1
    for key in CORE_KEYS:
        if found[key] != model["short_counts"][key]:
            raise SystemExit(f"Персональный список {PROG[key]['short']} {found[key]} != итог {model['short_counts'][key]}")
    if listed != model["short_total"] or len(seen_codes) != model["short_people"]:
        raise SystemExit("Персональный список не сошёлся с итогом")
    for item in model["personal"]:
        low_title = item["title"].lower().replace("ё", "е")
        if item["key"] == "a46" and "главный специалист" in low_title and "охра" not in low_title:
            raise SystemExit(f"Главный специалист попал в недостаток 46а: {item['title']}")
        if not known_label(item["label"]):
            raise SystemExit("В недостатке код не обезличен")
    # Итог читает те же числа
    itog = wb["Итог"]
    short_header = None
    for row in range(1, itog.max_row + 1):
        if itog.cell(row, 1).value == "Программа" and itog.cell(row, 2).value == "Недостаток":
            short_header = row
            break
    if short_header is None:
        raise SystemExit("На «Итоге» нет таблицы недостатка")
    for i, key in enumerate(CORE_KEYS):
        if itog.cell(short_header + 1 + i, 1).value != PROG[key]["short"]:
            raise SystemExit(f"На «Итоге» программа не на месте: {key}")
        if itog.cell(short_header + 1 + i, 2).value != model["short_counts"][key]:
            raise SystemExit(f"Итог {PROG[key]['short']} не равен модели")
        if itog.cell(short_header + 1 + i, 3).value != model["short_counts"][key]:
            raise SystemExit(f"Итог работников {PROG[key]['short']} не равен списку")
    if itog.cell(short_header + 1 + len(CORE_KEYS), 2).value != model["short_total"]:
        raise SystemExit("Итог человеко-программ не сошёлся")
    if itog.cell(short_header + 2 + len(CORE_KEYS), 2).value != model["short_people"]:
        raise SystemExit("Итог работников недостатка не сошёлся")
    found_max = False
    for row in range(1, itog.max_row + 1):
        if itog.cell(row, 1).value == "Максимальное количество строк реестра на один номер протокола":
            found_max = itog.cell(row, 2).value == model["max_protocol_rows"]
    if not found_max:
        raise SystemExit("Максимум протокола на итоге не совпал")
    wb.close()

    with zipfile.ZipFile(OUT_XLSX) as zf:
        if any(info.compress_type != zipfile.ZIP_DEFLATED for info in zf.infolist()):
            raise SystemExit("Книга собрана не ZIP_DEFLATED")
        styles = zf.read("xl/styles.xml").decode("utf-8")
        block = re.search(r"<cellXfs\b[^>]*>.*?</cellXfs>", styles, flags=re.S).group(0)
        bad = 0
        for tag in re.findall(r"<xf\b[^>]*?/?>", block):
            for attr, apply in (("fillId", "applyFill"), ("fontId", "applyFont"), ("borderId", "applyBorder")):
                match = re.search(rf'\b{attr}="(\d+)"', tag)
                if match and match.group(1) != "0" and f"{apply}=" not in tag:
                    bad += 1
        if bad:
            raise SystemExit(f"После заплатки остались xf без apply*: {bad}")
        for name in zf.namelist():
            if name.startswith("xl/tables/") and name.endswith(".xml"):
                xml = zf.read(name).decode("utf-8")
                if any(flag in xml for flag in (
                    'showFirstColumn="1"',
                    'showLastColumn="1"',
                    'showRowStripes="1"',
                    'showColumnStripes="1"',
                )):
                    raise SystemExit(f"У таблицы включены полосы или крайние столбцы: {name}")
                if re.search(r"<tableStyleInfo[^>]*\sname=", xml):
                    raise SystemExit(f"У таблицы остался стиль: {name}")
                if "<autoFilter " not in xml:
                    raise SystemExit(f"У таблицы нет фильтра: {name}")
    with open(OUT_PDF, "rb") as fh:
        if fh.read(5) != b"%PDF-":
            raise SystemExit("PDF не открывается")
    import subprocess

    text = subprocess.check_output(["pdftotext", "-layout", OUT_PDF, "-"], text=True)
    flat = re.sub(r"\s+", " ", text)
    low = flat.lower()
    for token in list(BANNED) + sorted(SOURCE_SECRETS):
        if token in low:
            raise SystemExit(f"В PDF есть запрещённый фрагмент: {token}")
    compact = re.sub(r"\s+", "", text)
    for needle in (
        HORIZON_TEXT,
        model["date_range"],
        "строки без кода в итог входят",
        "без штатного расписания",
        str(model["n_people"]),
        str(model["n_rows"]),
        str(model["n_no_code"]),
    ):
        if needle not in flat and needle not in text and needle not in compact:
            raise SystemExit(f"В PDF нет «{needle}»")
    if "без записей" in low or "учебный центр, топ" in low:
        raise SystemExit("В PDF лишняя строка штатки или учебного центра")
    if str(model["max_protocol_rows"]) not in compact:
        raise SystemExit(f"В PDF нет максимума протокола {model['max_protocol_rows']}")
    for key in CORE_KEYS:
        if str(model["short_counts"][key]) not in compact:
            raise SystemExit(f"В PDF нет недостатка {PROG[key]['short']}")
    if "не рассчитывал" in low:
        raise SystemExit("В PDF осталась оговорка, что недостаток не считался")
    return text


def audit_titles(rows: list[Rec]) -> None:
    from collections import Counter

    people = defaultdict(set)
    for row in rows:
        people[row.title].add(row.code)
    lines = []
    for title, codes in people.items():
        role = classify(title)
        lines.append((role.reason, -len(codes), title, len(codes), role))
    lines.sort()
    print("TITLES", len(lines), "PEOPLE", len({r.code for r in rows}), "ROWS", len(rows))
    for reason, _, title, count, role in lines:
        flags = "".join(
            [
                "A" if role.needs_46a else "-",
                "B" if role.needs_46b else "-",
                "P" if role.needs_pp else "-",
                "S" if role.siz_exception else "-",
                "E" if role.must_external else "-",
            ]
        )
        print(f"{flags} {count:4} {reason:22} {title}")


def main():
    assert overdue_pair([date(2025, 12, 18)], 1) is False
    assert overdue_pair([date(2025, 12, 17)], 1) is True
    assert overdue_pair([date(2023, 12, 18)], 3) is False
    assert overdue_pair([date(2023, 12, 17)], 3) is True
    assert overdue_pair([date(2024, 12, 18), date(2025, 12, 19)], 1) is True
    assert overdue_pair([date(2025, 12, 18), date(2026, 12, 18)], 1) is False
    chief_spec = classify("Главный специалист")
    if chief_spec.needs_46a or chief_spec.must_external:
        raise SystemExit("Главный специалист ошибочно требует 46а")
    ot_eng = classify("Инженер по ОТ")
    if not (ot_eng.needs_46a and ot_eng.needs_46b and ot_eng.needs_pp and ot_eng.must_external):
        raise SystemExit(f"Инженер по ОТ классифицирован неверно: {ot_eng}")
    if is_driver(norm("Руководитель транспортного отдела")) or re.search(r"(?<!руко)водитель", norm("Руководитель транспортного отдела")):
        raise SystemExit("Руководитель распознан как водитель")
    for title in (
        "Главный специалист",
        "Главный специалист по механике",
        "Главный специалист по электроэнергетике",
        "Главный специалист по продажам",
        "Главный специалист по комплектации",
        "Главный специалист по планированию",
    ):
        role = classify(title)
        if role.needs_46a or role.must_external:
            raise SystemExit(f"Главный специалист ошибочно требует 46а: {title}")
    sales = classify("Главный специалист по продажам")
    if sales.needs_46b or sales.needs_pp:
        raise SystemExit("Продажи попали в производственный недостаток")
    mechanic = classify("Главный специалист по механике")
    if not mechanic.needs_46b or mechanic.needs_46a or mechanic.needs_pp:
        raise SystemExit("Главный специалист по механике классифицирован неверно")
    prod_dir = classify("Директор по производству")
    if not (prod_dir.needs_46a and prod_dir.needs_46b and not prod_dir.needs_pp):
        raise SystemExit("Производственный директор классифицирован неверно")
    oper = classify("Операционный директор")
    if not (oper.needs_46a and oper.needs_46b):
        raise SystemExit("Операционный директор освобождён от 46б")
    bare = classify("Директор")
    if bare.needs_46b or not bare.needs_46a:
        raise SystemExit("Директор без производственной функции классифицирован неверно")
    branch = classify("Директор филиала")
    if not (branch.needs_46a and branch.needs_46b and not branch.needs_pp):
        raise SystemExit("Директор филиала классифицирован неверно")
    general = classify("Генеральный директор")
    if not (general.needs_46a and not general.needs_46b and not general.needs_pp):
        raise SystemExit("Генеральный директор классифицирован неверно")
    motor = classify("Моторист ЦА")
    if not (motor.needs_46b and motor.needs_pp and not motor.needs_46a):
        raise SystemExit("Моторист ЦА классифицирован неверно")
    casing = classify("Ведущий инженер по креплению скважин")
    if not (casing.needs_46b and not casing.needs_46a and not casing.needs_pp):
        raise SystemExit("Инженер по креплению скважин классифицирован неверно")
    columns = classify("Главный специалист по спуску обсадных колонн")
    if not (columns.needs_46b and not columns.needs_46a and not columns.needs_pp):
        raise SystemExit("Главный специалист по спуску колонн классифицирован неверно")
    battery = classify("Аккумуляторщик")
    if not (battery.needs_46b and battery.needs_pp and not battery.needs_46a):
        raise SystemExit("Аккумуляторщик классифицирован неверно")
    deputy_power = classify("Заместитель главного энергетика")
    if not (deputy_power.needs_46a and deputy_power.needs_46b and not deputy_power.needs_pp):
        raise SystemExit("Заместитель главного энергетика классифицирован неверно")
    lab_head = classify("Заведуюший лабораторией")
    if not (lab_head.needs_46a and lab_head.needs_46b and not lab_head.needs_pp):
        raise SystemExit("Заведующий лабораторией классифицирован неверно")
    if not (code_missing(None) and code_missing(" ") and code_missing("нет данных") and code_missing("#N/A") and code_missing("#N/A!")):
        raise SystemExit("Пустой код не распознан")
    if code_missing(1) or code_missing("Работник 1"):
        raise SystemExit("Заполненный код распознан как пустой")
    size = os.path.getsize(SOURCE)
    if not (1_600_000 <= size <= 1_900_000):
        raise SystemExit(f"Исходный файл неожиданного размера: {size}")
    rows = load_rows()
    assert_roles(rows)
    if os.environ.get("AUDIT") == "1":
        audit_titles(rows)
        model = build_model(rows)
        print("RANGE", model["date_range"], "ENTRY", model["entry_range"])
        print("ROWS", model["n_rows"], "PEOPLE", model["n_people"], "ANNUL", model["n_annulled"])
        print("CREDIT", model["n_credit_rows"], model["n_credit"], "PLACE", model["n_external"], model["n_internal"])
        print("SHORT", model["short_counts"], model["short_total"], model["short_people"])
        from collections import Counter as _Counter
        print("PERSONAL BY TITLE")
        from collections import Counter as TitleCounter
        for key in CORE_KEYS:
            bucket = TitleCounter(item["title"] for item in model["personal"] if item["key"] == key)
            print(" ", key, sum(bucket.values()))
            for title, count in bucket.most_common(25):
                print(f"    {count:4d} {title}")
        print("EXCESS A46")
        for item in model["excess_detail"]:
            if item["key"] == "a46" and "главн" in item["title"].lower():
                print(" ", item["label"], item["title"], item["program"])
        print("EXCESS", [(i["program"], i["people"], i["n"]) for i in model["excess_by_prog"]], model["excess_trainings"], model["excess_people"])
        print("OVER", len(model["overdue"]), model["overdue_people"])
        print("REPEAT", len(model["repeat_detail"]), model["repeat_people"], model["repeat_need"], model["repeat_actual"], model["repeat_extra"])
        print("P44", model["red_people"], model["red_trainings"], model["green_people"], model["green_trainings"])
        print("FIXES", len(model["date_fixes"]))
        print("NEED", model["need_people"])
        print("PASSED_NEEDED", model["passed_needed"])
        print("PROTOCOL", model["max_protocol_rows"], model["max_protocol_numbers"])
        print("OFFICE", model["office_people"], model["office_without_b"])
        print("NO_CODE", NO_CODE, "REDACTED", REDACTED)
        print("CODED", model["n_coded"])
        print("TOP_EX", model["center_top_excess"])
        print("TOP_SH", model["center_top_shortage"])
        print("MIXED", model["center_mixed_shortage"], model["center_mixed_people"])
        print("FAILED", model["n_failed"], "ANNUL", model["n_annulled"])
        return
    model = build_model(rows)
    if any(item["key"] == "b46" for item in model["excess_detail"]):
        raise SystemExit("46б попала в избыток")
    if any(not known_label(item["label"]) for item in model["personal"]):
        raise SystemExit("В недостатке код не обезличен")
    wb = Workbook()
    build_how(wb, model)
    build_summary_sheet(wb, model)
    build_source(wb, model)
    build_matrix(wb, model)
    build_professions(wb, model)
    build_excess(wb, model)
    build_repeats(wb, model)
    build_uc(wb, model)
    build_protocols(wb, model)
    build_econ(wb, model)
    if wb.sheetnames != SHEET_ORDER:
        raise SystemExit(f"Собран неверный порядок: {wb.sheetnames}")
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.properties.title = "Анализ реестра обученных лиц Петроинжиниринг"
    wb.properties.creator = "Анализ РОЛ"
    wb.properties.subject = "Полный реестр Петроинжиниринг, горизонт 18.12.2026, недостаток без штатного расписания"
    wb.save(OUT_XLSX)
    patch_excel_apply_flags(OUT_XLSX)
    build_pdf(model)
    verify(model)
    print("RANGE", model["date_range"])
    print("ENTRY", model["entry_range"])
    print("ROWS", model["n_rows"], "PEOPLE", model["n_people"], "ANNUL", model["n_annulled"])
    print("CREDIT_ROWS", model["n_credit_rows"], "CREDIT_DATES", model["n_credit"], "DUP", model["n_dup_dates"])
    print("PLACE", model["n_external"], model["n_internal"])
    print("PROTOCOL", model["max_protocol_rows"], "|", ", ".join(model["max_protocol_numbers"]))
    print("SHORT", model["short_counts"], "TOTAL", model["short_total"], "PEOPLE", model["short_people"])
    from collections import Counter
    print("SHORT BY TITLE")
    for key in CORE_KEYS:
        bucket = Counter(item["title"] for item in model["personal"] if item["key"] == key)
        print(key, sum(bucket.values()))
        for title, count in bucket.most_common(12):
            print(f"  {count:4d} {title}")
    print("OVERDUE BY", Counter(x["program"] for x in model["overdue"]))
    print("PROF REAL SUM", sum(x["real_short"] for x in model["professions"]))
    print("EXCESS", model["excess_trainings"], "PEOPLE", model["excess_people"])
    for item in model["excess_by_prog"]:
        print(f"  EX {item['program']}: people={item['people']} n={item['n']}")
    print("OVERDUE", len(model["overdue"]), "PEOPLE", model["overdue_people"])
    print("REPEAT", len(model["repeat_detail"]), "PEOPLE", model["repeat_people"], "NEED", model["repeat_need"], "ACT", model["repeat_actual"], "EXTRA", model["repeat_extra"])
    print("P44", model["red_people"], model["red_trainings"], model["green_people"], model["green_trainings"])
    print("OFFICE", model["office_people"], "WITHOUT_B", model["office_without_b"])
    print("RED_PROTO", sum(1 for x in model["protocols"] if x["red"]), "OF", len(model["protocols"]))
    print("OK")


if __name__ == "__main__":
    main()
