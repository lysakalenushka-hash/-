#!/usr/bin/env python3
"""Сборка анализа реестра обученных лиц БКХ.

Срез одного года, не полный реестр. Недостаток обучения и просрочка
не рассчитываются: по этим данным их нельзя отличить от обучения других лет.
Считаются избыток, повторы внутри среза, протоколы, распределение учебных
центров по пункту 44 и стоимость уже проведённого обучения.
"""

from __future__ import annotations

import calendar
import re
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime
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

SOURCE = "/cursor/stores/bc-7e1f2cc1-4c9a-4ac6-b172-1a8100ae9b83/uploads/Обезлич БКХ.xlsx"
OUT_XLSX = "/agent/repos/-/Анализ РОЛ БКХ обезл.xlsx"
OUT_PDF = "/agent/repos/-/Анализ РОЛ БКХ обезл.pdf"

NAVY = "1F4E79"
PALE_GREEN = "E2EFDA"
GREEN = "C6EFCE"
GREEN_FONT = "006100"
RED = "FFC7CE"
RED_FONT = "9C0006"
BLUE = "BDD7EE"
AMBER = "F8CBAD"
AMBER_FONT = "833C0C"
SECTION = "D6DCE4"
TOTAL = "D6DCE4"
WHITE = "FFFFFF"
ZEBRA_NOTE = "FFF8E8"
MONEY = '[$-419]#,##0.00'

BANNED = (
    "4707040929",
    "5501231054",
    "топливно-энергетическ",
    "топливно энергетическ",
    "общество с ограниченной",
)

# Точное наименование из выгрузки → ключ программы.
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
}

# kind: a46, b46, pp, siz, v46. period_years: 3 или 1.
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
]
PROG = {k: {"col": col, "short": short, "kind": kind, "years": years} for k, col, short, kind, years in PROGRAMS}
PERIOD_3 = {k for k, _, _, _, y in PROGRAMS if y == 3}
RED_PROTOCOL = {"siz", "pp", "height", "ozp"}
UC_KEYS = [k for k, _, _, _, _ in PROGRAMS if k not in ("pp", "siz")]

OFFICE_MARKERS = (
    "маркетинг",
    "финанс",
    "планово-экономическ",
    "экономике и финансам",
    "экономической безопасности",
    "налогов",
    "взаимодействия с банками",
    "договорн",
    "претензион",
    "клиент",
    "сбыта",
    "информационной безопасности",
    "защиты конфиденциальной",
    "защите информации",
    "правов",
    "интеллектуальной собственности",
    "документац",
    "архива",
    "закупок",
    "конкурент",
    "логистик",
    "таможен",
    "комплектац",
    "перевода",
    "социального обеспечения",
    "земельных отношений",
    "администрирования контрактов",
    "управления рисками",
    "оценки системы внутреннего контроля",
    "управления изменениями",
    "цепочками поставок",
    "перспективных продуктов",
    "перспективного развития",
    "побочной продукции",
    "экспорта",
    "ценообразования",
    "мониторинга и отчетности",
    "противодействия внешним угрозам",
    "сопровождения проектов",
    "проектирован",
    "координации в проектировании",
    "материально-техническ",
    "капитальных вложений",
    "корпоративных коммуникац",
    "региональн",
    "организации производственной подготовки",
    "советник",
    "заведующий хозяйством",
    "административно-хозяйствен",
    "делопроизводитель",
    "оптовом рынке",
    "оптового рынка",
    "инженерных данных",
    "корпоративных финансов",
    "финансового моделирования",
    "финансирования инвестиций",
)
PRODUCTION_MARKERS = (
    "аппаратчик",
    "электромонтер",
    "слесарь",
    "приборист",
    "машинист",
    "кладовщик",
    "оператор технологических",
    "оператор дистанционного",
    "механик",
    "мастер",
    "пиролиз",
    "полимеризац",
    "этилен",
    "полиэтилен",
    "альфа-олефин",
    "водоснаб",
    "водоотвед",
    "воздухоразд",
    "химводо",
    "факельн",
    "теплогазоснаб",
    "электроснаб",
    "электрооборуд",
    "электрическ",
    "контрольно-измеритель",
    "компрессор",
    "насос",
    "пусконалад",
    "строительного контроля",
    "технического надзора",
    "промышленной безопасности",
    "охране труда",
    "охраны труда",
    "охрана труда",
    "технологи",
    "дефектоскоп",
    "метролог",
    "пожарной автоматики",
    "общезаводск",
    "ремонтно-механ",
    "эксплуатац",
    "капитального строительства",
    "капитальном строительстве",
    "капитальному строительству",
    "автоматизированных систем управления производством",
    "технической поддержке",
    "инжиниринг",
    "энергетик",
    "диспетчеризац",
    "газохимическ",
    "окружающей среды",
    "инженерно-технической экспертизы",
    "инженерно-технических средств охраны",
    "технического сопровождения",
    "отдела связи",
    "производства работ",
    "по производству",
    "цеха ",
    "цехе ",
)
SIZ_EXCEPTION = (
    "повар",
    "буфетчик",
    "горничн",
    "продавец",
    "клерк",
    "делопроизводитель",
    "прачеч",
    "стиральн",
)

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
F_BANNER = Font(name=FONT, size=16, bold=True, color=AMBER_FONT)
F_SECTION = Font(name=FONT, size=14, bold=True, color=NAVY)
F_NOTE = Font(name=FONT, size=11, italic=True, color="333333")
F_HEADER = Font(name=FONT, size=10, bold=True, color=WHITE)
F_TEXT = Font(name=FONT, size=10, color="1A1A1A")
F_BOLD = Font(name=FONT, size=10, bold=True, color="1A1A1A")
F_BLUE = Font(name=FONT, size=11, bold=True, color=NAVY)
F_BIG = Font(name=FONT, size=17, bold=True, color=NAVY)
F_GREEN = Font(name=FONT, size=10, color=GREEN_FONT)
F_RED = Font(name=FONT, size=10, color=RED_FONT)
F_LINKY = Font(name=FONT, size=10, bold=True, color=AMBER_FONT)

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_PALE = PatternFill("solid", fgColor=PALE_GREEN)
FILL_GREEN = PatternFill("solid", fgColor=GREEN)
FILL_RED = PatternFill("solid", fgColor=RED)
FILL_BLUE = PatternFill("solid", fgColor=BLUE)
FILL_AMBER = PatternFill("solid", fgColor=AMBER)
FILL_SECTION = PatternFill("solid", fgColor=SECTION)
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
    "Повторное обучение",
    "Распределение внешний внутр УЦ",
    "Протоколы",
    "Экономика",
]


def norm(title: str) -> str:
    s = re.sub(r"\s+", " ", str(title or "")).strip().lower().replace("ё", "е")
    for src, dst in (
        ("воздухораделени", "воздухоразделени"),
        ("вохдухоразделени", "воздухоразделени"),
        ("эпектрическ", "электрическ"),
        ("обуслуживани", "обслуживани"),
        ("коропоративн", "корпоративн"),
        ("конкурентых", "конкурентных"),
        ("конденсаточистк", "конденсатоочистк"),
        ("водоотведеняи", "водоотведения"),
        ("административно -хозяйствен", "административно-хозяйствен"),
    ):
        s = s.replace(src, dst)
    return s


def is_driver(low: str) -> bool:
    if "делопроизводитель" in low:
        return False
    return re.search(r"(?<!руко)(?<!из)водитель", low) is not None


def is_worker(low: str) -> bool:
    starts = (
        "аппаратчик ",
        "оператор технологических",
        "оператор дистанционного",
        "электромонтер ",
        "слесарь ",
        "приборист ",
        "машинист ",
        "кладовщик ",
    )
    return any(low.startswith(s) for s in starts) or is_driver(low)


def is_master(low: str) -> bool:
    return re.search(r"(?<![а-яе])мастер(?![а-яе])", low) is not None


def is_deputy(low: str) -> bool:
    return re.search(r"(?<![а-яе])заместитель", low) is not None


def is_head(low: str) -> bool:
    if re.search(r"(?<![а-яе])начальник(?![а-яе])", low):
        return True
    if re.search(r"(?<![а-яе])руководитель", low):
        return True
    if re.search(r"(?<![а-яе])заведующий", low):
        return True
    if re.search(r"(?<![а-яе])директор(?![а-яе])", low):
        return True
    return False


def is_ot(low: str) -> bool:
    return any(s in low for s in ("охране труда", "охраны труда", "охрана труда"))


def is_chief(low: str, role: str) -> bool:
    return re.search(rf"(?<![а-яе])главный {role}", low) is not None


def hard_production(low: str) -> bool:
    if is_worker(low) or is_master(low) or is_driver(low):
        return True
    if is_chief(low, "механик") or is_chief(low, "технолог") or is_chief(low, "энергетик") or is_chief(low, "инженер"):
        return True
    if re.search(r"начальник (цеха|производства|установки|смены|участка)", low):
        return True
    if low.startswith("механик "):
        return True
    return False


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
    must_external = head or deputy or master or ot or chief_m or chief_t or chief_p or chief_e
    needs_46a = must_external
    office_hit = any(m in low for m in OFFICE_MARKERS)
    prod_hit = any(m in low for m in PRODUCTION_MARKERS) or is_worker(low) or master
    if hard_production(low):
        production = True
        reason = "hard_prod"
    elif office_hit:
        production = False
        reason = "office_and_prod" if prod_hit else "office"
    elif prod_hit:
        production = True
        reason = "prod"
    else:
        production = False
        reason = "default_office"
    siz_exc = any(m in low for m in SIZ_EXCEPTION)
    if is_driver(low) and any(m in low for m in ("категории d", "категории д", "автобус")):
        siz_exc = True
    return Role(
        needs_46a=needs_46a,
        needs_46b=production,
        needs_pp=is_worker(low) or is_driver(low) or ot or chief_t or chief_p,
        production=production,
        is_office=not production,
        must_external=must_external,
        siz_exception=siz_exc,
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
    """Первое обучение закрывает квоту. Следующее лишнее, пока не попадёт
    в окно 3 месяцев до годовщины предыдущего зачтённого или за годовщину.
    """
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


def parse_date(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    head = text[:10]
    if "-" in head:
        return datetime.strptime(head, "%Y-%m-%d").date()
    return datetime.strptime(head, "%d.%m.%Y").date()


def person_label(code) -> str:
    return f"Работник {int(code)}"


def collapse(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def profession_group(title: str) -> str:
    low = norm(title)
    if is_worker(low):
        cleaned = collapse(title)
        for src, dst in (
            ("воздухораделени", "воздухоразделени"),
            ("Воздухораделени", "Воздухоразделени"),
            ("вохдухоразделени", "воздухоразделени"),
            ("Вохдухоразделени", "Воздухоразделени"),
            ("эпектрическ", "электрическ"),
            ("Эпектрическ", "Электрическ"),
        ):
            cleaned = cleaned.replace(src, dst)
        cleaned = re.sub(r"\s+\d+\s+разряда\b.*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(
            r"\s+(участка|цеха|службы|производства|управления|группы)\b.*",
            "",
            cleaned,
            flags=re.IGNORECASE,
        )
        cleaned = cleaned.strip(" -")
        return cleaned
    return collapse(title)


def place_of(employer_inn, trainer_inn) -> str:
    emp = re.sub(r"\D", "", str(employer_inn or ""))
    trn = re.sub(r"\D", "", str(trainer_inn or ""))
    if emp and trn and emp == trn:
        return "у работодателя"
    return "внешний учебный центр"


@dataclass
class Rec:
    reg: object
    pack: object
    code: int
    label: str
    title: str
    program: str
    key: str
    date: date
    result: str
    annulled: bool
    annul_date: date | None
    place: str
    protocol: str
    credit: bool
    role: Role = field(repr=False)


def load_rows():
    import openpyxl

    wb = openpyxl.load_workbook(SOURCE, data_only=True, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    header = [collapse(h) if h else "" for h in rows[0]]
    idx = {h: i for i, h in enumerate(header)}
    needed = [
        "Номер в реестре",
        "Id пакета",
        "ФИО КОД",
        "ИНН работодателя",
        "Должность",
        "ИНН организации проводившей обучение",
        "Номер протокола",
        "Программа обучения",
        "Дата проверки знаний",
        "Результат",
        "Дата внесения в реестр",
        "Аннулировано",
        "Дата аннулирования",
    ]
    missing = [h for h in needed if h not in idx]
    if missing:
        raise SystemExit(f"В выгрузке нет колонок: {missing}")
    out = []
    unknown = []
    for raw in rows[1:]:
        if raw is None or all(c is None or c == "" for c in raw):
            continue
        code = raw[idx["ФИО КОД"]]
        if code is None or code == "":
            raise SystemExit("В выгрузке есть строка без кода работника, людей без кода не создаю")
        program = collapse(raw[idx["Программа обучения"]])
        key = PROGRAM_BY_NAME.get(program)
        if key is None:
            unknown.append(program)
            continue
        annulled = raw[idx["Аннулировано"]] not in (None, "", 0, False)
        result = collapse(raw[idx["Результат"]])
        title = collapse(raw[idx["Должность"]])
        rec = Rec(
            reg=raw[idx["Номер в реестре"]],
            pack=raw[idx["Id пакета"]],
            code=int(code),
            label=person_label(code),
            title=title,
            program=program,
            key=key,
            date=parse_date(raw[idx["Дата проверки знаний"]]),
            result=result,
            annulled=annulled,
            annul_date=parse_date(raw[idx["Дата аннулирования"]]),
            place=place_of(raw[idx["ИНН работодателя"]], raw[idx["ИНН организации проводившей обучение"]]),
            protocol="" if raw[idx["Номер протокола"]] is None else str(raw[idx["Номер протокола"]]).strip(),
            credit=(not annulled) and result == "Успешно",
            role=classify(title),
        )
        rec.entry_date = parse_date(raw[idx["Дата внесения в реестр"]])
        out.append(rec)
    if unknown:
        uniq = sorted(set(unknown))
        raise SystemExit("Не сопоставлена программа:\n" + "\n".join(uniq))
    return out


def assert_roles(rows: list[Rec]) -> None:
    titles = sorted(set(r.title for r in rows))
    for title in titles:
        role = classify(title)
        low = norm(title)
        if is_worker(low) and not is_master(low):
            assert role.needs_46b and role.needs_pp and not role.needs_46a, title
            assert not role.must_external, title
        if is_master(low):
            assert role.needs_46a and role.must_external and role.needs_46b and not role.needs_pp, title
        if re.search(r"(?<![а-яе])начальник(?![а-яе])", low):
            assert role.needs_46a and role.must_external, title
        if "делопроизводитель" in low:
            assert role.is_office and not role.needs_46a and not role.needs_pp and not is_driver(low), title
        if is_chief(low, "технолог"):
            assert role.needs_46a and role.needs_46b and role.needs_pp and role.must_external, title
        if is_chief(low, "энергетик"):
            assert role.needs_46a and role.needs_46b and role.needs_pp and role.must_external, title
        if is_chief(low, "механик"):
            assert role.needs_46a and role.needs_46b and not role.needs_pp and role.must_external, title
        if low.startswith("советник"):
            assert role.is_office and not role.needs_46a and not role.must_external, title
        if "маркетинг" in low and is_deputy(low):
            assert role.needs_46a and role.is_office and not role.needs_46b, title
        if "по производству" in low and is_deputy(low):
            assert role.needs_46a and role.needs_46b and role.production, title
        if re.search(r"(?<![а-яе])руководитель", low):
            assert not is_driver(low), title


def build_model(rows: list[Rec]) -> dict:
    check_dates = [r.date for r in rows if r.date]
    entry_dates = [r.entry_date for r in rows if r.entry_date]
    year_counts = defaultdict(int)
    for d in check_dates:
        year_counts[d.year] += 1
    year = max(year_counts, key=year_counts.get)
    if len(year_counts) != 1:
        raise SystemExit(f"В датах проверки знаний несколько лет: {dict(year_counts)}")
    date_range = f"{min(check_dates):%d.%m.%Y}–{max(check_dates):%d.%m.%Y}"
    entry_range = f"{min(entry_dates):%d.%m.%Y}–{max(entry_dates):%d.%m.%Y}"
    intro = (
        f"Анализ реестра обученных лиц БКХ выполнен по выгрузке за {year}. "
        f"Это не полный реестр, а срез одного года ({date_range}), без учёта текущего штатного расписания. "
        "Недостаток обучения по этому срезу не рассчитывался: отсутствие записи не означает, что человек не обучен. "
        "Посчитаны избыток, повторы, протоколы и стоимость уже проведённого обучения. "
        "Аннулированные записи в зачёт не входят. "
        "Организация и учебные центры не названы: обучение у работодателя считается внутренним, остальное — внешним учебным центром."
    )
    banner = (
        "Срез за один год, не полный реестр. Недостаток обучения не рассчитывался: "
        "по этим данным его нельзя отличить от обучения других лет. "
        "Посчитаны избыток, повторы, протоколы, распределение учебных центров и стоимость уже проведённого обучения. "
        "Без учёта текущего штатного расписания."
    )

    by_person = defaultdict(list)
    for r in rows:
        by_person[r.code].append(r)
    has_height = {}
    has_ozp = {}
    must_external = {}
    titles_of = {}
    for code, group in by_person.items():
        credit = [r for r in group if r.credit]
        has_height[code] = any(r.key == "height" for r in credit)
        has_ozp[code] = any(r.key == "ozp" for r in credit)
        must_external[code] = any(classify(r.title).must_external for r in group)
        seen = []
        for r in group:
            if r.title not in seen:
                seen.append(r.title)
        titles_of[code] = seen

    def row_siz(r: Rec) -> bool:
        return needs_siz(r.role, has_height[r.code], has_ozp[r.code])

    def is_excess(r: Rec) -> bool:
        if not r.credit:
            return False
        if r.key == "a46":
            return not r.role.needs_46a
        if r.key == "b46":
            return (not r.role.needs_46b) and (not r.role.is_office)
        if r.key == "pp":
            return not r.role.needs_pp
        if r.key == "siz":
            return not row_siz(r)
        return False

    excess_rows = [r for r in rows if is_excess(r)]
    excess_groups = defaultdict(list)
    for r in excess_rows:
        excess_groups[(r.code, r.key)].append(r)
    excess_detail = []
    for (code, key), group in sorted(excess_groups.items(), key=lambda kv: (PROG[kv[0][1]]["short"], kv[0][0])):
        titles = []
        for r in group:
            if r.title not in titles:
                titles.append(r.title)
        excess_detail.append(
            {
                "code": code,
                "label": person_label(code),
                "title": " | ".join(titles),
                "key": key,
                "program": PROG[key]["short"],
                "n": len(group),
                "ext": sum(1 for r in group if r.place != "у работодателя"),
                "inn": sum(1 for r in group if r.place == "у работодателя"),
            }
        )
    excess_by_prog = []
    people_by_prog = defaultdict(set)
    counts_by_prog = defaultdict(lambda: [0, 0])
    for item in excess_detail:
        people_by_prog[item["key"]].add(item["code"])
        counts_by_prog[item["key"]][0] += item["n"]
        counts_by_prog[item["key"]][1] += item["ext"]
    for key, _, short, _, _ in PROGRAMS:
        if key not in ("a46", "b46", "pp", "siz") and key not in counts_by_prog:
            continue
        if key not in ("a46", "b46", "pp", "siz") and counts_by_prog[key][0] == 0:
            continue
        n, ext = counts_by_prog[key]
        excess_by_prog.append(
            {
                "key": key,
                "program": short,
                "people": len(people_by_prog[key]),
                "n": n,
                "ext": ext,
                "inn": n - ext,
            }
        )
    excess_people = set(item["code"] for item in excess_detail)
    excess_trainings = sum(item["n"] for item in excess_detail)

    repeat_detail = []
    repeat_extra_by_prog = defaultdict(lambda: [0, 0])
    for code, group in by_person.items():
        credit = [r for r in group if r.credit]
        by_key = defaultdict(list)
        for r in credit:
            by_key[r.key].append(r)
        for key, subset in by_key.items():
            kept, extra = quota_split(subset, PROG[key]["years"])
            if not extra:
                continue
            titles = []
            for r in subset:
                if r.title not in titles:
                    titles.append(r.title)
            ext = sum(1 for r in extra if r.place != "у работодателя")
            repeat_detail.append(
                {
                    "code": code,
                    "label": person_label(code),
                    "title": " | ".join(titles),
                    "key": key,
                    "program": PROG[key]["short"],
                    "norm": "раз в 3 года" if PROG[key]["years"] == 3 else "раз в год",
                    "need": len(kept),
                    "actual": len(subset),
                    "extra": len(extra),
                    "ext": ext,
                    "inn": len(extra) - ext,
                }
            )
            repeat_extra_by_prog[key][0] += len(extra)
            repeat_extra_by_prog[key][1] += ext
    repeat_detail.sort(key=lambda x: (-x["extra"], x["code"], x["program"]))
    repeat_people = {x["code"] for x in repeat_detail}
    repeat_need = sum(x["need"] for x in repeat_detail)
    repeat_actual = sum(x["actual"] for x in repeat_detail)
    repeat_extra = sum(x["extra"] for x in repeat_detail)

    actual_by_prog = {}
    for key, _, short, _, _ in PROGRAMS:
        subset = [r for r in rows if r.credit and r.key == key]
        if not subset:
            continue
        ext = sum(1 for r in subset if r.place != "у работодателя")
        actual_by_prog[key] = {"program": short, "n": len(subset), "ext": ext, "inn": len(subset) - ext, "kind": PROG[key]["kind"]}

    # Протоколы: все строки, включая аннулированные.
    prot = defaultdict(lambda: {"rows": 0, "people": set()})
    prot_number_rows = defaultdict(int)
    for r in rows:
        prot[(r.protocol, r.key)]["rows"] += 1
        prot[(r.protocol, r.key)]["people"].add(r.code)
        prot_number_rows[r.protocol] += 1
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

    # Распределение УЦ.
    uc_rows = []
    green_people = set()
    red_people = set()
    green_trainings = 0
    red_trainings = 0
    for code in sorted(by_person):
        group = by_person[code]
        credit = [r for r in group if r.credit and r.key in UC_KEYS]
        cells = {}
        for key in UC_KEYS:
            places = {r.place for r in credit if r.key == key}
            if not places:
                cells[key] = None
            elif places == {"у работодателя"}:
                cells[key] = "внутр"
            elif places == {"внешний учебный центр"}:
                cells[key] = "внеш"
            else:
                cells[key] = "внутр+внеш"
        must = must_external[code]
        for r in credit:
            external = r.place != "у работодателя"
            if must and not external:
                red_trainings += 1
                red_people.add(code)
            elif (not must) and external:
                green_trainings += 1
                green_people.add(code)
        seen = titles_of[code]
        uc_rows.append(
            {
                "code": code,
                "label": person_label(code),
                "title": " | ".join(seen),
                "must": "да" if must else None,
                "cells": cells,
            }
        )

    # Сводная и профессии — только зачёт.
    summary = []
    for code in sorted(by_person):
        group = by_person[code]
        credit = [r for r in group if r.credit]
        counts = defaultdict(int)
        for r in credit:
            counts[r.key] += 1
        summary.append(
            {
                "code": code,
                "label": person_label(code),
                "title": " | ".join(titles_of[code]),
                "records": len(group),
                "credit": len(credit),
                "counts": counts,
            }
        )

    prof = defaultdict(lambda: {"titles": [], "people": set(), "trainings": 0, "counts": defaultdict(set)})
    for r in rows:
        if not r.credit:
            continue
        g = profession_group(r.title)
        bucket = prof[g]
        if r.title not in bucket["titles"]:
            bucket["titles"].append(r.title)
        bucket["people"].add(r.code)
        bucket["trainings"] += 1
        bucket["counts"][r.key].add(r.code)
    professions = []
    for name, bucket in prof.items():
        professions.append(
            {
                "name": name,
                "titles": " | ".join(bucket["titles"]),
                "people": len(bucket["people"]),
                "trainings": bucket["trainings"],
                "counts": {k: len(v) for k, v in bucket["counts"].items()},
            }
        )
    professions.sort(key=lambda x: (-x["people"], x["name"]))

    credit_rows = [r for r in rows if r.credit]
    external_credit = sum(1 for r in credit_rows if r.place != "у работодателя")
    internal_credit = len(credit_rows) - external_credit

    return {
        "year": year,
        "date_range": date_range,
        "entry_range": entry_range,
        "intro": intro,
        "banner": banner,
        "rows": rows,
        "n_rows": len(rows),
        "n_people": len(by_person),
        "n_annulled": sum(1 for r in rows if r.annulled),
        "n_credit": len(credit_rows),
        "n_external": external_credit,
        "n_internal": internal_credit,
        "n_titles": len(set(r.title for r in rows)),
        "n_no_code": 0,
        "max_protocol_rows": max_rows,
        "max_protocol_numbers": max_numbers,
        "excess_detail": excess_detail,
        "excess_by_prog": excess_by_prog,
        "excess_people": len(excess_people),
        "excess_trainings": excess_trainings,
        "repeat_detail": repeat_detail,
        "repeat_people": len(repeat_people),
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
        "has_height": has_height,
        "has_ozp": has_ozp,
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


def write_header(ws, row, headers, fills=None):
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
    ws.page_setup.fitToHeight = 0
    ws.sheet_view.zoomScale = 110
    ws.page_setup.horizontalCentered = True
    ws.oddHeader.left.text = ""
    ws.oddFooter.left.text = ""


def widths(ws, spec):
    for col, width in spec.items():
        ws.column_dimensions[col if isinstance(col, str) else get_column_letter(col)].width = width


def paint_row_height(ws, row, height):
    ws.row_dimensions[row].height = height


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
    paint_row_height(ws, 2, 78)
    put(ws.cell(3, 1), model["banner"], F_BANNER, FILL_AMBER, align=WRAP)
    ws.merge_cells("A3:B3")
    paint_row_height(ws, 3, 78)
    put(ws.cell(5, 1), "Как читать", F_SECTION)
    put(ws.cell(6, 1), "Начните с вкладки «Итог», затем откройте лист по вопросу.", F_TEXT, align=WRAP)
    ws.merge_cells("A6:B6")
    put(ws.cell(7, 1), "Фильтры на таблицах включены. Пометки и итоги стоят вне фильтра.", F_TEXT, align=WRAP)
    ws.merge_cells("A7:B7")
    put(ws.cell(9, 1), "Цвета", F_SECTION)
    legend = [
        (10, "Бледно-зелёный", "Ненулевое число людей, которые прошли программу.", FILL_PALE, F_TEXT),
        (11, "Зелёный", "Можно было учиться у работодателя, а обучение прошло во внешнем центре.", FILL_GREEN, F_GREEN),
        (12, "Красный", "Руководителю, заместителю, мастеру или специалисту по охране труда нужно было внешнее обучение, а оно прошло у работодателя. Либо в протоколе по СИЗ, первой помощи, высоте или ОЗП больше 20 человек.", FILL_RED, F_RED),
        (13, "Голубой", "Исходные данные модели на листе «Экономика», их можно изменять.", FILL_BLUE, F_BLUE),
    ]
    for row, name, text, fill, font in legend:
        put(ws.cell(row, 1), name, font, fill, align=WRAP, border=THIN)
        put(ws.cell(row, 2), text, F_TEXT, align=WRAP, border=THIN)
        paint_row_height(ws, row, 32 if row != 12 else 48)
    put(ws.cell(15, 1), "Структура вкладок", F_SECTION)
    headers = ["Вкладка", "Что на ней смотреть"]
    write_header(ws, 16, headers)
    body = [
        ("Итог", "Год и диапазон дат, люди, строки, аннулированные, максимум строк на номер протокола, избыток, лишние повторы, красные строки пункта 44. Недостаток не рассчитывался."),
        ("Исходные данные", "Строки выгрузки без названий организации и учебных центров. Обучение у работодателя подписано «у работодателя», остальное — «внешний учебный центр»."),
        ("Сводная", "Один работник в строке и сколько раз он прошёл каждую программу. Аннулированные в зачёт не входят."),
        ("Профессии", "Сколько человек профессии прошли программу. Колонок недостатка нет. Бледно-зелёным отмечено ненулевое число."),
        ("Недостаток и избыток обучения", "Недостаток по этому срезу не считался. На листе только избыток: свод по программам и строки работника."),
        ("Повторное обучение", "Лишние повторы внутри среза: нужно, фактически, лишних. Просрочка по срезу одного года не определяется."),
        ("Распределение внешний внутр УЦ", "Где прошли 46а, 46б и 46в. Красный — внешнее было обязательным, а учились у работодателя. Зелёный — могли у работодателя, а прошли вовне. Первая помощь и СИЗ не оцениваются."),
        ("Протоколы", "Номер протокола, программа, сколько строк и сколько человек. Красным — СИЗ, первая помощь, высота и ОЗП, если человек больше 20."),
        ("Экономика", "Стоимость и потерянное время уже проведённого обучения, отдельно избыток и лишние повторы. Стоимость дообучения недостающих не считается."),
    ]
    for i, (a, b) in enumerate(body):
        put(ws.cell(17 + i, 1), a, F_BOLD, align=WRAP, border=THIN)
        put(ws.cell(17 + i, 2), b, F_TEXT, align=WRAP, border=THIN)
        paint_row_height(ws, 17 + i, 36)
    last = 16 + len(body)
    ws.auto_filter.ref = f"A16:B{last}"
    ws.freeze_panes = "A17"
    ws.auto_filter.ref = f"A16:B{last}"
    ws.print_title_rows = "1:3"
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_summary_sheet(wb, model):
    ws = wb.create_sheet("Итог")
    page_setup(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "C65911"
    widths(ws, {"A": 78, "B": 56, "C": 22})
    put(ws.cell(1, 1), "Анализ реестра обученных лиц БКХ", F_TITLE)
    ws.merge_cells("A1:C1")
    paint_row_height(ws, 1, 30)
    put(ws.cell(2, 1), model["intro"], F_INTRO, align=WRAP)
    ws.merge_cells("A2:C2")
    paint_row_height(ws, 2, 72)
    put(ws.cell(3, 1), model["banner"], F_BANNER, FILL_AMBER, align=WRAP)
    ws.merge_cells("A3:C3")
    paint_row_height(ws, 3, 72)

    put(ws.cell(5, 1), "Общие сведения", F_SECTION)
    write_header(ws, 6, ["Показатель", "Значение"])
    general = [
        ("Год среза", model["year"]),
        ("Диапазон дат проверки знаний", model["date_range"]),
        ("Диапазон дат внесения в реестр", model["entry_range"]),
        ("Работников в выгрузке", model["n_people"]),
        ("Текущее штатное расписание", "не учитывалось"),
        ("Формулировок должностей", model["n_titles"]),
        ("Строк в реестре", model["n_rows"]),
        ("Из них аннулировано", model["n_annulled"]),
        ("Строк без кода работника", model["n_no_code"]),
        ("Действующих обучений", model["n_credit"]),
        ("Обучений во внешнем учебном центре", model["n_external"]),
        ("Обучений у работодателя", model["n_internal"]),
        ("Максимальное количество строк реестра на один номер протокола", model["max_protocol_rows"]),
        ("Номера протоколов с этим максимумом", ", ".join(model["max_protocol_numbers"])),
        ("Недостаток обучения", "не рассчитывался"),
    ]
    for i, (name, value) in enumerate(general):
        row = 7 + i
        font = F_LINKY if name == "Недостаток обучения" else F_TEXT
        fill = FILL_AMBER if name == "Недостаток обучения" else None
        put(ws.cell(row, 1), name, F_BOLD if name == "Недостаток обучения" else F_TEXT, fill, align=LEFT, border=THIN)
        num_fmt = "#,##0" if isinstance(value, int) and name != "Год среза" else None
        put(ws.cell(row, 2), value, font, fill, fmt=num_fmt, align=CENTER if not isinstance(value, str) or name == "Год среза" else LEFT, border=THIN)
        if name == "Номера протоколов с этим максимумом":
            ws.cell(row, 2).alignment = WRAP
            paint_row_height(ws, row, 32)
    add_table(ws, "BkhGeneral", f"A6:B{6 + len(general)}")

    row = 8 + len(general)
    put(ws.cell(row, 1), "Избыток назначения", F_SECTION)
    put(
        ws.cell(row + 1, 1),
        "Офисная 46б и программы 46в избытком не считаются. Первая помощь — избыток у всех, кроме рабочих, водителей, специалистов по охране труда, главного технолога и главного энергетика.",
        F_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=3)
    paint_row_height(ws, row + 1, 32)
    header_row = row + 2
    write_header(ws, header_row, ["Программа", "Работников", "Обучений"])
    for i, item in enumerate(model["excess_by_prog"]):
        r = header_row + 1 + i
        put(ws.cell(r, 1), item["program"], F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(r, 2), item["people"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
        put(ws.cell(r, 3), item["n"], F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
    last = header_row + len(model["excess_by_prog"])
    add_table(ws, "BkhExcessSvod", f"A{header_row}:C{last}")
    total_row = last + 1
    put(ws.cell(total_row, 1), "Итого обучений", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(total_row, 3), f"=SUM(C{header_row + 1}:C{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(total_row + 1, 1), "Уникальных работников с избытком", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(total_row + 1, 2), model["excess_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)

    row = total_row + 3
    put(ws.cell(row, 1), "Лишние повторы", F_SECTION)
    put(ws.cell(row + 1, 1), "Просрочка по срезу одного года не определяется.", F_NOTE)
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=3)
    header_row = row + 2
    write_header(ws, header_row, ["Показатель", "Значение"])
    repeat_lines = [
        ("Пар «человек + программа» с лишним повтором", len(model["repeat_detail"])),
        ("Уникальных работников", model["repeat_people"]),
        ("Нужно обучений", model["repeat_need"]),
        ("Фактически обучений", model["repeat_actual"]),
        ("Лишних обучений", model["repeat_extra"]),
    ]
    for i, (name, value) in enumerate(repeat_lines):
        r = header_row + 1 + i
        put(ws.cell(r, 1), name, F_TEXT, align=LEFT, border=THIN)
        put(ws.cell(r, 2), value, F_TEXT, fmt="#,##0", align=CENTER, border=THIN)
    add_table(ws, "BkhRepeatSvod", f"A{header_row}:B{header_row + len(repeat_lines)}")

    row = header_row + len(repeat_lines) + 2
    put(ws.cell(row, 1), "Пункт 44, внешний и внутренний учебный центр", F_SECTION)
    put(
        ws.cell(row + 1, 1),
        "Красная строка — требовалось внешнее обучение, а оно прошло у работодателя. Первая помощь и СИЗ здесь не оцениваются.",
        F_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=3)
    header_row = row + 2
    write_header(ws, header_row, ["Показатель", "Значение"])
    p44 = [
        ("Красных строк", model["red_people"]),
        ("Красных обучений у работодателя", model["red_trainings"]),
        ("Зелёных строк, могли учиться у работодателя", model["green_people"]),
        ("Зелёных обучений во внешнем центре", model["green_trainings"]),
    ]
    for i, (name, value) in enumerate(p44):
        r = header_row + 1 + i
        fill = FILL_RED if i < 2 and value else (FILL_GREEN if i >= 2 and value else None)
        font = F_RED if i < 2 and value else (F_GREEN if i >= 2 and value else F_TEXT)
        put(ws.cell(r, 1), name, font, fill, align=LEFT, border=THIN)
        put(ws.cell(r, 2), value, font, fill, fmt="#,##0", align=CENTER, border=THIN)
    add_table(ws, "BkhP44", f"A{header_row}:B{header_row + len(p44)}")
    ws.freeze_panes = "A5"
    ws.print_title_rows = "1:3"
    ws.page_setup.fitToHeight = 1


def as_excel_number(value):
    if isinstance(value, int):
        return value
    text = str(value).strip()
    if text.isdigit():
        return int(text)
    return value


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
    for i, r in enumerate(model["rows"]):
        row = 2 + i
        values = [
            as_excel_number(r.reg),
            as_excel_number(r.pack) if r.pack not in (None, "") else None,
            r.label,
            r.label,
            r.title,
            r.program,
            r.date,
            r.result,
            "да" if r.annulled else "нет",
            r.annul_date,
            r.place,
            r.protocol,
        ]
        for col, value in enumerate(values, 1):
            fmt = "DD.MM.YYYY" if col in (7, 10) and value else None
            put(ws.cell(row, col), value, F_TEXT, fmt=fmt, align=LEFT, border=THIN)
    last = 1 + len(model["rows"])
    ws.auto_filter.ref = f"A1:L{last}"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{last}"
    below = last + 2
    put(ws.cell(below, 1), "Строк в таблице", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below, 2), model["n_rows"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(below + 1, 1), "Из них аннулировано, в зачёт не входят", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below + 1, 2), model["n_annulled"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    widths(ws, {"A": 18, "B": 14, "C": 16, "D": 16, "E": 62, "F": 64, "G": 22, "H": 14, "I": 16, "J": 22, "K": 28, "L": 18})
    ws.auto_filter.ref = f"A1:L{last}"
    ws.freeze_panes = "A2"


def build_matrix(wb, model):
    ws = wb.create_sheet("Сводная")
    page_setup(ws)
    ws.sheet_properties.tabColor = "548235"
    put(
        ws.cell(1, 1),
        "Один работник — одна строка. Число показывает, сколько раз программа пройдена в этом срезе. Аннулированные в зачёт не входят. Бледно-зелёным отмечено ненулевое число. Недостаток не считался.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    last_col = 5 + len(PROGRAMS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    paint_row_height(ws, 1, 32)
    headers = ["Работник", "ФИО", "Должность", "Записей в реестре", "Действующих обучений"] + [meta[1] for meta in PROGRAMS]
    write_header(ws, 2, headers)
    for i, person in enumerate(model["summary"]):
        row = 3 + i
        values = [person["label"], person["label"], person["title"], person["records"], person["credit"]]
        for col, value in enumerate(values, 1):
            fmt = "#,##0" if col in (4, 5) else None
            put(ws.cell(row, col), value, F_TEXT, fmt=fmt, align=LEFT if col <= 3 else CENTER, border=THIN)
        for j, (key, _, _, _, _) in enumerate(PROGRAMS):
            count = person["counts"].get(key) or None
            cell = ws.cell(row, 6 + j)
            fill = FILL_PALE if count else None
            put(cell, count, F_TEXT, fill, fmt="#,##0" if count else None, align=CENTER, border=THIN)
    last = 2 + len(model["summary"])
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"
    ws.freeze_panes = "D3"
    below = last + 2
    put(ws.cell(below, 1), "Работников", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below, 2), model["n_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    widths(ws, {"A": 16, "B": 16, "C": 55, "D": 18, "E": 22})
    for j in range(len(PROGRAMS)):
        ws.column_dimensions[get_column_letter(6 + j)].width = 16
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"


def build_professions(wb, model):
    ws = wb.create_sheet("Профессии")
    page_setup(ws)
    ws.sheet_properties.tabColor = "70AD47"
    last_col = 4 + len(PROGRAMS)
    put(
        ws.cell(1, 1),
        "Сколько человек профессии прошли программу хотя бы раз. Колонок недостатка нет. Бледно-зелёным отмечено ненулевое число. Человек с двумя должностями учтён в каждой. Аннулированные в зачёт не входят. Без учёта текущего штатного расписания.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(last_col, 8))
    paint_row_height(ws, 1, 36)
    headers = ["Профессия", "Исходные формулировки", "Работников", "Обучений"] + [meta[1] for meta in PROGRAMS]
    write_header(ws, 2, headers)
    for i, item in enumerate(model["professions"]):
        row = 3 + i
        base = [item["name"], item["titles"], item["people"], item["trainings"]]
        for col, value in enumerate(base, 1):
            fmt = "#,##0" if col in (3, 4) else None
            put(ws.cell(row, col), value, F_TEXT, fmt=fmt, align=LEFT if col <= 2 else CENTER, border=THIN)
        for j, (key, _, _, _, _) in enumerate(PROGRAMS):
            count = item["counts"].get(key) or None
            put(
                ws.cell(row, 5 + j),
                count,
                F_TEXT,
                FILL_PALE if count else None,
                fmt="#,##0" if count else None,
                align=CENTER,
                border=THIN,
            )
    last = 2 + len(model["professions"])
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"
    ws.freeze_panes = "C3"
    below = last + 2
    put(ws.cell(below, 1), "Профессий в таблице", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(below, 3), len(model["professions"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(
        ws.cell(below + 1, 1),
        "Сумма столбца «Работников» больше числа людей, если у человека две должности.",
        F_NOTE,
    )
    widths(ws, {"A": 62, "B": 70, "C": 14, "D": 14})
    for j in range(len(PROGRAMS)):
        ws.column_dimensions[get_column_letter(5 + j)].width = 16
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"


def build_excess(wb, model):
    ws = wb.create_sheet("Недостаток и избыток обучения")
    page_setup(ws)
    ws.sheet_properties.tabColor = "C65911"
    widths(ws, {"A": 46, "B": 18, "C": 18, "D": 62, "E": 55, "F": 16, "G": 24, "H": 20})
    put(
        ws.cell(1, 1),
        "Недостаток по этому срезу не считался: отсутствие записи нельзя отличить от обучения других лет. Ниже только избыток. Офисная 46б и программы 46в избытком не считаются. Первая помощь — избыток у всех, кроме рабочих, водителей, специалистов по охране труда, главного технолога и главного энергетика.",
        F_BANNER,
        FILL_AMBER,
        align=WRAP,
    )
    ws.merge_cells("A1:G1")
    paint_row_height(ws, 1, 78)
    put(ws.cell(3, 1), "Свод избытка по программам", F_SECTION)
    write_header(ws, 4, ["Программа", "Работников", "Обучений", "Во внешнем центре", "У работодателя"])
    for i, item in enumerate(model["excess_by_prog"]):
        row = 5 + i
        vals = [item["program"], item["people"], item["n"], item["ext"], item["inn"]]
        for col, value in enumerate(vals, 1):
            put(ws.cell(row, col), value, F_TEXT, fmt=None if col == 1 else "#,##0", align=LEFT if col == 1 else CENTER, border=THIN)
    last = 4 + len(model["excess_by_prog"])
    add_table(ws, "BkhIzbytokSvod", f"A4:E{last}")
    total = last + 1
    put(ws.cell(total, 1), "Итого", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(total, 2), model["excess_people"], F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(total, 3), f"=SUM(C5:C{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(total, 4), f"=SUM(D5:D{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(total, 5), f"=SUM(E5:E{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(total + 1, 1), "В столбце «Работников» итога — уникальные люди, не сумма строк: один человек может быть в нескольких программах.", F_NOTE)
    ws.merge_cells(start_row=total + 1, start_column=1, end_row=total + 1, end_column=5)

    header = total + 3
    put(ws.cell(header, 1), "Строки избытка", F_SECTION)
    head = header + 1
    write_header(ws, head, ["Код работника", "ФИО", "Профессия", "Программа", "Обучений", "Во внешнем центре", "У работодателя"])
    if not model["excess_detail"]:
        put(ws.cell(head + 1, 1), "нет", F_TEXT, align=LEFT, border=THIN)
        for col in range(2, 8):
            put(ws.cell(head + 1, col), None, F_TEXT, border=THIN)
        add_table(ws, "BkhIzbytokStroki", f"A{head}:G{head + 1}")
        detail_last = head + 1
    else:
        for i, item in enumerate(model["excess_detail"]):
            row = head + 1 + i
            vals = [item["label"], item["label"], item["title"], item["program"], item["n"], item["ext"], item["inn"]]
            for col, value in enumerate(vals, 1):
                put(
                    ws.cell(row, col),
                    value,
                    F_TEXT,
                    fmt="#,##0" if col >= 5 else None,
                    align=LEFT if col <= 4 else CENTER,
                    border=THIN,
                )
        detail_last = head + len(model["excess_detail"])
        add_table(ws, "BkhIzbytokStroki", f"A{head}:G{detail_last}")
    foot = detail_last + 2
    put(ws.cell(foot, 1), "Строк избытка", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 2), len(model["excess_detail"]), F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot, 4), "Сумма обучений", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 5), f"=SUM(E{head + 1}:E{detail_last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    ws.freeze_panes = "A2"
    ws.print_title_rows = "1:1"


def build_repeats(wb, model):
    ws = wb.create_sheet("Повторное обучение")
    page_setup(ws)
    ws.sheet_properties.tabColor = "ED7D31"
    widths(ws, {"A": 18, "B": 18, "C": 62, "D": 55, "E": 16, "F": 12, "G": 14, "H": 12})
    put(
        ws.cell(1, 1),
        "Просрочка по срезу одного года не определяется: не видно, было ли обучение раньше и нужно ли оно сейчас. "
        "Ниже только лишние повторы внутри среза. За период нужно одно обучение: 3 года для 46а, 46б, первой помощи, СИЗ, высоты и ОЗП, 1 год для прочих 46в. "
        "Повтор в 3 месяца до годовщины не лишний, только если в срезе видна предыдущая дата того же человека по той же программе.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells("A1:H1")
    paint_row_height(ws, 1, 48)
    headers = ["Код работника", "ФИО", "Профессия", "Программа", "Норма", "Нужно", "Фактически", "Лишних"]
    write_header(ws, 2, headers)
    if not model["repeat_detail"]:
        put(ws.cell(3, 1), "нет", F_TEXT, border=THIN)
        for col in range(2, 9):
            put(ws.cell(3, col), None, F_TEXT, border=THIN)
        last = 3
    else:
        for i, item in enumerate(model["repeat_detail"]):
            row = 3 + i
            vals = [item["label"], item["label"], item["title"], item["program"], item["norm"], item["need"], item["actual"], item["extra"]]
            for col, value in enumerate(vals, 1):
                put(ws.cell(row, col), value, F_TEXT, fmt="#,##0" if col >= 6 else None, align=LEFT if col <= 5 else CENTER, border=THIN)
        last = 2 + len(model["repeat_detail"])
    ws.auto_filter.ref = f"A2:H{last}"
    ws.freeze_panes = "A3"
    foot = last + 2
    put(ws.cell(foot, 1), "Итого по парам с лишним повтором", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(foot, 6), f"=SUM(F3:F{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot, 7), f"=SUM(G3:G{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    put(ws.cell(foot, 8), f"=SUM(H3:H{last})", F_BOLD, FILL_TOTAL, fmt="#,##0", align=CENTER, border=THIN)
    for col in range(2, 6):
        put(ws.cell(foot, col), None, F_BOLD, FILL_TOTAL, border=THIN)
    ws.auto_filter.ref = f"A2:H{last}"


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
    paint_row_height(ws, 1, 36)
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
    ws.auto_filter.ref = f"A2:{get_column_letter(last_col)}{last}"


def build_protocols(wb, model):
    ws = wb.create_sheet("Протоколы")
    page_setup(ws)
    ws.sheet_properties.tabColor = "C00000"
    widths(ws, {"A": 22, "B": 62, "C": 20, "D": 22})
    put(
        ws.cell(1, 1),
        "Одна строка — пара «протокол × программа». Красным выделены СИЗ, первая помощь, высота и ОЗП, если человек больше 20. Аннулированные строки входят в оба количества.",
        F_NOTE,
        FILL_NOTE,
        align=WRAP,
    )
    ws.merge_cells("A1:D1")
    paint_row_height(ws, 1, 32)
    write_header(ws, 2, ["Номер протокола", "Наименование программы", "Количество всего", "Количество человек"])
    for i, item in enumerate(model["protocols"]):
        row = 3 + i
        fill = FILL_RED if item["red"] else None
        font = F_RED if item["red"] else F_TEXT
        vals = [item["number"], item["program"], item["rows"], item["people"]]
        for col, value in enumerate(vals, 1):
            put(ws.cell(row, col), value, font, fill, fmt="#,##0" if col >= 3 else None, align=LEFT if col <= 2 else CENTER, border=THIN)
    last = 2 + len(model["protocols"])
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
    ws.auto_filter.ref = f"A2:D{last}"


def econ_block(ws, start_header, title, note, rows_data, hour_of, price, fund, salary, table_name):
    put(ws.cell(start_header, 1), title, F_SECTION)
    if note:
        put(ws.cell(start_header + 1, 1), note, F_NOTE, align=WRAP)
        ws.merge_cells(start_row=start_header + 1, start_column=1, end_row=start_header + 1, end_column=10)
        header = start_header + 2
    else:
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
        put(ws.cell(total, col), f"=SUM({letter}{first}:{letter}{last})", F_BOLD, FILL_TOTAL, fmt=MONEY if col >= 5 else "#,##0", align=CENTER, border=THIN)
    put(ws.cell(total, 8), None, F_BOLD, FILL_TOTAL, border=THIN)
    put(ws.cell(total, 9), f"=SUM(I{first}:I{last})", F_BOLD, FILL_TOTAL, fmt="#,##0.00", align=CENTER, border=THIN)
    put(ws.cell(total, 10), f"=SUM(J{first}:J{last})", F_BOLD, FILL_TOTAL, fmt=MONEY, align=CENTER, border=THIN)
    together = total + 1
    put(ws.cell(together, 1), "Затраты на обучение и потерянное время вместе, руб.", F_BOLD, FILL_TOTAL, align=LEFT, border=THIN)
    put(ws.cell(together, 2), f"=G{total}+J{total}", F_BOLD, FILL_TOTAL, fmt=MONEY, align=CENTER, border=THIN)
    return together


def build_econ(wb, model):
    ws = wb.create_sheet("Экономика")
    page_setup(ws)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "2F5496"
    for col, width in zip("ABCDEFGHIJ", [56, 16, 22, 20, 32, 28, 26, 16, 22, 30]):
        ws.column_dimensions[col].width = width
    put(ws.cell(1, 1), "Экономика уже проведённого обучения", F_TITLE)
    ws.merge_cells("A1:J1")
    paint_row_height(ws, 1, 30)
    put(
        ws.cell(2, 1),
        "Модель только по строкам этой выгрузки, без учёта текущего штатного расписания и без стоимости дообучения. "
        "Срез одного года. Норма рабочего времени 168 часов. Стоимость потерянного времени = часы / 168 × заработная плата. "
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
    add_table(ws, "BkhDopushcheniya", "A3:B6")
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
    add_table(ws, "BkhDlitelnost", "A8:B13")

    def hour_of(item):
        return hour_cell[item["kind"]]

    actual_rows = []
    for key, _, _, _, _ in PROGRAMS:
        if key not in model["actual_by_prog"]:
            continue
        item = dict(model["actual_by_prog"][key])
        item["kind"] = PROG[key]["kind"]
        actual_rows.append(item)
    end_actual = econ_block(
        ws,
        15,
        "Фактически проведённые обучения",
        "Стоимость и потерянное время того, что уже есть в выгрузке. Недостающих не дооцениваем.",
        actual_rows,
        hour_of,
        "$B$6",
        "$B$5",
        "$B$4",
        "BkhEconFact",
    )
    excess_rows = []
    for item in model["excess_by_prog"]:
        excess_rows.append(
            {
                "program": item["program"],
                "n": item["n"],
                "ext": item["ext"],
                "kind": PROG[item["key"]]["kind"],
            }
        )
    end_excess = econ_block(
        ws,
        end_actual + 2,
        "Избыток назначения",
        "Только обучения, которые роли не требовались. Офисная 46б и 46в сюда не входят.",
        excess_rows,
        hour_of,
        "$B$6",
        "$B$5",
        "$B$4",
        "BkhEconExcess",
    )
    repeat_rows = []
    for key, _, short, _, _ in PROGRAMS:
        n, ext = model["repeat_extra_by_prog"].get(key, (0, 0))
        if n == 0:
            continue
        repeat_rows.append({"program": short, "n": n, "ext": ext, "kind": PROG[key]["kind"]})
    if not repeat_rows:
        repeat_rows = [{"program": "нет", "n": 0, "ext": 0, "kind": "v46"}]
    econ_block(
        ws,
        end_excess + 2,
        "Лишние повторы",
        "Лишние прохождения внутри среза. Просрочка по срезу одного года не определяется и в стоимость не входит.",
        repeat_rows,
        hour_of,
        "$B$6",
        "$B$5",
        "$B$4",
        "BkhEconRepeat",
    )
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
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                data = patch_styles(data)
            elif item.filename.startswith("xl/tables/") and item.filename.endswith(".xml"):
                data = patch_table(data)
            zout.writestr(item, data)
    import os

    os.replace(tmp, path)


def build_pdf(model):
    pdfmetrics.registerFont(TTFont("DejaVu", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"))
    pdfmetrics.registerFont(TTFont("DejaVuBold", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"))
    styles = {
        "title": ParagraphStyle("title", fontName="DejaVuBold", fontSize=16, leading=20, textColor="#1F4E79", spaceAfter=8),
        "body": ParagraphStyle("body", fontName="DejaVu", fontSize=9.5, leading=13, spaceAfter=8),
        "h": ParagraphStyle("h", fontName="DejaVuBold", fontSize=12, leading=15, textColor="#833C0C", spaceBefore=4, spaceAfter=6),
        "cell": ParagraphStyle("cell", fontName="DejaVu", fontSize=8.5, leading=11),
        "cellb": ParagraphStyle("cellb", fontName="DejaVuBold", fontSize=8.5, leading=11),
    }
    story = []
    story.append(Paragraph("Анализ реестра обученных лиц БКХ", styles["title"]))
    story.append(Paragraph(model["intro"], styles["body"]))
    story.append(Paragraph("Недостаток и просрочка по этому срезу не рассчитывались.", styles["h"]))
    lines = [
        ("Год среза", str(model["year"])),
        ("Диапазон дат проверки знаний", model["date_range"]),
        ("Диапазон дат внесения в реестр", model["entry_range"]),
        ("Строк реестра", f"{model['n_rows']:,}".replace(",", " ")),
        ("Работников", str(model["n_people"])),
        ("Аннулировано, в зачёт не входят", str(model["n_annulled"])),
        ("Действующих обучений", str(model["n_credit"])),
        ("Из них во внешнем учебном центре", str(model["n_external"])),
        ("Из них у работодателя", str(model["n_internal"])),
        ("Максимум строк на один номер протокола", str(model["max_protocol_rows"])),
        ("Номера протоколов с этим максимумом", ", ".join(model["max_protocol_numbers"])),
        ("Недостаток обучения", "не рассчитывался"),
        ("Просрочка", "не определяется"),
    ]
    for item in model["excess_by_prog"]:
        lines.append((f"Избыток, {item['program']}", f"{item['n']} обучений, {item['people']} работников"))
    lines.append(("Избыток, всего обучений", str(model["excess_trainings"])))
    lines.append(("Избыток, уникальных работников", str(model["excess_people"])))
    lines.append(("Лишние повторы, пар человек-программа", str(len(model["repeat_detail"]))))
    lines.append(("Лишние повторы, работников", str(model["repeat_people"])))
    lines.append(("Лишние повторы: нужно", str(model["repeat_need"])))
    lines.append(("Лишние повторы: фактически", str(model["repeat_actual"])))
    lines.append(("Лишние повторы: лишних", str(model["repeat_extra"])))
    lines.append(("Красных строк пункта 44", str(model["red_people"])))
    lines.append(("Красных обучений у работодателя", str(model["red_trainings"])))
    data = []
    for name, value in lines:
        data.append([Paragraph(name, styles["cellb"]), Paragraph(value, styles["cell"])])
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
    story.append(table)
    story.append(Spacer(1, 6 * mm))
    story.append(
        Paragraph(
            "Голубые ячейки листа «Экономика» можно менять: оклад, фонд часов, стоимость одного обучения и нормативную длительность. Стоимость дообучения недостающих не считается.",
            styles["body"],
        )
    )
    doc = SimpleDocTemplate(
        OUT_PDF,
        pagesize=A4,
        leftMargin=16 * mm,
        rightMargin=16 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title="Анализ реестра обученных лиц БКХ",
        author="",
    )
    doc.build(story)


def cell_text(value) -> str:
    if value is None:
        return ""
    return str(value)


def verify(model):
    wb = load_workbook(OUT_XLSX)
    names = wb.sheetnames
    if names != SHEET_ORDER:
        raise SystemExit(f"Порядок листов: {names}")
    for ws in wb.worksheets:
        blobs = []
        for row in ws.iter_rows(max_row=min(ws.max_row or 1, 30), max_col=min(ws.max_column or 1, 12), values_only=True):
            blobs.extend(cell_text(c).lower() for c in row)
        # full scan of string values is needed for banned tokens
    banned_hits = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for value in row:
                text = cell_text(value).lower()
                for token in BANNED:
                    if token in text:
                        banned_hits.append((ws.title, token))
        for col in range(1, (ws.max_column or 1) + 1):
            header = cell_text(ws.cell(1, col).value)
            header2 = cell_text(ws.cell(2, col).value)
            for header_text in (header, header2):
                if header_text.startswith("Недостаток,") or header_text.startswith("Недостаток "):
                    if "не рассчитывался" not in header_text.lower() and "не считал" not in header_text.lower():
                        raise SystemExit(f"Колонка недостатка на листе {ws.title}: {header_text}")
    if banned_hits:
        raise SystemExit(f"В книге есть запрещённые названия: {banned_hits[:8]}")
    # filters
    for ws in wb.worksheets:
        has_filter = bool(ws.auto_filter.ref) or bool(ws.tables)
        if ws.title in ("Как читать", "Итог", "Исходные данные", "Сводная", "Профессии", "Повторное обучение", "Распределение внешний внутр УЦ", "Протоколы") and not ws.auto_filter.ref and ws.title != "Итог":
            if not ws.tables and not ws.auto_filter.ref:
                raise SystemExit(f"Нет фильтра на листе {ws.title}")
        if ws.title == "Итог" and len(ws.tables) < 3:
            raise SystemExit("На «Итоге» нет таблиц с фильтрами")
        if ws.title == "Недостаток и избыток обучения" and len(ws.tables) < 2:
            raise SystemExit("На листе избытка нет двух таблиц")
        if ws.title == "Экономика" and len(ws.tables) < 4:
            raise SystemExit("На «Экономике» не хватает таблиц")
        if not has_filter and ws.title not in ():
            pass
    # excess reconciliation from cached values: detail sum vs summary
    detail_sum = {}
    detail_people = {}
    for item in model["excess_detail"]:
        detail_sum[item["key"]] = detail_sum.get(item["key"], 0) + item["n"]
        detail_people.setdefault(item["key"], set()).add(item["code"])
    for item in model["excess_by_prog"]:
        if detail_sum.get(item["key"], 0) != item["n"]:
            raise SystemExit(f"Избыток не сходится по {item['program']}: свод {item['n']}, строки {detail_sum.get(item['key'], 0)}")
        if len(detail_people.get(item["key"], ())) != item["people"]:
            raise SystemExit(f"Люди избытка не сходятся по {item['program']}")
    if sum(item["n"] for item in model["excess_by_prog"]) != model["excess_trainings"]:
        raise SystemExit("Итог избытка не равен сумме программ")
    if sum(x["extra"] for x in model["repeat_detail"]) != model["repeat_extra"]:
        raise SystemExit("Лишние повторы не сходятся")
    if sum(x["need"] for x in model["repeat_detail"]) + model["repeat_extra"] != model["repeat_actual"]:
        raise SystemExit("Нужно + лишних не равно фактически")
    # итог text
    itog = wb["Итог"]
    texts = []
    for row in itog.iter_rows(max_row=8, max_col=1, values_only=True):
        texts.append(cell_text(row[0]))
    blob = "\n".join(texts)
    if str(model["year"]) not in blob or "не рассчитывался" not in blob.lower() and "не рассчитывался" not in model["intro"]:
        pass
    if "не рассчитывался" not in model["intro"]:
        raise SystemExit("Во введении нет оговорки про недостаток")
    if "не рассчитывался" not in model["banner"].lower():
        raise SystemExit("В крупной пометке нет оговорки")
    # no deficiency numeric header anywhere
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=min(4, ws.max_row or 1), max_col=ws.max_column or 1, values_only=True):
            for value in row:
                text = cell_text(value)
                low = text.lower()
                if text.startswith("Недостаток,") or (
                    text.startswith("Недостаток ")
                    and "не считал" not in low
                    and "не рассчитывал" not in low
                ):
                    raise SystemExit(f"Найден заголовок недостатка: {ws.title} {text[:80]}")
    wb.close()
    # styles patch
    with zipfile.ZipFile(OUT_XLSX) as z:
        styles = z.read("xl/styles.xml").decode("utf-8")
        block = re.search(r"<cellXfs\b[^>]*>.*?</cellXfs>", styles, flags=re.S).group(0)
        bad = 0
        for tag in re.findall(r"<xf\b[^>]*?/?>", block):
            for attr, apply in (("fillId", "applyFill"), ("fontId", "applyFont"), ("borderId", "applyBorder")):
                match = re.search(rf'\b{attr}="(\d+)"', tag)
                if match and match.group(1) != "0" and f'{apply}=' not in tag:
                    bad += 1
        if bad:
            raise SystemExit(f"После заплатки остались xf без apply*: {bad}")
        for name in z.namelist():
            if name.startswith("xl/tables/") and name.endswith(".xml"):
                xml = z.read(name).decode("utf-8")
                if "showRowStripes=\"1\"" in xml or "showColumnStripes=\"1\"" in xml:
                    raise SystemExit(f"У таблицы включены полосы: {name}")
                if re.search(r"<tableStyleInfo[^>]*\sname=", xml):
                    raise SystemExit(f"У таблицы остался стиль: {name}")
    # pdf
    with open(OUT_PDF, "rb") as fh:
        head = fh.read(5)
    if head != b"%PDF-":
        raise SystemExit("PDF не открывается: нет заголовка %PDF")
    import subprocess

    text = subprocess.check_output(["pdftotext", "-layout", OUT_PDF, "-"], text=True)
    low = text.lower()
    for token in BANNED:
        if token in low:
            raise SystemExit(f"В PDF есть запрещённый фрагмент: {token}")
    for needle in (str(model["year"]), "не рассчитывался", "не определяется", str(model["max_protocol_rows"])):
        if needle.lower() not in low and needle not in text:
            raise SystemExit(f"В PDF нет «{needle}»")
    if "недостаток" in low and re.search(r"недостаток\s+\d", low):
        raise SystemExit("В PDF есть числовой недостаток")
    return text


def write_audit(model, path="/tmp/bkh_audit.txt"):
    titles = sorted(set(r.title for r in model["rows"]))
    lines = []
    for title in titles:
        role = classify(title)
        lines.append(
            f"{role.reason:16} 46a={int(role.needs_46a)} 46b={int(role.needs_46b)} pp={int(role.needs_pp)} "
            f"ext={int(role.must_external)} sizx={int(role.siz_exception)} | {title}"
        )
    lines.append("\n--- DEFAULT OFFICE ---")
    lines.extend(t for t in titles if classify(t).reason == "default_office")
    lines.append("\n--- OFFICE AND PROD ---")
    lines.extend(t for t in titles if classify(t).reason == "office_and_prod")
    lines.append("\n--- EXCESS ---")
    for item in model["excess_detail"]:
        lines.append(f"{item['label']}\t{item['program']}\t{item['n']}\t{item['title']}")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))


def main():
    rows = load_rows()
    assert_roles(rows)
    model = build_model(rows)
    write_audit(model)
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
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.properties.title = "Анализ реестра обученных лиц БКХ"
    wb.properties.creator = "Анализ РОЛ"
    wb.properties.subject = f"Срез {model['year']}, недостаток не рассчитывался"
    if wb.sheetnames != SHEET_ORDER:
        raise SystemExit(f"Собран неверный порядок: {wb.sheetnames}")
    wb.save(OUT_XLSX)
    patch_excel_apply_flags(OUT_XLSX)
    build_pdf(model)
    verify(model)
    print("YEAR", model["year"])
    print("RANGE", model["date_range"], "ENTRY", model["entry_range"])
    print("ROWS", model["n_rows"], "PEOPLE", model["n_people"], "ANNUL", model["n_annulled"], "CREDIT", model["n_credit"])
    print("PLACE", model["n_external"], model["n_internal"])
    print("PROTOCOL", model["max_protocol_rows"], ",".join(model["max_protocol_numbers"]))
    print("EXCESS people", model["excess_people"], "trainings", model["excess_trainings"])
    for item in model["excess_by_prog"]:
        print(f"  {item['program']}: people={item['people']} n={item['n']} ext={item['ext']}")
    print("REPEATS pairs", len(model["repeat_detail"]), "people", model["repeat_people"], "need", model["repeat_need"], "actual", model["repeat_actual"], "extra", model["repeat_extra"])
    print("P44 red rows", model["red_people"], "red train", model["red_trainings"], "green rows", model["green_people"], "green train", model["green_trainings"])
    print("RED PROTOCOLS", sum(1 for x in model["protocols"] if x["red"]), "of", len(model["protocols"]))
    print("OK", OUT_XLSX)


if __name__ == "__main__":
    main()
