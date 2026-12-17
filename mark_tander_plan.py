# -*- coding: utf-8 -*-
"""Несоответствия плана обучения по ОТ «Тандер и ГК».

План (матрица назначения), не реестр. Существующие книги РОЛ не читает и не пишет.
"""

from __future__ import annotations

import re
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SOURCE = (
    "/cursor/stores/bc-7e1f2cc1-4c9a-4ac6-b172-1a8100ae9b83/uploads/"
    "Расчетчик обучения по ОТ Тандер и ГК.xlsx"
)
OUT = "/agent/repos/-/Несоответствия плана ОТ Тандер.xlsx"

NAVY = "1F4E79"
GREEN = "C6EFCE"
GREEN_FONT = "006100"
RED = "FFC7CE"
RED_FONT = "9C0006"
WHITE = "FFFFFF"
ZEBRA = "F7F9FB"

THIN = Border(
    left=Side(style="thin", color="D0D7E2"),
    right=Side(style="thin", color="D0D7E2"),
    top=Side(style="thin", color="D0D7E2"),
    bottom=Side(style="thin", color="D0D7E2"),
)
FONT = "Calibri"
F_TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
F_TEXT = Font(name=FONT, size=11, color="1A1A1A")
F_BOLD = Font(name=FONT, size=11, bold=True, color="1A1A1A")
F_HEADER = Font(name=FONT, size=10, bold=True, color=WHITE)
F_SMALL = Font(name=FONT, size=10, color="1A1A1A")
F_GREEN = Font(name=FONT, size=10, color=GREEN_FONT)
F_RED = Font(name=FONT, size=10, color=RED_FONT)
FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_GREEN = PatternFill("solid", fgColor=GREEN)
FILL_RED = PatternFill("solid", fgColor=RED)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA)
WRAP = Alignment(wrap_text=True, vertical="center", horizontal="left")
LEFT = Alignment(vertical="center", horizontal="left", wrap_text=False)
CENTER = Alignment(vertical="center", horizontal="center", wrap_text=True)

SITE_BLOCKS = {"ГМ", "ММ", "МК", "МА", "МС", "РЦ", "Даркстор", "ХД ТТ", "МО", "УК", "ХД РЦ"}

# Стебель «водитель» внутри «руководитель» и «производитель» водителем не является.
DRIVER_RE = re.compile(r"(?<!руко)(?<!из)водитель")
# «руководителя» пишется без мягкого знака, поэтому стебель «руководител».
HEAD_RE = re.compile(r"(?<![а-яе])(начальник|руководител|заведующ|директор|управляющ)")
DEPUTY_RE = re.compile(r"(?<![а-яе])заместител|(?<![а-яе])зам(?:\.|(?![а-яе]))")
MASTER_RE = re.compile(r"(?<![а-яе])мастер(?!ск)")
CHIEF_ENGINEER_RE = re.compile(r"главн\w*\s+инженер")
CHIEF_POWER_RE = re.compile(r"главн\w*\s+энергетик|главн\w*\s+инженер-энергетик|главн\w*\s+инженер по энергетике")
CHIEF_MECH_RE = re.compile(r"главн\w*\s+механик|главн\w*\s+инженер-механик")
CHIEF_TECH_RE = re.compile(r"главн\w*\s+технолог|главн\w*\s+инженер-технолог")

SPECIALIST_WORD = re.compile(
    r"(?<![а-я])("
    r"инженер|технолог|механик|конструктор|проектировщик|метролог|химик|"
    r"эксперт|менеджер|специалист|директор|начальник|руководитель|мастер|техник|"
    r"координатор|инспектор|диспетчер|управляющ|заведующ|провизор|фармацевт|товаровед"
    r")(?![а-я])"
)
WORKER_RE = re.compile(
    r"(?<![а-я])("
    r"оператор|электрослесар|слесар|электромонтер|электрогазосвар|электросвар|"
    r"сварщик|машинист|станочник|автоэлектрик|монтажник|формовщик|"
    r"кладовщик|бригадир|лаборант|плотник|бетонщик|"
    r"токар|кузнец|повар|сторож|кочегар|пекар|мойщик|уборщик|стропальщик|"
    r"продавец|кассир|грузчик|фасовщик|сборщик|приемщик|комплектовщик|"
    r"кондитер|кулинар|корневщик|пивовар|слотчик|оклейщик|учетчик|техслужащ|"
    r"садовник|электрик|электромеханик|наладчик|"
    r"рабоч"
    r")"
)

# Явный офис из правил книг. Срабатывает, только если роль не выведена на площадку.
OFFICE_RE = re.compile(
    r"экономист|юрист|юрисконсульт|архивар|заработн|"
    r"делопроизводитель|секретар|маркетолог|маркетинг|финансист|финанс|налог|"
    r"программист|разработчик|системн\w*\s+администратор|"
    r"переводчик|офис-менеджер|офис менеджер|"
    r"менеджер по работе с клиентами|аккаунт-менеджер|"
    r"аналитик|методолог|ассессор|ревизор|"
    r"call-центр|call центра|колл-центр|оспариван|"
    r"бухгалтер|кадр|кадровик|персонал|"
    r"дизайнер|редактор|копирайт|иллюстратор|"
    r"hr\b|рекрутер|"
    r"закуп|"
    r"контроллер|контролер|"
    r"ассистент|"
    r"советник"
)

SITE_RE = re.compile(
    r"кладовщик|(?<![а-я])электрик|электромонт|электромеханик|"
    r"техник по эксплуатации|(?<![а-я])механик(?![а-я])|"
    r"начальник смены|старший смены|"
    r"(?<![а-я])технолог(?![а-я])|(?<![а-я])энергетик(?![а-я])|"
    r"(?<![а-я])ремонт|лаборатор|лаборант|"
    r"дежурн\w*\s+инженер|"
    r"слесар|сварщ|наладчик|монтажник|сантехник|"
    r"(?<![а-я])кип(?![а-я])|кипиа|котельн|холодильн|холодоснаб|"
    r"пожарн|противопожарн|"
    r"промышленн\w*\s+безопасност|"
    r"строитель(?!н)|инженер-строитель|"
    r"директор магазина|гипермаркет|управляющ\w*\s+магазин|"
    r"заведующ|"
    r"товаровед|(?<![а-я])провизор(?![а-я])|(?<![а-я])фармацевт(?![а-я])|"
    r"торгового зала|торговый зал|"
    r"администратор магазина|администратор ма\b|администратор ук|администратор трц|"
    r"диспетчер|"
    r"(?<!руко)(?<!из)водитель|"
    r"рабочий по |"
    r"садовник|"
    r"супервайзер|"
    r"логист по доставке|"
    r"сборщик|кулинар|(?<![а-я])пекар|(?<![а-я])повар|"
    r"охране труда|охраны труда|"
    r"пищевому и технологическому|торговому оборудованию|технологическому оборудованию|"
    r"энергоцентр|очистн|видеонаблюден|телеметрич|"
    r"дорожного движения|"
    r"системотехник|"
    r"прототипист"
)

KITCHEN_RE = re.compile(
    r"повар|буфетчик|(?<![а-я])пекар|кондитер|кулинар|тестомес|мойщик"
)
SELLER_RE = re.compile(r"продавец|работник торгового зала")
SELLER_KEEP_SIZ_RE = re.compile(r"грузчик|водитель|кладовщик|слесар|электр|свар")
BUS_RE = re.compile(r"автобус|категори[яи]\s*d|категори[яи]\s*д")
LAUNDRY_RE = re.compile(r"прачеч|стиральн|стирк")
MAID_RE = re.compile(r"горничн")
CLERK_RE = re.compile(r"клерк|делопроизводитель")

IT_RE = re.compile(
    r"(?<![а-яa-z])ml(?![а-яa-z])|ux|ui\b|devops|frontend|backend|"
    r"программ|разработчик|данных|аналитик данных|"
    r"системн\w*\s+администратор|базы данных|1с\b|sap\b"
)

CORP_DIRECTOR_RE = re.compile(
    r"финанс|налог|маркет|персонал|кадр|юридическ|корпоратив|"
    r"стратег|инвестиц|контроллинг|лицензир|закуп|"
    r"коммерческ|академи|эффективност|"
    r"цифров|информацион|\bит\b|по ит|"
    r"связ(ям|и) с инвестор|внешн\w*\s+коммуникац|внешней политике|"
    r"некоммерческ|планирован|пополнен|"
    r"категор|"
    r"цепочк|"
    r"бизнес-групп|бизнес-формат|"
    r"генеральн|"
    r"устойчив|"
    r"новых инициатив|корпоративному управлению|"
    r"энергосбыт|"
    r"арт-директор|"
    r"по формату(?!а)|директор формата|"
    r"департамент|дирекции|"
    r"операционным технологиям|"
    r"безопасности формат|по безопасности|"
    r"контролл"
)


def norm(title: str) -> str:
    s = str(title or "").replace("ё", "е").replace("Ё", "Е").lower()
    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def is_driver(low: str) -> bool:
    return DRIVER_RE.search(low) is not None


def is_head(low: str) -> bool:
    if low.startswith("помощник ") or low.startswith("секретарь ") or low.startswith("ассистент "):
        return False
    if "исполнительный ассистент" in low:
        return False
    return HEAD_RE.search(low) is not None


def is_deputy(low: str) -> bool:
    if low.startswith("помощник ") or low.startswith("секретарь "):
        return False
    if re.search(r"(?<![а-яе])заместител", low):
        return True
    return re.search(r"(?<![а-яе])зам(?:\.|(?![а-яе]))", low) is not None


def is_master(low: str) -> bool:
    # «Скрам-мастер» — роль в разработке, не мастер на площадке.
    if "скрам" in low or "scrum" in low:
        return False
    return MASTER_RE.search(low) is not None


def is_ot_title(low: str) -> bool:
    if "охране труда" in low or "охраны труда" in low or "охрана труда" in low:
        return True
    # «ОТ» рядом с ПБ: инженер по ПБ и ОТ. Голое «от» не берём.
    if re.search(r"(?<![а-я])от(?![а-я])", low) and re.search(r"(?<![а-я])пб(?![а-я])|промышленн", low):
        return True
    return False


def is_chief_engineer(low: str) -> bool:
    return CHIEF_ENGINEER_RE.search(low) is not None


def is_chief_power(low: str) -> bool:
    if CHIEF_POWER_RE.search(low):
        return True
    return "главн" in low and "энергетик" in low


def is_chief_mechanic(low: str) -> bool:
    return CHIEF_MECH_RE.search(low) is not None


def is_chief_technologist(low: str) -> bool:
    return CHIEF_TECH_RE.search(low) is not None


def explicit_office(low: str) -> bool:
    if re.search(r"call|колл-центр|колл центр|оспариван", low):
        return True
    if re.search(r"помощник директора|помощник руководителя", low):
        return True
    if "лояльност" in low:
        return True
    if OFFICE_RE.search(low):
        return True
    if re.search(r"менеджер по проектам|менеджер проектов|проектный менеджер", low):
        return True
    if "инженер по планированию" in low:
        return True
    if re.search(r"специалист поддержки|поддержки пользователей|поддержк\w*\s+пользовател", low):
        return True
    if re.search(r"персональн\w*\s+менеджер", low):
        return True
    return False


def it_role(low: str) -> bool:
    if "системн" in low and "администратор" in low:
        return True
    return IT_RE.search(low) is not None


def corporate_director(low: str) -> bool:
    if not re.search(r"директор|управляющ", low):
        return False
    if re.search(r"магази|гипермаркет", low):
        return False
    if re.search(r"операционн", low) and "операционным технологиям" not in low:
        return False
    return CORP_DIRECTOR_RE.search(low) is not None


def operational_director(low: str, block: str) -> bool:
    if not re.search(r"директор|управляющ", low):
        return False
    if re.search(r"магази|гипермаркет", low):
        return True
    if re.search(r"операционн", low) and "операционным технологиям" not in low:
        return True
    if corporate_director(low):
        return False
    if re.search(r"филиал|округа|округов|распределительн", low):
        return True
    if re.search(r"директор группы", low) and "бизнес" not in low:
        return True
    if low in {"директор", "директор-стажер", "директор-практикант"} and block in SITE_BLOCKS:
        return True
    if "управляющий директор" in low:
        return True
    return False


def chief_engineer_on_site(low: str) -> bool:
    if not is_chief_engineer(low):
        return False
    if re.search(r"эксплуатац|ремонт|пожарн|охран|холод|энерг|технолог|оборудован|энергоцентр", low):
        return True
    # Сметчик, генплан, проект, конструктор, автоматизация без площадки — офисная инженерная роль.
    if re.search(r"сметчик|генерального плана|конструктор|автоматизац", low):
        return False
    if re.search(r"инфраструктур", low) and "эксплуатац" not in low:
        return False
    if re.search(r"проект", low) and not re.search(r"пожарн|охран|холод|энерг|ремонт|оборудован", low):
        return False
    return True


def kitchen(low: str) -> bool:
    if not KITCHEN_RE.search(low):
        return False
    if "лаборатор" in low:
        return False
    # Главный технолог и инженер кухни остаются производственной ролью: СИЗ им положена.
    if re.search(r"технолог|инженер|директор|начальник|руководител", low):
        return False
    return True


def seller_no_siz(low: str) -> bool:
    if not SELLER_RE.search(low):
        return False
    stripped = SELLER_RE.sub(" ", low)
    if SELLER_KEEP_SIZ_RE.search(stripped):
        return False
    return True


def cashier_no_siz(low: str) -> bool:
    return "кассир" in low and not SELLER_KEEP_SIZ_RE.search(low)


def commercial_floor(low: str, block: str) -> bool:
    if re.search(r"эксперт по красоте", low):
        return True
    if "консультант" in low and block in SITE_BLOCKS:
        return True
    if "менеджер торгового зала" in low:
        return True
    return False


def is_worker(low: str) -> bool:
    if is_head(low) or is_deputy(low) or is_master(low):
        return False
    if re.search(r"call|колл-центр|колл центр|оспариван", low):
        return False
    if re.search(r"помощник повара|помощник пекаря|помощник кондитера", low):
        return True
    if is_driver(low):
        return True
    if SPECIALIST_WORD.search(low):
        return False
    if explicit_office(low) or it_role(low):
        return False
    return WORKER_RE.search(low) is not None


def on_site(low: str, block: str, ot: bool, worker: bool, driver: bool, master: bool,
            chief_m: bool, chief_t: bool, chief_p: bool, chief_e_site: bool) -> bool:
    if ot or worker or driver or master or chief_m or chief_t or chief_p or chief_e_site:
        return True
    if operational_director(low, block):
        return True
    # «механики лояльности» — маркетинг, не механик.
    probe = low.replace("механик лояльности", " ")
    if SITE_RE.search(probe):
        # Заведующий архивом / канцелярией — офис.
        if "заведующ" in low and re.search(r"архив|канцеляр|документ", low):
            return False
        return True
    if commercial_floor(low, block):
        return True
    # Сектор торгового зала и смены. В ГК тот же титул — офисный отдел, кроме службы ОТ.
    if block in SITE_BLOCKS and "сектор" in low and "руководител" in low:
        return True
    if block in SITE_BLOCKS and re.search(r"(?<![а-я])инженер(?![а-я-])|(?<![а-я])инженер-", low):
        if not it_role(low) and not explicit_office(low):
            return True
    if block in SITE_BLOCKS and low in {"администратор", "специалист", "оператор"}:
        return True
    if block in SITE_BLOCKS and low.startswith("администратор"):
        return True
    return False


@dataclass
class Role:
    needs_a: bool
    needs_b: bool
    judge_b: bool
    needs_pp: bool
    judge_pp: bool
    needs_siz: bool
    office: bool
    ot: bool
    reason: str


def classify(title: str, block: str, ot_row: bool, has_height: bool) -> Role:
    low = norm(title)
    ot = ot_row or is_ot_title(low)
    chief_e = is_chief_engineer(low)
    chief_p = is_chief_power(low)
    chief_m = is_chief_mechanic(low)
    chief_t = is_chief_technologist(low)
    master = is_master(low)
    deputy = is_deputy(low)
    head = is_head(low)
    driver = is_driver(low)
    worker = is_worker(low)
    chief_e_site = chief_engineer_on_site(low)
    site = on_site(low, block, ot, worker, driver, master, chief_m, chief_t, chief_p, chief_e_site)
    needs_a = head or deputy or master or ot or chief_m or chief_t or chief_p or chief_e
    # 46б судим только у тех, кто на площадке. Офису назначенную 46б не красим.
    needs_b = site
    judge_b = site
    needs_pp = worker or driver or ot or chief_t or chief_p
    judge_pp = site
    siz_exc = (
        kitchen(low)
        or seller_no_siz(low)
        or cashier_no_siz(low)
        or (driver and BUS_RE.search(low) is not None)
        or LAUNDRY_RE.search(low) is not None
        or MAID_RE.search(low) is not None
        or CLERK_RE.search(low) is not None
        or commercial_floor(low, block)
        or (not site)
    )
    if has_height:
        needs_siz = True
    elif siz_exc:
        needs_siz = False
    else:
        needs_siz = site
    if site:
        reason = "площадка"
    elif corporate_director(low) or explicit_office(low) or it_role(low):
        reason = "офис"
    else:
        reason = "офис"
    return Role(needs_a, needs_b, judge_b, needs_pp, judge_pp, needs_siz, not site, ot, reason)


PROG_COLS = {
    "46а": 5,
    "46б": 6,
    "Первая помощь": 7,
    "СИЗ": 8,
}
SHORTAGE_TEXT = {
    "46а": "не хватает: 46а",
    "46б": "не хватает: 46б",
    "Первая помощь": "не хватает: первая помощь",
    "СИЗ": "не хватает: СИЗ",
}


def load_plan():
    wb = load_workbook(SOURCE, data_only=True)
    ws = wb["Матрица соответствия"]
    rows = []
    for r in range(3, ws.max_row + 1):
        company = ws.cell(r, 1).value
        block = ws.cell(r, 2).value
        title = ws.cell(r, 3).value
        if company is None and title is None:
            continue
        flags = {name: ws.cell(r, col).value == "Да" for name, col in PROG_COLS.items()}
        height = ws.cell(r, 11).value == "Да"
        ot_row = ws.cell(r, 4).value == "Да"
        role = classify(str(title or ""), str(block or ""), ot_row, height)
        rows.append({
            "r": r,
            "company": str(company or "").strip(),
            "block": str(block or "").strip(),
            "title": str(title or "").strip(),
            "ot_row": ot_row,
            "height": height,
            "flags": flags,
            "role": role,
        })
    return wb, rows


def findings_of(row) -> list[tuple[str, str]]:
    role = row["role"]
    flags = row["flags"]
    out = []
    if role.needs_a and not flags["46а"]:
        out.append(("46а", "не хватает"))
    if not role.needs_a and flags["46а"]:
        out.append(("46а", "лишнее"))
    if role.judge_b and role.needs_b and not flags["46б"]:
        out.append(("46б", "не хватает"))
    if role.judge_pp and role.needs_pp and not flags["Первая помощь"]:
        out.append(("Первая помощь", "не хватает"))
    if role.judge_pp and not role.needs_pp and flags["Первая помощь"]:
        out.append(("Первая помощь", "лишнее"))
    if role.needs_siz and not flags["СИЗ"]:
        out.append(("СИЗ", "не хватает"))
    if not role.needs_siz and flags["СИЗ"]:
        out.append(("СИЗ", "лишнее"))
    return out


def companies_note(wb) -> list[str]:
    names = []
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        seen = []
        for r in range(3, ws.max_row + 1):
            value = ws.cell(r, 1).value
            if value is None:
                continue
            text = str(value).strip()
            if text and text not in seen:
                seen.append(text)
        names.append(f"{sheet}: {', '.join(seen) if seen else '—'}")
    return names


def duplicate_rows(rows) -> list[tuple]:
    buckets = defaultdict(list)
    for row in rows:
        buckets[(row["company"], row["block"], row["title"])].append(row["r"])
    return [(k, v) for k, v in buckets.items() if len(v) > 1]


def review(rows):
    print("rows", len(rows))
    print("site", sum(1 for r in rows if not r["role"].office), "office", sum(1 for r in rows if r["role"].office))
    bag = defaultdict(Counter)
    for row in rows:
        for prog, kind in findings_of(row):
            bag[f"{kind} {prog}"][f"{row['block']} | {row['title']}"] += 1
    for key in sorted(bag):
        print(f"\n== {key} titles {len(bag[key])} rows {sum(bag[key].values())}")
        for title, n in bag[key].most_common(25):
            print(f"  {n:4d} {title}")
    print("\n== SANITY site+office-word")
    n = 0
    for row in rows:
        if row["role"].office:
            continue
        low = norm(row["title"])
        if re.search(r"аналитик|дизайнер|программист|бухгалтер|юрист|маркетолог|методолог", low):
            if row["role"].ot:
                continue
            n += 1
            if n <= 30:
                print(" ", row["block"], row["title"], row["role"].reason)
    print("sanity count", n)
    print("\n== 46б missing all titles")
    c = Counter()
    for row in rows:
        if ("46б", "не хватает") in findings_of(row):
            c[row["title"]] += 1
    for t, n in c.most_common():
        print(f"  {n:4d} {t}")


def write_book(wb_src, rows):
    findings = []
    by_cell = defaultdict(list)  # (row, prog) -> kind
    for row in rows:
        for prog, kind in findings_of(row):
            findings.append((row, prog, kind))
            by_cell[(row["r"], prog)].append(kind)

    out = Workbook()
    summary = out.active
    summary.title = "Сводка"
    matrix = out.create_sheet("Матрица соответствия")
    detail = out.create_sheet("Расшифровка")

    write_summary(summary, wb_src, rows, findings)
    write_matrix(matrix, wb_src["Матрица соответствия"], by_cell)
    write_detail(detail, findings)

    out.save(OUT)
    patch_excel_apply_flags(OUT)


def write_summary(ws, wb_src, rows, findings):
    excess = Counter()
    lack = Counter()
    excess_pos = defaultdict(set)
    lack_pos = defaultdict(set)
    for row, prog, kind in findings:
        key = f"{row['block']} | {row['title']}"
        if kind == "лишнее":
            excess[prog] += 1
            excess_pos[prog].add(key)
        else:
            lack[prog] += 1
            lack_pos[prog].add(key)

    lines = [
        "План обучения по охране труда, не реестр обученных лиц.",
        "Судятся назначения в матрице: 46а, 46б, первая помощь и СИЗ. Факт прохождения, просрочка, протоколы и учебные центры не считались.",
        "Лист «Архив» в расчёт не входил. Пять строк с пометкой «Расхождение» — служба по охране труда, по листу «Должности с расхождением».",
        "Офисная 46б и офисная первая помощь не окрашены. 46б не хватает тем, кто ведёт площадку: операционный директор, директор филиала, округа и группы магазинов. Офисный и корпоративный директор от 46б свободен.",
        "46в, высота, пожарка и остальные программы не помечены. Высота в плане делает СИЗ положенной. Колонки ОЗП в файле нет.",
        "",
        "Лишние компании",
        "Лишних компаний нет. Признак: колонка «Юр. лицо» на всех листах файла содержит только «Тандер». Отдельного перечня чужих компаний в файле нет.",
        "Должности со словами Дикси, Фудтех, Ультракон, Магнит Косметик и Магнит Аптеки стоят в строках юрлица «Тандер»: это форматы группы, не другие компании.",
    ]
    for note in companies_note(wb_src):
        lines.append(note)
    dups = duplicate_rows(rows)
    if dups:
        lines.append("Повтор одной и той же должности в том же блоке, набор программ совпадает. Это не другая компания:")
        for (company, block, title), rs in dups:
            lines.append(f"{company}, {block}, {title}: строки {', '.join(str(x) for x in rs)}")
    lines.append("")
    lines.append(f"Строк плана: {len(rows)}. Юрлицо во всех строках: Тандер.")

    ws["A1"] = "Сводка"
    ws["A1"].font = F_TITLE
    for i, line in enumerate(lines, start=3):
        ws.cell(i, 1, line).font = F_BOLD if line in ("Лишние компании",) else F_TEXT
        ws.cell(i, 1).alignment = WRAP
    start = 3 + len(lines) + 1
    ws.cell(start, 1, "Лишние программы").font = F_BOLD
    headers = ["Программа", "Строк", "Должностей"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(start + 1, c, h)
        cell.font = F_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = CENTER
    programs = ["46а", "46б", "Первая помощь", "СИЗ"]
    for i, prog in enumerate(programs):
        ws.cell(start + 2 + i, 1, prog).font = F_SMALL
        ws.cell(start + 2 + i, 2, excess[prog]).font = F_SMALL
        ws.cell(start + 2 + i, 3, len(excess_pos[prog])).font = F_SMALL
        for c in range(1, 4):
            ws.cell(start + 2 + i, c).border = THIN
            ws.cell(start + 2 + i, c).alignment = LEFT
    note_row = start + 2 + len(programs)
    ws.cell(note_row, 1, "46б у офиса и администрации в лишние не входит и в таблице выше остаётся нулём, даже если в плане стоит «Да».").font = F_TEXT
    ws.cell(note_row, 1).alignment = WRAP

    start2 = note_row + 2
    ws.cell(start2, 1, "Нехватки").font = F_BOLD
    for c, h in enumerate(headers, 1):
        cell = ws.cell(start2 + 1, c, h)
        cell.font = F_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = CENTER
    for i, prog in enumerate(programs):
        ws.cell(start2 + 2 + i, 1, prog).font = F_SMALL
        ws.cell(start2 + 2 + i, 2, lack[prog]).font = F_SMALL
        ws.cell(start2 + 2 + i, 3, len(lack_pos[prog])).font = F_SMALL
        for c in range(1, 4):
            ws.cell(start2 + 2 + i, c).border = THIN
    ws.column_dimensions["A"].width = 120
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.row_dimensions[1].height = 24
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.oddHeader.left.text = ""
    ws.oddFooter.left.text = ""
    ws.print_title_rows = "1:1"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 120
    ws.auto_filter.ref = None
    ws.freeze_panes = "A3"
    ws.page_setup.horizontalCentered = False
    ws.sheet_format.defaultRowHeight = 18


def write_matrix(ws, src, by_cell):
    max_c = 20
    for r in range(1, src.max_row + 1):
        for c in range(1, max_c + 1):
            value = src.cell(r, c).value
            cell = ws.cell(r, c, value)
            if r <= 2:
                cell.font = F_HEADER
                cell.fill = FILL_NAVY
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            else:
                cell.font = F_SMALL
                cell.alignment = LEFT if c <= 4 else CENTER
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 48
    ws.freeze_panes = "D3"
    ws.auto_filter.ref = f"A2:T{src.max_row}"
    widths = [18, 18, 62, 16] + [14] * 16
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for (r, prog), kinds in by_cell.items():
        kind = kinds[0]
        col = PROG_COLS[prog]
        cell = ws.cell(r, col)
        if kind == "лишнее":
            cell.fill = FILL_GREEN
            cell.font = F_GREEN
        else:
            cell.value = SHORTAGE_TEXT[prog]
            cell.fill = FILL_RED
            cell.font = F_RED
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.auto_filter.ref = f"A2:T{src.max_row}"
    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = False
    ws.sheet_view.zoomScale = 110
    ws.oddHeader.left.text = ""
    ws.oddFooter.left.text = ""
    # Пустая шапка печати не нужна: фильтр и заливка.


def write_detail(ws, findings):
    headers = ["Компания", "Должность", "Программа", "Несоответствие"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = F_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = CENTER
        cell.border = THIN
    findings_sorted = sorted(findings, key=lambda item: (item[0]["r"], item[1]))
    for i, (row, prog, kind) in enumerate(findings_sorted, start=2):
        dept = ""
        if row["ot_row"]:
            dept = ", служба по охране труда"
        title = f"{row['block']} — {row['title']}{dept} (строка {row['r']})"
        values = [row["company"], title, prog, kind]
        fill = FILL_GREEN if kind == "лишнее" else FILL_RED
        font = F_GREEN if kind == "лишнее" else F_RED
        for c, value in enumerate(values, 1):
            cell = ws.cell(i, c, value)
            cell.font = font
            cell.fill = fill
            cell.alignment = LEFT
            cell.border = THIN
    last = max(2, 1 + len(findings_sorted))
    ws.auto_filter.ref = f"A1:D{last}"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:D{last}"
    widths = [16, 78, 20, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.auto_filter.ref = f"A1:D{1 + len(findings_sorted)}"
    ws.print_title_rows = "1:1"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = False
    ws.sheet_view.zoomScale = 120
    ws.oddHeader.left.text = ""
    if not findings_sorted:
        ws.cell(2, 1, "Нет")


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


def patch_excel_apply_flags(path: str) -> None:
    tmp = path + ".tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                data = patch_styles(data)
            zout.writestr(item, data)
    import os
    os.replace(tmp, path)


if __name__ == "__main__":
    import sys
    wb, rows = load_plan()
    if "--review" in sys.argv:
        review(rows)
    else:
        write_book(wb, rows)
        print("wrote", OUT)
