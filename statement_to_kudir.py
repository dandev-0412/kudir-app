#!/usr/bin/env python3
"""
Выписка банка (PDF)  ->  черновик строк для КУДиР (Excel).
Поддерживаются: СберБизнес, Альфа-Банк, Т-Банк, Россельхозбанк, Банк Точка. Банк определяется автоматически.

Запуск:
    python statement_to_kudir.py выписка.pdf
    python statement_to_kudir.py выписка.pdf --learn КУДиР.xlsx      # пополнить справочник контрагентов
    python statement_to_kudir.py выписка.pdf --check КУДиР.xlsx      # сверить результат с готовым КУДиР

Нужно: pip install pdfplumber openpyxl
"""
import argparse
import datetime
import contextlib
import io
import json
import os
import re
import shutil
import sys
import time
from collections import Counter, defaultdict
from copy import copy
from decimal import Decimal
from pathlib import Path

import openpyxl
import openpyxl.comments
import pdfplumber
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ───────────────────────── НАСТРОЙКИ (можно править) ─────────────────────────
BANK_CODE = {"sber": "СБ", "alfa": "АБ", "tbank": "ТБанк", "rshb": "РСХ", "tochka": "ТБ"}                       # что писать в колонке «Банк»
BANK_NAME = {"sber": "ПАО СберБанк", "alfa": "АО Альфа-Банк", "tbank": "АО Тбанк", "rshb": "Челябинский РФ АО Россельхозбанк", "tochka": "ООО Банк Точка"}  # как называть банк как контрагента (комиссии)

# Слова из «Назначения платежа» (строчными буквами) — по ним определяется вид операции.
PRODUCTS = [("рапс", "рапс"), ("картофел", "картофель"), ("пшениц", "пшеница"), ("ячмен", "ячмень"),
            ("морков", "морковь"), ("овощ", "овощи"), ("кукуруз", "кукуруза"), ("подсолн", "подсолнечник"),
            ("горох", "горох")]   # если в платеже несколько культур — в КУДиР пишется «картофель и морковь"   # доходы: что продали
SZR_WORDS = ["сзр", "дикошанс"]                    # средства защиты растений (препараты)
PARTS_WORDS = ["запчаст", "запасн"]                          # запчасти
FUEL_WORDS = ["дизельн", "гсм", "горюч"]           # топливо (отдельное слово «ДТ» ловится в коде)
CATTLE_WORDS = ["крупный рогатый скот", "крс"]     # покупка скота
ASSET_WORDS = ["погрузчик", "трактор"]             # основные средства (техника)
OWN_TRANSFER_WORDS = ["между своими счетами", "перевод собственных средств"]   # в КУДиР не попадают
GRANT_WORDS = ["грант", "субс"]   # «субс» ловит и «субсидия», и сокращение «СубсС/Х...»                 # доходы-субсидии (колонка «Субсидии»)
BANK_FEE_WORDS = ["комиссия", "плата за пакет услуг", "плата за обслуживание", "плата за услугу",
                  "плата за активный овердрафт", "тарифный план", "лицензионного вознаграждения", "плата за взнос наличных",
                  "комис. за", "плата за смс"]   # комиссии банка -> расход «банковское обслуживание»
CREDIT_LINE_WORDS = ["предоставление овердрафта", "погашение разрешенного овердрафта",
                     "погашение основного долга", "получение кредита", "предоставление кредита",
                     "договору беспроцентного займа", "договору займа", "возврат займа"]   # кредитные операции: не доход и не расход
ENS_WORDS = ["пополнение енс", "пополнение единого налогового счета", "пополнение единого налогового счёта"]
ENS_REASON = "ЕНС: пополнение единого налогового счёта — в расходы не идёт (расходы по налогам и взносам берутся из выписки налоговой по ЕНС)"
INTEREST_WORDS = ["погашение текущих %", "погашение процентов", "уплата процентов"]   # проценты по кредиту -> расход
# Как записывать проценты по кредиту (у разных клиентов формулировки отличаются): (содержание операции, расшифровка; {d} — дата договора)
INTEREST_TEXT = {"default": ("Признан расход: погашение процентов по кредиту", "% по кредиту от {d}"),
                 "rshb": ("Признан расход: погашение процентов по кредиту", "% по кредиту от {d}")}
LEASING_WORDS = ["лизинг"]                          # платежи по договору лизинга
BUH_WORDS = ["бухгалтерск", "бух.обслуж", "бух. обслуж"]   # бухгалтерское обслуживание
SALARY_REGISTRY_WORDS = ["вознаграждение по реестру"]       # выплата по реестру (обычно зарплата)
SBP_WORDS = ["перевод по номеру телефона", "списание по qr"]   # переводы по СБП и оплата по QR: бухгалтеры их не вносят
CARD_WORDS = ["оплаты по карте", "покупка товара", "расчеты через ту", "purchase_cb", "покупка purchase"]   # покупки по бизнес-карте: в КУДиР НЕ вносятся никогда (лист «Не вошло в черновик»)
CASH_WORDS = ["выдача наличных"]   # снятие наличных: в черновик не идёт
NEEDED = "нужна ли операция"      # замечания с этим началом: красим ячейку и пишем к ней комментарий «бух, проверь, нужна ли»

SBER_INN = "7707083893"
# ИНН самих банков: они не бывают «своим» счётом владельца и не заносятся в справочник контрагентов
BANK_INNS = {"7707083893", "7710140679", "7728168971", "7725114488", "9721194461"}   # Сбер, Т-Банк, Альфа, РСХБ, Точка
def _service_dir():
    """Служебная папка (база контрагентов, правки, шаблон, память, журнал). Пользователь её не видит: у собранного приложения она в системной
    папке данных программ. При запуске из исходников — рядом со скриптом."""
    if os.environ.get("KUDIR_DATA"):
        return Path(os.environ["KUDIR_DATA"])
    if getattr(sys, "frozen", False):
        if sys.platform.startswith("win"):
            return Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "Knigovod"
        if sys.platform == "darwin":
            return Path.home() / "Library" / "Application Support" / "Knigovod"
        return Path.home() / ".local" / "share" / "Knigovod"
    return Path(__file__).resolve().parent


def _user_dir(service):
    """Видимая пользователю папка «Книговод»: только КУДиР клиентов и готовые черновики."""
    if os.environ.get("KUDIR_DATA") or not getattr(sys, "frozen", False):
        return service
    return Path.home() / "Книговод"


LIB_NAME = "КУДиР клиентов"
LEGACY_LIB_NAME = "КУДиР фермеров"            # так папка называлась раньше
USER_ITEMS = (LIB_NAME, LEGACY_LIB_NAME, "Готовые черновики")


def migrate_lib_name(user):
    """Старую папку «КУДиР фермеров» переименовывает в «КУДиР клиентов» (если обе есть — переносит файлы, ничего не затирая)."""
    old, new = Path(user) / LEGACY_LIB_NAME, Path(user) / LIB_NAME
    try:
        if not old.is_dir():
            return
        if not new.exists():
            old.rename(new)
            return
        for f in [x for x in old.rglob("*") if x.is_file()]:
            dst = new / f.relative_to(old)
            if not dst.exists():
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(f), str(dst))
    except OSError:
        pass


def _migrate(service, user):
    """Один раз перекладывает данные из прежних папок («КУДиР — данные», «КУДиР_программа») по новым местам. Ничего не затирает."""
    for old in (Path.home() / "КУДиР — данные", Path.home() / "КУДиР_программа"):
        if not old.is_dir():
            continue
        for it in list(old.iterdir()):
            if it.name == "code" or it.name.startswith("."):
                continue
            dest = (user if it.name in USER_ITEMS else service) / it.name
            if dest.exists():
                if it.is_dir() and not any(dest.iterdir()):          # пустую заготовку заменяем настоящей папкой
                    try:
                        dest.rmdir()
                    except OSError:
                        continue
                else:
                    continue
            try:
                shutil.move(str(it), str(dest))
            except OSError:
                pass


def _data_dir():
    d = _service_dir()
    d.mkdir(parents=True, exist_ok=True)
    u = _user_dir(d)
    u.mkdir(parents=True, exist_ok=True)
    if getattr(sys, "frozen", False) and not os.environ.get("KUDIR_DATA"):
        _migrate(d, u)
    migrate_lib_name(u)
    bundle = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    for name in ("counterparties.json", "kudir_template.xlsx", "kudir_template_nds.xlsx"):          # при первом запуске кладём заготовки
        if not (bundle / name).exists():
            continue
        if not (d / name).exists():
            shutil.copy(bundle / name, d / name)
        elif name.startswith("kudir_template") and not (d / "template.custom").exists() and (d / name).read_bytes() != (bundle / name).read_bytes():
            shutil.copy(bundle / name, d / name)           # шаблон обновился вместе с программой; свой шаблон человека (template.custom) не трогаем
    return d


DATA_DIR = _data_dir()
USER_DIR = _user_dir(DATA_DIR)
REF_FILE = DATA_DIR / "counterparties.json"   # общая база: ИНН -> как писать в КУДиР (для всех клиентов)
FARMERS_DIR = DATA_DIR / "farmers"            # поправки по каждому клиенту: farmers/<имя>.json (если у него название пишется иначе)
SHEETS = ["1 полугодие ЕСХН", "2 полугодие ЕСХН"]
DATE_RE = r"\d\d\.\d\d\.\d{4}"


# ───────────────────────── 1. Чтение PDF ─────────────────────────
def to_dec(s):
    s = (s or "").replace("\xa0", "").replace(" ", "").replace(",", ".")
    return Decimal(s) if s else None


def detect_bank(text):
    """Банк по тексту первых страниц выписки (ё/е и регистр не важны)."""
    t = text.replace("ё", "е").replace("Ё", "Е")
    u = t.upper()
    if "ТБАНК" in u and "ВЫПИСКА ПО СЧЕТУ" in u:
        return "tbank"
    if "РОССЕЛЬХОЗБАНК" in u and "ВЫПИСКА ИЗ ЛИЦЕВОГО СЧЕТА" in u:
        return "rshb"
    if ("БАНК ТОЧКА" in u or "ТОЧКА БАНК" in u or "044525104" in u or "9721194461" in u) and "ВЫПИСКА ПО СЧЕТУ" in u:
        return "tochka"
    if "СБЕРБИЗНЕС" in u or ("СБЕРБАНК" in u and "ВЫПИСКА ОПЕРАЦИЙ ПО ЛИЦЕВОМУ СЧЕТУ" in u):
        return "sber"
    if "АЛЬФА-БАНК" in u and "ВЫПИСКА ПО СЧЕТ" in u:
        return "alfa"
    return None


def parse_sber(pdf):
    ops, texts, own = [], [], Counter()
    for page in pdf.pages:
        texts.append(page.extract_text() or "")
        for table in page.extract_tables():
            for row in table:
                if not row or not re.fullmatch(DATE_RE, (row[0] or "").strip()):
                    continue
                date, deb_acc, cred_acc, deb_sum, cred_sum, docno, vo, _bank, purpose = (row + [None] * 9)[:9]
                debit, credit = to_dec(deb_sum), to_dec(cred_sum)
                # контрагент: при списании — получатель (колонка «Кредит»), при поступлении — плательщик («Дебет»)
                cell, own_cell = (cred_acc, deb_acc) if debit else (deb_acc, cred_acc)
                lines = [l.strip() for l in (cell or "").split("\n") if l.strip()]
                own_lines = [l.strip() for l in (own_cell or "").split("\n") if l.strip()]
                if len(own_lines) > 1:
                    own[own_lines[1]] += 1
                ops.append(dict(
                    date=date.strip(), debit=debit, credit=credit, docno=(docno or "").strip(),
                    doc_type="Платежное поручение" if (vo or "").strip() == "01" else "Банковский\n ордер",
                    cp_inn=lines[1] if len(lines) > 1 else "", cp_name=" ".join(lines[2:]),
                    purpose=" ".join((purpose or "").split()),
                ))
    m = re.search(r"Итого оборотов\s+([\d\s]+,\d\d)\s+([\d\s]+,\d\d)", "\n".join(texts))
    totals = (to_dec(m.group(1)), to_dec(m.group(2))) if m else (None, None)
    return ops, totals, ({own.most_common(1)[0][0]} if own else set())


def parse_alfa(pdf):
    ops, texts = [], []
    for page in pdf.pages:
        texts.append(page.extract_text() or "")
        for table in page.extract_tables():
            for row in table:
                if not row or not re.fullmatch(DATE_RE, (row[0] or "").strip()):
                    continue   # строки-заголовки и страницы с копиями платёжек пропускаем
                date, num, deb, cred, cp, _bank, purpose, _code, doc = (row + [None] * 9)[:9]
                lines = [l.strip() for l in (cp or "").split("\n") if l.strip()]
                idx = next((i for i, l in enumerate(lines) if l.startswith("ИНН:")), len(lines))
                inn = re.match(r"ИНН:\s*(\d+)", lines[idx]).group(1) if idx < len(lines) else ""
                ops.append(dict(
                    date=date.strip(), debit=to_dec(deb), credit=to_dec(cred), docno=(num or "").strip(),
                    doc_type=" ".join((doc or "").split()) or "Платежное поручение",
                    cp_inn=inn, cp_name=" ".join(lines[:idx]),
                    purpose=" ".join((purpose or "").split()),
                ))
    first = texts[0] if texts else ""
    totals = [None, None]
    lines = first.split("\n")
    # В тексте PDF суммы стоят строкой НАД подписями: «163 800,00 RUR 173 609,00 RUR» / «Остаток входящий: Обороты по дебету:»
    for k, label in enumerate(("Обороты по дебету", "Обороты по кредиту")):
        for i, line in enumerate(lines):
            if label in line and i > 0:
                amounts = re.findall(r"([\d\s]+,\d\d) RUR", lines[i - 1])
                if amounts:
                    totals[k] = to_dec(amounts[-1])
    if totals[0] is None:   # запасной вариант: подпись и сумма рядом
        m = (re.search(r"Обороты по дебету:\s*Обороты по кредиту:\s*([\d\s]+,\d\d) RUR\s*([\d\s]+,\d\d) RUR", first)
             or re.search(r"Обороты по дебету:\s*([\d\s]+,\d\d) RUR\s*Обороты по кредиту:\s*([\d\s]+,\d\d) RUR", first))
        if m:
            totals = [to_dec(m.group(1)), to_dec(m.group(2))]
    totals = tuple(totals)
    own = re.search(r"\b(\d{12})\b", first)          # ИНН владельца (у ИП — 12 цифр)
    return ops, totals, ({own.group(1)} if own else set())


# Т-Банк: в PDF нет настоящей таблицы, поэтому колонки режутся по координатам (в пунктах).
# Дата 45 | Реквизиты документа 143 | Корреспондент 242 | Содержание 426 | Дебет 607 | Кредит 700
TB_X_REQ, TB_X_CORR, TB_X_CONT, TB_X_DEB, TB_X_CRED = 143, 242, 426, 600, 695


def parse_tbank(pdf):
    words, texts = [], []
    for pi, page in enumerate(pdf.pages):
        texts.append(page.extract_text() or "")
        ws = page.extract_words()
        hdr = next((w for w in ws if w["text"] == "Дата" and w["x0"] < 50), None)
        top0 = hdr["top"] + 8 if hdr else 0                       # всё выше строки-шапки таблицы — шапка страницы
        for w in ws:
            if w["top"] <= top0 or (w["top"] > 530 and w["text"].isdigit()):   # шапка и номер страницы
                continue
            w = dict(w)
            w["y"] = pi * 1000 + w["top"]                          # сквозная координата: операция может переходить на след. страницу
            words.append(w)
    words.sort(key=lambda w: (round(w["y"]), w["x0"]))
    first_col = [w for w in words if w["x0"] < TB_X_REQ - 5]
    starts = [w["y"] for w in first_col if re.fullmatch(DATE_RE, w["text"])]
    stops = [w["y"] for w in first_col if w["text"] in ("Обороты", "Остаток", "Итого")]   # итоги дня / периода
    bounds = sorted([(y, "s") for y in starts] + [(y, "e") for y in stops])
    ops = []
    for i, (y, kind) in enumerate(bounds):
        if kind != "s":
            continue
        y_end = next((yy for yy, _ in bounds[i + 1:] if yy > y), 1e12)
        blk = [w for w in words if y - 1 <= w["y"] < y_end - 1]

        def col(lo, hi):
            lines = {}
            for w in blk:
                if lo <= w["x0"] < hi:
                    lines.setdefault(round(w["y"]), []).append(w)
            return [" ".join(x["text"] for x in sorted(l, key=lambda t: t["x0"])) for _, l in sorted(lines.items())]

        date = col(0, TB_X_REQ)[0]
        req = " ".join(col(TB_X_REQ, TB_X_CORR))
        vid, num = re.search(r"Вид:\s*(\d+)", req), re.search(r"Номер:\s*(\S+)", req)
        name, inn = [], ""
        for l in col(TB_X_CORR, TB_X_CONT):
            m = re.match(r"ИНН/КПП:\s*(\d+)", l)
            if m:
                inn = m.group(1)
            elif not inn and not re.match(r"(Счёт|БИК|Банк|К/С|Дата):", l):
                name.append(l)
        ops.append(dict(
            date=date, debit=to_dec(" ".join(col(TB_X_DEB, TB_X_CRED))), credit=to_dec(" ".join(col(TB_X_CRED, 9999))),
            docno=num.group(1) if num else "",
            doc_type="Платежное поручение" if (vid and vid.group(1) == "01") else "Банковский\n ордер",
            cp_inn=inn, cp_name=" ".join(name), purpose=" ".join(col(TB_X_CONT, TB_X_DEB)),
        ))
    first = texts[0] if texts else ""
    md = re.search(r"Обороты по дебету:\s*([\d\s]+\.\d\d)", first)
    mc = re.search(r"Обороты по кредиту:\s*([\d\s]+\.\d\d)", first)
    totals = (to_dec(md.group(1)), to_dec(mc.group(1))) if md and mc else (None, None)
    mn = re.search(r"Количество операций:\s*(\d+)", first)
    if mn and int(mn.group(1)) != len(ops):
        print(f"⚠ В шапке выписки операций: {mn.group(1)}, а я прочитал {len(ops)} — проверь!", file=sys.stderr)
    own = re.search(r"ИНН\s*/\s*КПП:\s*(\d+)", first)
    return ops, totals, ({own.group(1)} if own else set())


def parse_rshb(pdf):
    """Россельхозбанк: таблицы читаются нормально; страницы после «Страница N из N» — копии платёжек, их пропускаем."""
    ops, texts = [], []
    for page in pdf.pages:
        texts.append(page.extract_text() or "")
        for table in page.extract_tables():
            for row in table:
                if (not row or len(row) < 12 or not re.fullmatch(r"\d+", (row[0] or "").strip())
                        or not re.fullmatch(DATE_RE, (row[1] or "").strip()) or not re.fullmatch(r"\d\d", (row[2] or "").strip())):
                    continue
                _n, date, vid, _ddate, num, _acct, name, inn, _kpp, deb, cred, purpose = row[:12]
                ops.append(dict(
                    date=date.strip(), debit=to_dec(deb) or None, credit=to_dec(cred) or None,   # «0,00» -> нет суммы
                    docno=(num or "").strip(),
                    doc_type="Платежное поручение" if vid.strip() == "01" else "Банковский\n ордер",
                    cp_inn=(inn or "").strip(), cp_name=" ".join((name or "").split()),
                    purpose=" ".join((purpose or "").split()),
                ))
    full = "\n".join(texts)
    m = re.search(r"Итого обороты:\s*([\d\s]+,\d\d)\s+([\d\s]+,\d\d)", full)
    totals = (to_dec(m.group(1)), to_dec(m.group(2))) if m else (None, None)
    mn = re.search(r"Всего документов:\s*(\d+)", full)
    if mn and int(mn.group(1)) != len(ops):
        print(f"⚠ В выписке документов: {mn.group(1)}, а я прочитал {len(ops)} — проверь!", file=sys.stderr)
    return ops, totals, set()     # ИНН владельца в шапке нет — определится по «переводам собственных средств»


def parse_tochka(pdf):
    """Банк Точка: страница = один день («Выписка по счёту за ДД.ММ.ГГГГ» и «ДД.ММ.ГГГГ (продолжение)»).
    Страницы с копиями банковских ордеров (идут после выписки) пропускаются."""
    ops, texts = [], []
    for page in pdf.pages:
        t = page.extract_text() or ""
        m = re.search(r"Выписка по счёту за (" + DATE_RE + ")", t) or re.match(r"\s*(" + DATE_RE + r")\s*\(продолжение\)", t)
        if not m:
            continue
        texts.append(t)
        for table in page.extract_tables():
            for row in table:
                if not row or len(row) < 5 or not (row[0] or "").strip() or not (row[3] or row[4]):
                    continue
                num, cp, purpose, deb, cred = [(x or "") for x in row[:5]]
                lines = [l.strip() for l in cp.split("\n") if l.strip()]
                idx = next((i for i, l in enumerate(lines) if l.startswith("ИНН:")), len(lines))
                inn = re.match(r"ИНН:\s*(\d+)", lines[idx]).group(1) if idx < len(lines) else ""
                ops.append(dict(
                    date=m.group(1), debit=to_dec(deb) or None, credit=to_dec(cred) or None, docno=num.strip(),
                    doc_type="Банковский\n ордер" if inn == "9721194461" else "Платежное поручение",   # 9721194461 — сам банк
                    cp_inn=inn, cp_name=" ".join(lines[:idx]), purpose=" ".join(purpose.split()),
                ))
    first = texts[0] if texts else ""
    mt = re.search(r"\+\s*([\d\s]+(?:,\d\d)?)\s*-\s*([\d\s]+(?:,\d\d)?)\s+[\d\s]+,\d\d", first)   # «+ поступления - расходы» за период
    totals = (to_dec(mt.group(2)), to_dec(mt.group(1))) if mt else (None, None)
    declared = sum(int(x) for x in re.findall(r"Количество операций:\s*(\d+)", "\n".join(texts)))
    if declared and declared != len(ops):
        print(f"⚠ В выписке по дням операций: {declared}, а я прочитал {len(ops)} — проверь!", file=sys.stderr)
    own = re.search(r"ИНН\s+(\d{10,12})", first)
    return ops, totals, ({own.group(1)} if own else set())


PARSERS = {"sber": parse_sber, "alfa": parse_alfa, "tbank": parse_tbank, "rshb": parse_rshb, "tochka": parse_tochka}

# ───────────────────────── 1б. Выписки в Excel ─────────────────────────
def _xnum(v):
    """Ячейка с суммой -> Decimal или None (0 и пустое = нет суммы)."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    d = Decimal(str(v).replace("\xa0", "").replace(" ", "").replace(",", ".")).quantize(Decimal("0.01"))
    return d or None


def _xdate(v):
    if hasattr(v, "strftime"):
        return v.strftime("%d.%m.%Y")
    t = str(v or "").strip()
    m = re.match(r"(\d{4})-(\d\d)-(\d\d)", t)
    return f"{m.group(3)}.{m.group(2)}.{m.group(1)}" if m else t[:10]


def _xs(v):
    return " ".join(str(v or "").split())


def _xrows(ws):
    return [[c for c in row] for row in ws.iter_rows(values_only=True)]


def parse_sber_xlsx(wb):
    ws = wb.worksheets[0]
    rows, ops, own, totals = _xrows(ws), [], Counter(), (None, None)
    for r in rows:
        r = list(r) + [None] * 23
        if r[1] and re.match(r"\d{4}-\d\d-\d\d|\d\d\.\d\d\.\d{4}", str(r[1])) and (r[4] or r[8]):
            debit, credit = _xnum(r[9]), _xnum(r[13])
            cell, own_cell = (r[8], r[4]) if debit else (r[4], r[8])
            lines = [l.strip() for l in str(cell or "").split("\n") if l.strip()]
            own_lines = [l.strip() for l in str(own_cell or "").split("\n") if l.strip()]
            if len(own_lines) > 1:
                own[own_lines[1]] += 1
            ops.append(dict(date=_xdate(r[1]), debit=debit, credit=credit, docno=_xs(r[14]),
                            doc_type="Платежное поручение" if _xs(r[16]) == "01" else "Банковский\n ордер",
                            cp_inn=lines[1] if len(lines) > 1 else "", cp_name=" ".join(lines[2:]), purpose=_xs(r[20])))
        elif str(r[1] or "").startswith("Итого оборотов"):
            totals = (_xnum(r[7]) or Decimal(0), _xnum(r[11]) or Decimal(0))
    return ops, totals, ({own.most_common(1)[0][0]} if own else set())


def parse_alfa_xlsx(wb):
    ws = wb.worksheets[0]
    rows, ops, totals, own = _xrows(ws), [], [None, None], set()
    for r in rows:
        r = list(r) + [None] * 14
        if re.fullmatch(DATE_RE, str(r[0] or "").strip()) and (r[2] or r[3]):
            ops.append(dict(date=str(r[0]).strip(), debit=_xnum(r[2]), credit=_xnum(r[3]), docno=_xs(r[1]),
                            doc_type=_xs(r[12]) or "Платежное поручение",
                            cp_inn=_xs(r[5]), cp_name=_xs(r[4]), purpose=_xs(r[10])))
        elif _xs(r[0]) == "ИНН владельца":
            own = {_xs(r[1])}
        elif _xs(r[3]) == "Обороты дебет":
            totals[0] = _xnum(r[4])
        elif _xs(r[3]) == "Обороты кредит":
            totals[1] = _xnum(r[4])
    return ops, tuple(totals), own


def parse_tochka_xlsx(wb):
    ws = next(w for w in wb.worksheets if w.title.startswith("Операции"))
    ops = []
    for r in _xrows(ws):
        r = list(r) + [None] * 13
        if not r[2] or not re.match(r"\d{4}-\d\d-\d\d|\d\d\.\d\d\.\d{4}", str(r[2])):
            continue
        inn = _xs(r[5])
        ops.append(dict(date=_xdate(r[2]), debit=_xnum(r[10]), credit=_xnum(r[11]), docno=_xs(r[0]),
                        doc_type="Банковский\n ордер" if inn == "9721194461" else "Платежное поручение",
                        cp_inn=inn, cp_name=_xs(r[4]), purpose=_xs(r[12])))
    totals, own = (None, None), set()
    ws2 = next((w for w in wb.worksheets if w.title.startswith("Выписка")), None)
    if ws2:
        vals = {}
        for r in _xrows(ws2):
            r = list(r) + [None] * 4
            if _xs(r[1]) in ("Поступления", "Расходы"):
                vals[_xs(r[1])] = _xnum(r[3])
            m = re.match(r"ИНН:\s*(\d{10,12})", _xs(r[1]))
            if m:
                own = {m.group(1)}
        if len(vals) == 2:
            totals = (vals["Расходы"], vals["Поступления"])
    return ops, totals, own


def parse_rshb_xlsx(wb):
    ws = wb["ExtractTable"] if "ExtractTable" in wb.sheetnames else wb.worksheets[0]
    ops, totals = [], (None, None)
    for r in _xrows(ws):
        r = list(r) + [None] * 14
        if (re.fullmatch(r"\d+(\.0)?", _xs(r[1])) and re.fullmatch(DATE_RE, _xs(r[2]))
                and re.fullmatch(r"\d\d", _xs(r[3]))):
            ops.append(dict(date=_xs(r[2]), debit=_xnum(r[10]), credit=_xnum(r[11]), docno=_xs(r[5]),
                            doc_type="Платежное поручение" if _xs(r[3]) == "01" else "Банковский\n ордер",
                            cp_inn=_xs(r[8]), cp_name=_xs(r[7]), purpose=_xs(r[12])))
        elif _xs(r[1]).startswith("Итого обороты:"):
            totals = (_xnum(r[10]) or Decimal(0), _xnum(r[11]) or Decimal(0))
    return ops, totals, set()


def detect_bank_xlsx(wb):
    text = []
    for ws in wb.worksheets[:3]:
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i > 25:
                break
            text += [str(c) for c in row if c is not None]
    t = " ".join(text).replace("ё", "е").upper()
    names = " ".join(w.title for w in wb.worksheets).upper()
    if "РОССЕЛЬХОЗБАНК" in t and "ВЫПИСКА ИЗ ЛИЦЕВОГО СЧЕТА" in t:
        return "rshb"
    if "СБЕРБИЗНЕС" in t or "ВЫПИСКА ОПЕРАЦИЙ ПО ЛИЦЕВОМУ СЧЕТУ" in t:
        return "sber"
    if "ВЛАДЕЛЕЦ СЧЕТА" in t and "ИНН ВЛАДЕЛЬЦА" in t:
        return "alfa"
    if "БИК БАНКА КОНТРАГЕНТА" in t or names.startswith("ОПЕРАЦИИ"):
        return "tochka"
    if "ТБАНК" in t and "ВЫПИСКА" in t:
        return "tbank"
    return None


XLSX_PARSERS = {"sber": parse_sber_xlsx, "alfa": parse_alfa_xlsx, "tochka": parse_tochka_xlsx, "rshb": parse_rshb_xlsx}


def parse_statement_xlsx(path):
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise SystemExit(f"Не смог открыть Excel-файл «{Path(path).name}»: {e}")
    bank = detect_bank_xlsx(wb)
    if bank not in XLSX_PARSERS:
        raise SystemExit(f"Не узнал банк в Excel-выписке «{Path(path).name}». Умею: СберБизнес, Альфа-Банк, Банк Точка, Россельхозбанк "
                         "(Т-Банк выписку в Excel не выдаёт). Пришли файл — добавлю.")
    ops, totals, own = XLSX_PARSERS[bank](wb)
    return bank, ops, totals, own



def parse_statement(path):
    """Читает выписку. Банк определяется по первым страницам; если не вышло — пробуем все читатели и берём тот, у кого сошлись итоги."""
    if Path(path).suffix.lower() in (".xlsx", ".xlsm"):
        return parse_statement_xlsx(path)
    if Path(path).suffix.lower() in (".xls", ".csv"):
        raise SystemExit("Файлы .xls и .csv пока не поддерживаются — сохрани выписку как .xlsx или пришли пример такого файла.")
    if Path(path).suffix.lower() != ".pdf":
        raise SystemExit("это не PDF-выписка.")
    with pdfplumber.open(path) as pdf:
        head = "\n".join((pg.extract_text() or "") for pg in pdf.pages[:3])
        bank = detect_bank(head)
        if bank is not None:
            ops, totals, own_inns = PARSERS[bank](pdf)
            return bank, ops, totals, own_inns
        best = None
        for name, parser in PARSERS.items():
            try:
                with contextlib.redirect_stderr(io.StringIO()):
                    ops, totals, own_inns = parser(pdf)
            except Exception:  # noqa: BLE001
                continue
            if not ops:
                continue
            deb = sum((o["debit"] for o in ops if o["debit"]), Decimal(0))
            cred = sum((o["credit"] for o in ops if o["credit"]), Decimal(0))
            if totals[0] is not None and (deb, cred) == totals:
                best = (name, ops, totals, own_inns)
                break
        if best:
            return best
        first = " | ".join(" ".join(head.split()).split(" | "))[:300]
        raise SystemExit("Не узнал банк по выписке. Сейчас поддерживаются СберБизнес, Альфа-Банк, Т-Банк, Россельхозбанк и Банк Точка. "
                         f"Это не выписка в PDF с текстом или формат новый — пришли её, и я добавлю. Начало файла: «{first}»")


# ───────────────────────── 2. Названия контрагентов ─────────────────────────

_parse_statement_raw = parse_statement

def fio(f, i, o):
    return f"{f.capitalize()} {i[0].upper()}.{o[0].upper()}."


def short_name(raw):
    """Запасной вариант, если контрагента ещё нет в справочнике."""
    s = re.sub(r"\s+", " ", raw.replace('"', "").replace("«", "").replace("»", "")).strip()
    s = re.sub(r"Общество с ограниченной ответственностью", "ООО", s, flags=re.I)
    m = re.match(r"(?i)^ИП Глава (?:К\(Ф\)Х|КФХ) (\S+) (\S+) (\S+)$", s)
    if m:
        return "ИП ГКФХ " + fio(*m.groups())
    m = (re.match(r"(?i)^(?:ИП|ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ)\s+(\S+) (\S+) (\S+)$", s)
         or re.match(r"(?i)^(\S+) (\S+) (\S+) \(ИП\)$", s))
    if m:
        return "ИП " + fio(*m.groups())
    m = re.match(r"^(ООО|АО|ПАО|ЗАО|ФАУ|ФГБУ)\s+(.+)$", s)
    if m and m.group(2).isupper():
        words = " ".join(w if len(w) <= 2 else w.title() for w in m.group(2).split())
        return f"{m.group(1)} {words}"
    return s


def _farmer_file(farmer):
    safe = re.sub(r"[^\w .\-]", "", farmer or "", flags=re.U).strip()
    return FARMERS_DIR / f"{safe}.json" if safe else None


def _read_json(path):
    return json.loads(path.read_text(encoding="utf-8")) if path and path.exists() else {}


def load_ref(farmer=None):
    """(общая база, поправки клиента). Для работы используется {**общая, **поправки}."""
    return _read_json(REF_FILE), _read_json(_farmer_file(farmer))


def save_ref(common, farmer_ref=None, farmer=None):
    REF_FILE.write_text(json.dumps(common, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8")
    f = _farmer_file(farmer)
    if f and farmer_ref:
        FARMERS_DIR.mkdir(exist_ok=True)
        f.write_text(json.dumps(farmer_ref, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8")


NAMES_FILE = DATA_DIR / "known_names.json"       # названия организаций из всех КУДиР, на которых программа училась (без ИНН)
FORM_WORDS = {"ооо", "оао", "зао", "пао", "ао", "ип", "кфх", "гкфх", "кх", "нко", "глава", "главакфх", "индивидуальный",
              "предприниматель", "общество", "ограниченной", "ответственностью", "акционерное", "публичное", "крестьянского",
              "фермерского", "хозяйства", "хозяйство", "с", "и", "по", "г", "имени", "им"}


def _tokens(name):
    t = re.sub(r"[^0-9a-zа-я]+", " ", str(name).lower().replace("ё", "е")).split()
    return [w for w in t if w not in FORM_WORDS]


def _good_name(name):
    n = str(name or "").strip()
    return bool(n) and "банк" not in n.lower() and any(len(w) > 1 for w in _tokens(n))


def load_names():
    return [n for n in _read_json(NAMES_FILE) if isinstance(n, str)] if NAMES_FILE.exists() else []


def save_names(names):
    NAMES_FILE.write_text(json.dumps(sorted(set(names)), ensure_ascii=False, indent=2), encoding="utf-8")


def learn_names(kudir_path, names):
    """Запоминает названия организаций из КУДиР. Возвращает (всего организаций в КУДиР, список новых для базы)."""
    found = {h["F"] for h in history_rows(kudir_path) if _good_name(h["F"])}
    have = {n.lower() for n in names}
    new = []
    for n in sorted(found):
        if n.lower() not in have:
            have.add(n.lower())
            new.append(n)
    names.extend(new)
    return len(found), new


def name_matches(known, raw):
    """Подходит ли название из КУДиР («ИП Иванов А.А.», «АО Пример») к названию из выписки (полное, капсом, с формой собственности)."""
    k, r = _tokens(known), _tokens(raw)
    main = [w for w in k if len(w) > 1]
    inits = [w for w in k if len(w) == 1]
    if not main or sum(len(w) for w in main) < 5:
        return False
    for w in main:
        if not any(x == w or (len(w) >= 5 and x.startswith(w)) or (len(x) >= 6 and w.startswith(x)) for x in r):
            return False
    if inits:                                    # «Иванов А.А.» — инициалы должны совпасть с именем и отчеством в выписке
        rest = [x for x in r if not any(x == w or x.startswith(w) for w in main)]
        if len(rest) >= len(inits) and [x[0] for x in rest[:len(inits)]] != inits:
            return False
    return True


class NamedRef(dict):
    """Справочник ИНН -> название, который умеет ещё узнавать организацию по названию из КУДиР."""
    names = ()

    def match_name(self, raw):
        hits = [n for n in self.names if name_matches(n, raw)]
        if len(hits) > 1:                         # несколько разных — берём самое подробное, если оно одно
            hits.sort(key=lambda n: -len(_tokens(n)))
            if len(_tokens(hits[0])) == len(_tokens(hits[1])):
                return None
        return hits[0] if hits else None


RULES_DIR = DATA_DIR / "rules"                   # правки бухгалтера по каждому клиенту: rules/<имя>.json


def _rules_file(farmer):
    safe = re.sub(r'[\\/:*?"<>|]', "_", farmer or "").strip()
    return RULES_DIR / f"{safe}.json" if safe else None


def load_rules(farmer):
    f = _rules_file(farmer)
    return _read_json(f) if f else {}


def save_rules(farmer, rules):
    f = _rules_file(farmer)
    if f and rules:
        RULES_DIR.mkdir(exist_ok=True)
        f.write_text(json.dumps(rules, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8")


def _norm(x):
    return " ".join(str(x or "").split())


def learn_rules(ops, kudir_path, ref, own_inns, farmer, rules):
    """Учится на правках бухгалтера: для платежей, которые есть и в выписке, и в КУДиР, сравнивает «как написала бы программа» и
    «как записал человек». Если по этой организации (ИНН) формулировка отличается — запоминает правило «вместо X писать Y».
    Возвращает список новых/изменённых правил: [(ключ, было, стало)]."""
    k = kudir_rows(kudir_path)
    seen, seen_inn = defaultdict(Counter), defaultdict(lambda: defaultdict(set))
    for op in ops:
        if skip_reason(op, own_inns):
            continue
        real = k.get((op["docno"], op["debit"] or op["credit"]))
        if not real:
            continue
        row, _ = classify(op, ref, op["bank"])
        e0, h0 = _norm(row["E"]), _norm(row["H"])
        e1, h1 = _norm(real[0]["E"]), _norm(real[0]["H"])
        if re.search(r"\d", h1):               # расшифровка с номером договора/счёта — привязана к платежу, правилом не делаем
            h1 = ""
        if not e1 or (e0 == e1 and (not h1 or h0 == h1)):
            continue
        if e0.startswith(("ЕНП", "Признан расход: ???")):
            continue
        key = f"{op['cp_inn'] or '*'}|{e0}"
        seen[key][(e1, h1)] += 1
        seen_inn[e0][(e1, h1)].add(op["cp_inn"])
    for e0, c in seen_inn.items():             # одна и та же правка у разных организаций — это общее правило клиента
        for (e1, h1), inns in c.items():
            if len(inns) >= 2:
                seen[f"*|{e0}"][(e1, h1)] += len(inns)
    changed = []
    for key, c in seen.items():
        (e1, h1), n = c.most_common(1)[0]
        old = rules.get(key)
        if old and old["E"] == e1 and old["H"] == h1:
            continue
        if old and old.get("n", 0) > n:         # прежнее правило подтверждалось чаще
            continue
        rules[key] = dict(E=e1, H=h1, n=n)
        changed.append((key, key.split("|", 1)[1], e1 + (f"  (расшифровка: «{h1}»)" if h1 else "")))
    return changed


def apply_rules(items, rules):
    """Применяет выученные правки: если для этой организации и этой формулировки есть правка — пишем как исправил бухгалтер."""
    done = 0
    for op, row, flags in items:
        r = rules.get(f"{op['cp_inn'] or '*'}|{_norm(row['E'])}") or rules.get(f"*|{_norm(row['E'])}")
        if not r:
            continue
        row["E"] = r["E"]
        if r.get("H"):
            row["H"] = r["H"]
        flags[:] = [f for f in flags if not f.startswith("не распознано")]
        if r.get("n", 0) < 2:                  # правка подтверждена один раз — просим глянуть; если два+ раза — применяем молча
            flags.append("записано по прошлым правкам бухгалтера (раньше эту формулировку исправляли так): проверь")
        done += 1
    return done


FARMER_NAMES = []        # ФИО клиента, чей КУДиР заполняем (берём с титульного листа КУДиР): нужно, чтобы узнать «вноситель — сам клиент»
CASH_SHORT_WORDS = ["прием ден", "приём ден", "внесение ден", "взнос ден", "прием средств", "приём средств", "внесение средств"]


def kudir_owner_names(path):
    """ФИО владельца КУДиР с титульного листа (три слова с заглавной буквы, например «Иванов Александр Сергеевич»)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=False)
    except Exception:  # noqa: BLE001
        return []
    out = []
    for ws in wb.worksheets:
        if ws.title.lower().startswith("титул"):
            for row in ws.iter_rows(min_row=1, max_row=20):
                for c in row:
                    if isinstance(c.value, str) and re.fullmatch(r"[А-ЯЁ][а-яё\-]+ [А-ЯЁ][а-яё]+ [А-ЯЁ][а-яё]+", c.value.strip()):
                        out.append(c.value.strip())
    return out


def depositor_is_farmer(text):
    """В тексте есть тот же человек, что и владелец КУДиР: совпадают фамилия и ИНИЦИАЛЫ («Иванов А.С.» / «ИВАНОВ АЛЕКСАНДР СЕРГЕЕВИЧ»)."""
    low = str(text).lower().replace("ё", "е")
    for full in FARMER_NAMES:
        parts = full.lower().replace("ё", "е").split()
        if len(parts) < 2:
            continue
        surname, inits = parts[0], [x[0] for x in parts[1:3]]
        for m in re.finditer(re.escape(surname), low):
            after = re.findall(r"[а-я]+", low[m.end():m.end() + 40])[:len(inits)]
            if after and [x[0] for x in after] == inits[:len(after)] and len(after) == len(inits):
                return True
    return False


def list_farmers():
    return sorted(p.stem for p in FARMERS_DIR.glob("*.json")) if FARMERS_DIR.exists() else []


# ───────────────────────── 3. Правила классификации ─────────────────────────
def has(p, words):
    return any(w in p for w in words)


# ───────────────────────── НДС из назначения платежа ─────────────────────────
VAT_FREE_RE = re.compile(r"без\s*(?:учета\s*)?ндс|ндс\s*не\s*облага|не\s*облага\w*\s*ндс|ндс\s*не\s*начис|ндс\s*не\s*обл\b|без\s*налога\s*\(?\s*ндс|ндс\s*\(?\s*0\s*%")
VAT_RATE_RE = re.compile(r"\s*\(?\s*(\d{1,2}(?:[.,]\d+)?)\s*%\s*\)?")
VAT_SUM_RE = re.compile(r"\s*(?:[-–—:=(]|в\s*сумме|сумма|составляет|руб\w*\.?)*\s*(\d[\d  ]*?)[.,\-](\d{2})(?![.,\-]?\d)")
VAT_NONE_CATEGORIES = re.compile(r"енп|зар\.плата|взнос|процент|банковск|комисси|налог|займ|кредит|ндфл|алимент", re.I)


def _money(a, b):
    return Decimal(re.sub(r"\D", "", a) + "." + b)


def parse_vat(purpose, gross):
    """НДС по тексту назначения платежа. Возвращает (состояние, сумма НДС, ставка):
       free     — «НДС не облагается» / «без НДС»: НДС нет;
       amount   — сумма НДС названа в тексте;
       calc     — названа только ставка, сумму посчитали (сумма × ставка / (100 + ставка));
       unparsed — «НДС» в тексте есть, но разобрать не получилось;
       unknown  — про НДС в тексте ничего нет."""
    t = str(purpose or "").replace(" ", " ").lower().replace("ё", "е")
    if VAT_FREE_RE.search(t):
        return ("free", None, None)
    if "ндс" not in t:
        return ("unknown", None, None)
    g = abs(Decimal(str(gross))) if gross not in (None, "") else None
    for m in re.finditer("ндс", t):
        seg = t[m.end():m.end() + 70]
        rm = VAT_RATE_RE.match(seg)
        rate = Decimal(rm.group(1).replace(",", ".")) if rm else None
        sm = VAT_SUM_RE.match(seg[rm.end():] if rm else seg)
        if sm:
            amt = _money(sm.group(1), sm.group(2))
            if g is None or amt <= g:
                return ("amount", amt, rate)
        if rate is not None and g is not None and rate > 0:
            return ("calc", (g * rate / (100 + rate)).quantize(Decimal("0.01")), rate)
    return ("unparsed", None, None)



def classify(op, ref, bank):
    """Строка КУДиР по операции. Колонку «Документы» (P) программа не заполняет никогда: её отмечает бухгалтер."""
    row, flags = _classify(op, ref, bank)
    row["P"] = None
    if LOAN_RE.search(op["purpose"].lower().replace("ё", "е")):
        flags.append(LOAN_RED + ": в назначении платежа есть слово «займ» — эта строка внесена ниже таблицы и в «Итого» доходов и расходов не входит")
        row["E"] = "Займ: " + op["purpose"]
    row["_vat"] = parse_vat(op["purpose"], row.get("K") if row.get("K") is not None else row.get("N"))
    return row, flags


def _classify(op, ref, bank):
    """Превращает операцию из выписки в строку КУДиР. Возвращает (строка, список замечаний)."""
    p = op["purpose"].lower()
    amount = op["debit"] or op["credit"]
    flags = []
    row = dict(
        B=op["doc_type"], C=int(op["docno"]) if op["docno"].isdigit() else op["docno"],
        D=datetime.datetime.strptime(op["date"], "%d.%m.%Y"),
        G="б/нал", I=BANK_CODE[bank], F=None, H=None, J=None, K=None, L=None, N=None, P=None, Q=None,
    )
    inn = op["cp_inn"]
    int_e, int_h = INTEREST_TEXT.get(bank, INTEREST_TEXT["default"])

    def org():
        if inn in ref:
            return ref[inn]
        hit = ref.match_name(op["cp_name"]) if hasattr(ref, "match_name") else None
        if hit:
            flags.append("организация узнана по названию из КУДиР (по ИНН в базе её нет) — проверь, та ли это организация")
            return hit
        flags.append("новый контрагент — раньше такого не встречала, название записано как в выписке; проверь")
        return short_name(op["cp_name"])

    # --- возвраты: отдельная строка на дату возврата, сумма со знаком минус ---
    if "возврат" in p and op["credit"] and not has(p, ["возврат займа", "возврат процентов", "возврат кредита"]):
        row.update(E="Признан расход: " + op["purpose"], F=org(), N=-amount, K=None, J="-")
        flags.append("возврат нам: деньги вернули нам — записано отрицательной суммой в расходах (уменьшает расходы); "
                     "проверь, к какому платежу относится (в строке исходного платежа бухгалтер ставит пометку)")
        return row, flags
    if "возврат" in p and op["debit"] and not has(p, ["возврат займа", "возврат процентов", "возврат кредита", "возврат основного долга"]):
        row.update(E="Признан доход: " + op["purpose"], F=org(), K=-amount, N=None, J="-")
        flags.append("возврат от нас: мы вернули деньги — записано отрицательной суммой в доходах (уменьшает доходы); "
                     "проверь, к какому платежу относится (в строке исходного платежа бухгалтер ставит пометку)")
        return row, flags

    # --- доходы ---
    if op["credit"]:
        found = sorted((p.index(key), name) for key, name in PRODUCTS if key in p)   # в порядке упоминания
        names = []
        for _, name in found:
            if name not in names:
                names.append(name)
        product = " и ".join(names) or None
        if has(p, ["прием наличных", "приём наличных", "внесение наличных", "взнос наличных", "внесение наличн", "пополнение через банкомат"]):      # взнос наличных через банкомат
            row.update(E="Признан доход: внесение наличных", F=None, H="внесение наличных", K=amount, J="фл", P="фл")
            flags.append("взнос наличных через банкомат: у этого клиента записывают как доход (наличная выручка); проверь, что это не собственные деньги")
        elif has(p, CASH_SHORT_WORDS) and depositor_is_farmer(op["purpose"] + " " + op["cp_name"]):   # «прием ден. нал.», «прием денежных средств» от самого клиента
            row.update(E="Признан доход: внесение наличных", F=None, H="внесение наличных", K=amount, J="фл", P="фл")
            flags.append("внесение наличных: вноситель — сам клиент (фамилия и инициалы совпали с КУДиР); проверь, что это не собственные деньги")
        elif has(p, GRANT_WORDS):
            row.update(E="Признан доход: грант" if "грант" in p else "Признан доход: субсидия",
                       F=org(), L=amount, P="+")
            flags.append("субсидия/грант: проверь название организации и расшифровку")
        elif product:
            row.update(E=f"Признан доход: оплата с/х продукции ({product})", F=org(), K=amount, H=product, P="+")
        else:
            row.update(E="Признан доход: " + op["purpose"], F=org(), K=amount, P="+")
            flags.append("не распознано — такого назначения раньше не встречала, записано как в выписке; проверь формулировку")
        return row, flags

    # --- расходы ---
    row["N"] = amount
    plain = dict(J="-", P="-")
    if "ЕНП" in op["purpose"] or "пополнение енс" in p:
        row.update(E="ЕНП — разбить вручную (взносы / НДФЛ ...)", F=org(), H="за работников", **plain)
        flags.append("единый налоговый платёж: в КУДиР его раскладывают на несколько строк")
    elif has(p, BANK_FEE_WORDS):
        row.update(E="Признан расход: оплата за банковское обслуживание, комиссии", F=BANK_NAME[bank],
                   H="плата за взнос наличных" if "взнос наличных" in p else "услуги банка", **plain)
        if bank == "alfa":
            flags.append("комиссия: проверь, как у этого клиента записывают банк и тип документа")
    elif "погашение комиссии" in p:
        row.update(E="Признан расход: оплата за банковское обслуживание, комиссии", F=BANK_NAME[bank],
                   H="комиссия по кредиту", **plain)
        flags.append("погашение комиссии по кредитному договору: проверь, считать ли расходом")
    elif has(p, CARD_WORDS):
        row.update(E="Признан расход: " + op["purpose"], F=None, H=None)
        flags.append(NEEDED + ": оплата картой — проверь, хозяйственный ли это расход, и найди документ")
    elif "заработная плата" in p:
        row.update(E="Признаны расходы на оплату труда. Перечислена зар.плата ", H="з/п", **plain)
    elif "от несчастных случаев" in p:
        row.update(E="Признан расход: уплачены страховые взносы на ОСС от НС и ПЗ", F=org(), H="за работников", **plain)
    elif "погашение задолженности по договору" in p:
        d = re.search(r"от (" + DATE_RE + ")", op["purpose"])
        row.update(E=int_e, F=BANK_NAME[bank],
                   H=int_h.format(d=d.group(1) if d else "").strip(), **plain)
        if amount % 1000 == 0:
            flags.append("круглая сумма: скорее всего это возврат основного долга, а не проценты — в КУДиР таких строк обычно нет; проверь")
        else:
            flags.append("в выписке «погашение задолженности»: проверь, это проценты или основной долг (долг расходом не считается)")
    elif has(p, INTEREST_WORDS):
        d = re.search(r"от (" + DATE_RE + ")", op["purpose"])
        row.update(E=int_e, F=BANK_NAME[bank],
                   H=int_h.format(d=d.group(1) if d else "").strip(), **plain)
    elif has(p, LEASING_WORDS):          # раньше «основных средств»: в тексте лизинга бывает слово «трактор»
        m = re.search(r"лизинг\w*\s*№?\s*(\d+)", p)
        row.update(E="Признан материальный расход: оплата за лизинг", F=org(),
                   H=f"лизинг №{m.group(1)}" if m else "лизинг", P="доки")
    elif has(p, BUH_WORDS):
        row.update(E="Признан расход: оплата за бух.обслуживание", F=org(), H="бух.услуги", P="+")
        flags.append("бухгалтерские услуги: часть суммы могла не идти в расходы (например, кадровый учёт) — проверь сумму")
    elif "аренд" in p and has(p, ["транспорт", "автомоб", "техник"]):
        row.update(E="Признан расход: оплата услуг сторонних организаций (аренда транспортного средства с экипажем)",
                   F=org(), H="аренда транспортного средства")
        flags.append("аренда транспорта: проверь, с экипажем или без (от этого зависит формулировка)")
    elif has(p, SALARY_REGISTRY_WORDS):
        row.update(E="Признаны расходы на оплату труда. Перечислена зар.плата ", H="з/п", **plain)
        flags.append(NEEDED + ": выплата «по реестру» — похоже на зарплату; проверь, считать ли её расходом")
    elif "лабораторн" in p:
        row.update(E="Признан расход: оплата услуг сторонних организаций (лабораторные исследования)",
                   F=org(), H="лабораторные исследования", P="доки")
    elif "предоплата по договору публичной оферты" in p:
        row.update(E="Признан расход: оплата услуг сторонних организаций (регистрация декларации о соответствии)",
                   F=org(), H="ДС", P="+")
        flags.append("допиши расшифровку (на какую культуру декларация)")
    elif has(p, ASSET_WORDS):
        m = re.search(r"\bза\s+(.+?)(?:\s+г/п|,|\s+ИГК|\.\s|$)", op["purpose"])
        title = m.group(1) if m else op["purpose"][:60]
        row.update(B=None, C=None, D=datetime.datetime(row["D"].year, 12, 31), I="-", F=org(),
                   E=f"Признан материальный расход: приобретение основных средств, в период применения ЕСХН - с/х техника ({title})",
                   H=title.split()[0].capitalize())
        flags.append(f"основное средство: как в твоём примере, дата 31.12 и без номера платёжки "
                     f"(платёж №{op['docno']} от {op['date']}); проверь сумму — в выписке может быть только часть цены")
    elif has(p, CATTLE_WORDS):
        row.update(E="Признан материальный расход: оплата за КРС", F=org(), H="КРС", P="доки")
    elif has(p, PARTS_WORDS):
        row.update(E="Признан материальный расход: оплата за запчасти", F=org(), H="запчасти", P="доки")
    elif has(p, SZR_WORDS):
        row.update(E="Признан материальный расход: оплата за СЗР", F=org(), H="СЗР", P="доки")
    elif re.search(r"\bдт\b", p) or has(p, FUEL_WORDS):
        row.update(E="Признан материальный расход: оплата за ГСМ", F=org(),
                   H="ДТ" if re.search(r"\bдт\b|дизельн", p) else "ГСМ", P="доки")
    elif "ветеринар" in p:
        row.update(E="Признан расход: оплата услуг сторонних организаций (консультация по вопросам ветеринарного обслуживания животных)"
                   if "консультац" in p else "Признан расход: оплата услуг сторонних организаций (ветеринарное обслуживание)",
                   F=org(), H="консультация по вопросам ветеринарии" if "консультац" in p else "ветеринарные услуги", P="доки")
    elif "ремонт" in p:
        m = re.search(r"(ремонт\w*\s+.+?)(?=\s+по\s+(?:счету|акту|договору)|\.|,|$)", op["purpose"], re.I)
        what = m.group(1).strip() if m else "ремонт"
        row.update(E=f"Признан расход: оплата за ремонт ({what})", F=org(), H=what, P="доки")
        flags.append("ремонт: проверь формулировку (чего именно — техники, двигателя, колёс)")
    elif "купли-продажи" in p:
        row.update(E="Признан материальный расход: ??? (по договору купли-продажи)", F=org())
        flags.append("не распознано — договор купли-продажи: определи, что куплено "
                     "(в КУДиР это могут записать как запчасти, а технику — датой 31.12 и без номера платёжки)")
    else:
        row.update(E="Признан расход: " + op["purpose"], F=org())
        flags.append("не распознано — такого назначения раньше не встречала, записано как в выписке; проверь формулировку")
    return row, flags


ROW_RED = "возврат — проверь период"
LOAN_RED = "займ: строка целиком красная"
ROW_REDS = (ROW_RED, LOAN_RED)
LOAN_RE = re.compile(r"\bзайм\w*|\bзаем\w*|\bзаём\w*", re.I)
REF_RE = re.compile(r"(?:№|n|no\.?|пп|п/п)\s*(\d+)\s*от\s*(\d\d\.\d\d\.(?:\d{4}|\d\d))", re.I)


def _parse_date(s):
    d, m, y = s.split(".")
    return datetime.datetime(int(y) + (2000 if len(y) == 2 else 0), int(m), int(d))


def check_refund_periods(items, all_ops, have):
    """Возврат вносится минусом, только если исходный платёж и возврат — в одном календарном году. Иначе (или если исходный платёж не нашли)
    строка красится целиком: с ней разбирается человек. Возвращает число помеченных строк."""
    marked = 0
    for op, row, flags in items:
        if not any(f.startswith(("возврат нам:", "возврат от нас:")) for f in flags):
            continue
        when = _parse_date(op["date"])
        origin = None
        m = REF_RE.search(op["purpose"])
        if m:
            origin = _parse_date(m.group(2))
            no = m.group(1)
        else:
            nums = re.findall(r"(?:№|n)\s*(\d+)", op["purpose"], re.I)
            no = nums[0] if nums else None
        if origin is None and no:
            cands = [_parse_date(r["date"]) for r in (have or {}).get(("№", no), []) if r.get("date")]
            cands += [_parse_date(o["date"]) for o in all_ops if str(o["docno"]) == no and o is not op]
            cands = [c for c in cands if c <= when]
            origin = max(cands) if cands else None
        if origin is None:
            flags.append(ROW_RED + ": исходный платёж не нашла (в назначении нет номера и даты, в КУДиР и выписке тоже) — "
                         "проверь, что возврат в том же календарном году, что и платёж")
            marked += 1
        elif origin.year != when.year:
            flags.append(ROW_RED + f": исходный платёж от {origin:%d.%m.%Y}, возврат {when:%d.%m.%Y} — разные календарные годы; "
                         "разберись, как это отразить")
            marked += 1
        else:
            flags.append(f"возврат: исходный платёж от {origin:%d.%m.%Y} — в том же календарном году, отрицательная сумма верна")
    return marked


def skip_reason(op, own_inns):
    """Почему операция не идёт в КУДиР (или None, если идёт)."""
    p = op["purpose"].lower()
    if op["cp_inn"] and op["cp_inn"] in own_inns:
        return "перевод между своими счетами — в КУДиР не заносится"
    if has(p, OWN_TRANSFER_WORDS):
        return "в назначении «перевод собственных средств», но ИНН не владельца — в КУДиР не заносится; проверь"
    if "ЕНП" in op["purpose"] or has(p, ENS_WORDS):
        return ENS_REASON
    if has(p, CREDIT_LINE_WORDS):
        return "кредит / овердрафт / основной долг — не доход и не расход"
    if has(p, SBP_WORDS):
        return "перевод по номеру телефона / оплата по QR — в КУДиР таких строк обычно нет; проверь, нет ли среди них хозяйственных расходов"
    if has(p, CARD_WORDS) or has(p, CASH_WORDS):          # покупки картой и снятие наличных — у всех клиентов всегда мимо КУДиР
        return "оплата картой / снятие наличных — в КУДиР не вносится (на этом листе — для справки)"
    return None


# ───────────────────────── 4. Сверка с готовым КУДиР ─────────────────────────
def kudir_columns(ws):
    """Номера колонок КУДиР по названиям в шапке: у разных КУДиР колонки сдвинуты (лишний столбец «Авансы», «Банк» в I или J...)."""
    for r in range(1, 12):
        heads = {c.column: " ".join(str(c.value).lower().split()) for c in ws[r] if c.value}
        if not any("содержание операции" in h for h in heads.values()):
            continue

        def find(test):
            return next((col for col, h in heads.items() if test(h)), None)

        cols = dict(
            income=find(lambda h: h.startswith("доходы")),
            subsidy=find(lambda h: h.startswith("субсидии")),
            bez=find(lambda h: "безнал" in h),
            cash=find(lambda h: "расход" in h and "наличный" in h and "безнал" not in h),
            comment=find(lambda h: h.startswith("комментар")),
        )
        cols["amounts"] = [c for c in (cols["income"], cols["subsidy"], cols["bez"], cols["cash"]) if c]
        return r, cols
    return None, None


def kudir_rows(path):
    """Все строки КУДиР. Ключи словаря двух видов:
       (номер документа, сумма)        — точное совпадение платежа;
       (номер документа, 'дд.мм.гггг') — все строки платежа (бухгалтер мог разбить его на несколько)."""
    wb = openpyxl.load_workbook(path, data_only=True)      # data_only: суммы-формулы (=81520-O41) читаются как числа
    out = defaultdict(list)
    for ws in _half_sheets(wb).values():      # листы полугодий находятся по началу названия («1 полугодие…», «2 полугодие…»)
        name = ws.title
        head_row, cols = kudir_columns(ws)
        if not cols or not cols["amounts"]:
            print(f"⚠ В КУДиР, лист «{name}», не нашёл шапку с колонками сумм — лист пропущен", file=sys.stderr)
            continue
        for r in range(head_row + 2, ws.max_row + 1):
            c, d = ws.cell(r, 3).value, ws.cell(r, 4).value
            date_s = d.strftime("%d.%m.%Y") if isinstance(d, datetime.datetime) else str(d or "").strip()
            amt = next((ws.cell(r, col).value for col in cols["amounts"]
                        if isinstance(ws.cell(r, col).value, (int, float)) and ws.cell(r, col).value), None)
            if c is None or not re.fullmatch(DATE_RE, date_s) or amt is None:
                continue
            row = dict(E=ws.cell(r, 5).value, F=ws.cell(r, 6).value, H=ws.cell(r, 8).value, amt=Decimal(str(amt)),
                       comment=ws.cell(r, cols["comment"]).value if cols.get("comment") else None)
            out[(str(c), row["amt"])].append(row)
            out[(str(c), date_s)].append(row)
            out[("№", str(c).strip())].append(dict(row, date=date_s, bank=str(ws.cell(r, 9).value or "").strip()))
    return out


def learn(ops, kudir_path, common, farmer_ref, own_inns, farmer=None):
    """Пополняет общую базу организаций из КУДиР. Если у этого клиента организация записана иначе, чем в общей базе, —
    это идёт в его поправки. Возвращает подробный отчёт (словарь) — что нашла, что выучила нового, чего не поняла."""
    k = kudir_rows(kudir_path)
    rep = dict(ops=len(ops), matched=0, unmatched=[], no_inn=0, ambiguous=[], new_common=[], new_farmer=[], known=0, farmer_known=0)
    seen = set()
    for op in ops:
        rows = k.get((op["docno"], op["debit"] or op["credit"])) or k.get((op["docno"], op["date"])) or []
        if not rows:
            rep["unmatched"].append(op)
            continue
        rep["matched"] += 1
        names = {r["F"] for r in rows if r["F"]}
        inn = op["cp_inn"]
        if not inn or inn in BANK_INNS or inn in own_inns or not names:
            rep["no_inn"] += 1                      # банк, свои счета или в КУДиР нет названия организации — учить нечему
            continue
        if len(names) != 1:
            rep["ambiguous"].append((op, sorted(names)))
            continue
        if inn in seen:
            continue
        seen.add(inn)
        name = next(iter(names))
        if inn not in common:
            common[inn] = name
            rep["new_common"].append((inn, name, op["cp_name"]))
        elif common[inn] == name:
            rep["known"] += 1
        elif farmer and farmer_ref.get(inn) != name:
            farmer_ref[inn] = name
            rep["new_farmer"].append((inn, common[inn], name))
        elif farmer and farmer_ref.get(inn) == name:
            rep["farmer_known"] += 1
    return rep


def print_learn_report(rep, kudir_path, farmer, common, verbose):
    """Человеческий отчёт: чему программа научилась."""
    nc, nf = len(rep["new_common"]), len(rep["new_farmer"])
    if not verbose:
        print(f"Справочник: в общую базу добавлено организаций — {nc}" + (f"; в поправки клиента «{farmer}» — {nf}" if farmer else ""))
        return
    hist = history_rows(kudir_path)
    print(f"ОБУЧЕНИЕ{(' на КУДиР «' + Path(kudir_path).stem + '»') if kudir_path else ''}")
    print(f"• Платежей в выписках: {rep['ops']}. Нашла им пару в КУДиР: {rep['matched']}. Без пары (нет в КУДиР): {len(rep['unmatched'])}.")
    if rep["matched"] == 0:
        print("  ⚠ Ни один платёж не нашёлся в КУДиР. Скорее всего, выписка и КУДиР за разные периоды или от разных клиентов — "
              "учиться не на чем.")
    print(f"• Новых организаций в общую базу: {nc}")
    for inn, name, raw in rep["new_common"]:
        print(f"    + {inn} → {name}")
    print(f"• Уже знала, названия совпали: {rep['known'] + rep['farmer_known']}")
    if farmer or nf:
        print(f"• У этого клиента записано не так, как у других (его поправки): {nf}")
        for inn, was, now in rep["new_farmer"]:
            print(f"    ~ {inn}: у всех «{was}», у него «{now}»")
    if rep["ambiguous"]:
        print(f"• Не поняла (в КУДиР по одному платежу несколько разных названий): {len(rep['ambiguous'])}")
        for op, names in rep["ambiguous"][:10]:
            print(f"    ? № {op['docno']} от {op['date']}: {', '.join(names)}")
    if rep["no_inn"]:
        print(f"• Пропущено без обучения (банк, свои счета или нет названия в КУДиР): {rep['no_inn']}")
    orgs = {h["F"] for h in hist}
    print(f"• Всего в общей базе теперь: {len(common)} организаций.")
    print(f"• При работе с этим КУДиР программа дополнительно берёт из него {len(hist)} прошлых записей по {len(orgs)} организациям "
          f"(как раньше писали содержание и расшифровку) — это не требует обучения, читается каждый раз.")
    if nc + nf == 0 and rep["matched"] > 0:
        print("  Нового ничего не нашлось — всё из этого КУДиР уже было в базе.")
def check(items, kudir_path):
    """Сравнивает с готовым КУДиР. Печатает итог и возвращает (diffs, infos):
       diffs — расхождения (строка красная), infos — просто информация (строка жёлтая); оба: {id(операции): [тексты]}."""
    k = kudir_rows(kudir_path)
    total = split = same_e = same_f = 0
    diffs, infos = {}, {}
    for op, row, _ in items:
        amt = op["debit"] or op["credit"]
        real = k.get((op["docno"], amt))
        if not real:
            part = k.get((op["docno"], op["date"]))
            if not part:
                diffs[id(op)] = [f"в КУДиР нет строки с № {op['docno']} на {amt:,.2f}"]
                continue
            tot = sum((r["amt"] for r in part), Decimal(0))
            lines = "; ".join(f"{r['amt']:,.2f} — {' '.join(str(r['E']).split())[:55]}" for r in part)
            cm = " | ".join(str(r["comment"]) for r in part if r["comment"])
            if tot == amt:
                split += 1
                infos[id(op)] = [f"в КУДиР платёж записан {len(part)} строками (сумма сходится): {lines}"]
            else:
                diffs[id(op)] = [f"в КУДиР по этому платежу {len(part)} стр. на {tot:,.2f} из {amt:,.2f}: {lines}"
                                 + (f" [комментарий: {cm}]" if cm else "")]
            continue
        total += 1
        same_e += (real[0]["E"] or "").strip() == (row["E"] or "").strip()
        same_f += (real[0]["F"] or None) == (row["F"] or None)
        msgs = []
        if (real[0]["E"] or "").strip() != (row["E"] or "").strip():
            msgs.append(f"в КУДиР «содержание операции» другое: «{real[0]['E']}»")
        if (real[0]["F"] or None) != (row["F"] or None):
            msgs.append(f"в КУДиР организация другая: «{real[0]['F']}»")
        if msgs:
            diffs[id(op)] = msgs
    print(f"Сверка с КУДиР: найдено пар {total}, совпало «содержание операции» {same_e}, «организация» {same_f}"
          + (f"; ещё {split} платежей записаны в КУДиР несколькими строками (сумма сходится)" if split else ""))
    for op, row, _ in items:
        for m in diffs.get(id(op), []) + infos.get(id(op), []):
            print(f"  № {op['docno']} от {op['date']}: {m}")
    return diffs, infos


# ───────────────────────── 5. Запись черновика ─────────────────────────
HEAD = ["№ п/п", "Наименование документа", "№", "Дата", "Содержание операции", "Наименование организации",
        "Способ расчета", "Расшифровка", "Банк", "Дата УПД/поставки", "Доходы", "Субсидии", "Расходы",
        "Расход безнал", "Расход нал", "Документы", "Комментарии", "ЗАМЕЧАНИЯ (вне таблицы КУДиР)", "ИНН", "Назначение платежа (из выписки)"]


def template_layout(ws):
    """Колонки листа КУДиР по заголовкам (строки 3–4): {имя: номер колонки}."""
    head_row, _ = kudir_columns(ws)
    heads = {}
    for r in (head_row, head_row + 1):
        for c in ws[r]:
            if c.value:
                heads.setdefault(c.column, " ".join(str(c.value).lower().split()))
    def find(test, skip=()):
        return next((col for col, h in sorted(heads.items()) if test(h) and col not in skip), None)
    L = {}
    L["num"] = find(lambda h: h.startswith("№ п/п"))
    L["B"] = find(lambda h: h.startswith("первичный"))
    L["C"], L["D"] = L["B"] + 1, L["B"] + 2
    L["E"] = find(lambda h: h.startswith("содержание"))
    L["F"] = find(lambda h: h.startswith("наименование") and "документа" not in h, skip=(L["B"],))
    L["G"] = find(lambda h: h.startswith("способ"))
    L["H"] = find(lambda h: h.startswith("расшифровка"))
    L["I"] = find(lambda h: h == "банк")
    L["J"] = find(lambda h: h.startswith("дата документа"))
    L["K"] = find(lambda h: h.startswith("доходы") and "без ндс" not in h)
    L["Kn"] = find(lambda h: h.startswith("доходы") and "без ндс" in h)       # доходы без НДС
    L["Kv"] = find(lambda h: h.startswith("ндс") and "доход" in h)             # НДС с доходов
    L["V"] = find(lambda h: h == "ндс")                                        # НДС в расходах
    L["W"] = find(lambda h: h.startswith("сумма без"))                         # расход без НДС
    L["L"] = find(lambda h: h.startswith("субсидии"))
    L["M"] = find(lambda h: h.startswith("расходы"))
    L["N"] = find(lambda h: "безнал" in h)
    L["O"] = find(lambda h: "налич" in h and "безнал" not in h)
    L["P"] = find(lambda h: h.startswith("документы"))
    L["Q"] = find(lambda h: h.startswith("комментар"))
    if not L["J"] and L["I"] and L["K"] and L["K"] - L["I"] == 2:      # у части КУДиР над колонкой «Дата документа/срок» нет заголовка — она стоит между «Банк» и «Доходы»
        L["J"] = L["I"] + 1
    L["_head"] = head_row
    return L


def note_targets(note):
    """Какие столбцы КУДиР надо подсветить для этого замечания (ключи колонок: C, D, E, F, H, I, K, N...)."""
    n = note.lower()
    rules = [(ROW_RED.split(" ")[0] + " — проверь период", "E"), ("займ:", "E"), ("ндс (доход):", "Kv"), ("ндс (расход):", "V"), ("возврат: исходный", "E"), ("возврат нам:", "N"), ("возврат от нас:", "K"), ("организация узнана", "F"), ("по прошлым правкам", "E"), ("новый контрагент", "F"), ("субсидия/грант", "FH"), ("не понял", "E"), ("единый налоговый", "EH"),
             ("погашение комиссии", "E"), ("комиссия:", "BI"), ("нужна ли операция", "E"), ("оплата картой", "E"), ("круглая сумма", "E"),
             ("погашение задолженности", "E"), ("бухгалтерские услуги", "N"), ("аренда транспорта", "E"),
             ("по реестру", "E"), ("допиши расшифровку", "H"), ("основное средство", "CD"), ("ремонт:", "EH"),
             ("не распознано", "E"), ("взято из прошлых", "E"), ("в прошлых записях", "E"), ("уже есть в кудир", "E"), ("«содержание операции» другое", "E"), ("организация другая", "F"),
             ("нет строки", "CD"), ("записан", "N"), ("в кудир по этому платежу", "N"), ("в кудир по этому платежу уже есть", "N")]
    for key, cols in rules:
        if key in n:
            return list(cols)
    return ["E"]


def cell_marks(flags, diffs_, infos_):
    """{ключ колонки: 'red'|'yellow'} и общий уровень строки. Красный — не распознано или отличается от КУДиР."""
    marks = {}
    for note, level in [(f, "red" if f.startswith(("не распознано", "не понял", NEEDED, ROW_RED, LOAN_RED)) else "yellow") for f in flags] \
            + [(d, "red") for d in diffs_] + [(i, "yellow") for i in infos_]:
        for col in note_targets(note):
            if marks.get(col) != "red":
                marks[col] = level
    return marks


# ───────────────────────── 5. Запись в КУДиР ─────────────────────────
NEG_FORMAT = "#,##0.00_ ;[Red]\\-#,##0.00\\ "          # как у бухгалтеров для возвратов: красный минус вплотную к числу
YELLOW = "FFF2CC"
RED = "F8CBAD"
NOTE_TITLES = ("ЗАМЕЧАНИЯ (вне таблицы КУДиР)", "ИНН", "Назначение платежа (из выписки)")


def _half_sheets(wb):
    """{1: лист 1 полугодия, 2: лист 2 полугодия} — по началу названия листа."""
    res = {}
    for ws in wb.worksheets:
        t = " ".join(ws.title.lower().split())
        if t.startswith("1 полугод"):
            res[1] = ws
        elif t.startswith("2 полугод"):
            res[2] = ws
    return res


_REF = re.compile(r"(?<![A-Za-z0-9_$'!])((?:'[^']+'|[A-Za-z0-9_]+)!)?(\$?[A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])")


def _shift_formulas(wb, target, tail_start, delta):
    """После вставки/удаления строк сдвигает номера строк в формулах всей книги: ссылки на `target` на строки >= tail_start."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue

                def sub(m, ws=ws):
                    sheet = m.group(1)
                    ref_ws = ws
                    if sheet:
                        name = sheet[:-1].strip("'")
                        if name not in wb.sheetnames:
                            return m.group(0)
                        ref_ws = wb[name]
                    r = int(m.group(4))
                    if ref_ws is target and r >= tail_start:
                        r += delta
                    return f"{sheet or ''}{m.group(2)}{m.group(3)}{r}"

                new = _REF.sub(sub, v)
                if new != v:
                    c.value = new


def _move_tail(wb, ws, tail_start, delta):
    """Сдвигает всё, что ниже строки tail_start (итоги и т.п.), на delta строк вниз (delta<0 — вверх, строки перед ним удаляются).
    Переносит высоты строк и объединённые ячейки и поправляет формулы по всей книге."""
    last = ws.max_row
    merged = [(m.min_row, m.max_row, m.min_col, m.max_col) for m in list(ws.merged_cells.ranges) if m.min_row >= tail_start]
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= tail_start:
            ws.unmerge_cells(str(m))
    heights = {r: ws.row_dimensions[r].height for r in range(tail_start, last + 1) if r in ws.row_dimensions}
    for r in heights:
        del ws.row_dimensions[r]
    if delta > 0:
        ws.insert_rows(tail_start, delta)
    elif delta < 0:
        ws.delete_rows(tail_start + delta, -delta)
    for r, h in heights.items():
        if h is not None:
            ws.row_dimensions[r + delta].height = h
    for r1, r2, c1, c2 in merged:
        ws.merge_cells(start_row=r1 + delta, end_row=r2 + delta, start_column=c1, end_column=c2)
    _shift_formulas(wb, ws, tail_start, delta)


def _total_row(ws, first):
    for r in range(first, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.strip().lower().startswith("итого за"):
            return r
    return None


def _is_mark(cell):
    f = cell.fill
    return f is not None and f.fill_type == "solid" and (f.fgColor.rgb or "")[-6:] in (YELLOW, RED)


MID = "E4DFEC"      # сиреневый: строка вставлена по дате между уже существующими


LOAN_HEAD = "Займы — не входят в доходы и расходы и в «Итого» не попадают"


def _write_loans(wb, halves, half, loans, diffs, infos):
    """Займы вносятся ниже таблицы полугодия (после блока «Итого»), красным, чтобы суммы не попали в формулы итогов."""
    if half not in halves:
        sys.exit(f"В КУДиР нет листа «{half} полугодие» — не знаю, куда вносить займы.")
    ws = halves[half]
    L = template_layout(ws)
    first = L["_head"] + 2
    table_last = max(v for k, v in L.items() if k != "_head" and isinstance(v, int))
    red = PatternFill("solid", fgColor=RED)
    tot = _total_row(ws, first) or first
    last = tot
    for r in range(ws.max_row, tot - 1, -1):
        if any(c.value not in (None, "") for c in ws[r]):
            last = r
            break
    hdr = next((r for r in range(tot, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith("Займы —") or str(ws.cell(r, L["E"]).value or "").startswith("Займы —")), None)
    seen = set()
    if hdr:
        r = hdr + 1
        while r <= ws.max_row and ws.cell(r, L["D"]).value:
            seen.add((str(ws.cell(r, L["C"]).value), ws.cell(r, L["D"]).value.strftime("%d.%m.%Y") if isinstance(ws.cell(r, L["D"]).value, datetime.datetime) else "",
                      float(ws.cell(r, L["K"]).value or ws.cell(r, L["N"]).value or 0)))
            r += 1
        pos = r
    else:
        hdr = last + 2
        ws.cell(hdr, L["E"]).value = LOAN_HEAD
        ws.cell(hdr, L["E"]).font = Font(name="Times New Roman", size=10, bold=True, color="C00000")
        pos = hdr + 1
    proto = first
    styles = {col: copy(ws.cell(proto, col)._style) for col in range(1, table_last + 1)}
    note_cols = None
    for c in ws[L["_head"]]:
        if c.value == NOTE_TITLES[0]:
            note_cols = (c.column, c.column + 1, c.column + 2)
    n_written = 0
    for op, row, flags in sorted(loans, key=lambda x: datetime.datetime.strptime(x[0]["date"], "%d.%m.%Y")):
        amt = float(row.get("K") if row.get("K") is not None else (row.get("N") or 0))
        key = (str(row.get("C")), op["date"], amt)
        if key in seen:
            continue
        seen.add(key)
        r = pos
        for col, st in styles.items():
            ws.cell(r, col)._style = copy(st)
            ws.cell(r, col).fill = red
        ws.cell(r, 1).value = None
        for k in "BCDEFGHIJKLNPQ":
            if L.get(k):
                ws.cell(r, L[k]).value = row.get(k)
        if L.get("M") and L.get("N") and L.get("O"):
            ws.cell(r, L["M"]).value = f"=SUM({openpyxl.utils.get_column_letter(L['N'])}{r}:{openpyxl.utils.get_column_letter(L['O'])}{r})"
        for k in "DJ":
            if L.get(k) and isinstance(row.get(k), datetime.datetime):
                ws.cell(r, L[k]).number_format = ws.cell(proto, L["D"]).number_format
        if note_cols:
            for col, v in zip(note_cols, ("; ".join(list(flags) + diffs.get(id(op), []) + infos.get(id(op), [])), op["cp_inn"], op["purpose"])):
                c = ws.cell(r, col, v)
                c._style = copy(styles[L["E"]])
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.fill = red if col == note_cols[0] else PatternFill(fill_type=None)
        pos += 1
        n_written += 1
    return [f"Займы ({n_written}) на листе «{ws.title.strip()}» внесены ниже таблицы красным и в «Итого» не входят."] if n_written else []



def write_into_kudir(base_path, items, skipped, path, diffs, infos, summaries):
    """Дописывает новые строки в КУДиР (base_path): всё, что там было, остаётся.
    Строки, которые по дате позже последней записи, идут в конец (в пустые заготовки, а если их не хватает — вставкой перед итогами).
    Строки, которые по дате раньше последней записи, вставляются в нужное место по дате (сиреневым), с пояснением, откуда они.
    Итоги и номера строк пересчитываются."""
    wb = openpyxl.load_workbook(base_path)
    halves = _half_sheets(wb)
    by_half = {1: [], 2: []}
    loans_by_half = {1: [], 2: []}
    for it in items:
        is_loan = any(f.startswith(LOAN_RED) for f in it[2])
        (loans_by_half if is_loan else by_half)[1 if int(it[0]["date"][3:5]) <= 6 else 2].append(it)
    info_out = []
    yellow, red, lilac = (PatternFill("solid", fgColor=c) for c in (YELLOW, RED, MID))
    pdate = lambda op: datetime.datetime.strptime(op["date"], "%d.%m.%Y")  # noqa: E731
    for half, rows in by_half.items():
        if not rows:
            continue
        if half not in halves:
            sys.exit(f"В КУДиР нет листа «{half} полугодие» — не знаю, куда вносить строки за {'январь–июнь' if half == 1 else 'июль–декабрь'}.")
        ws = halves[half]
        L = template_layout(ws)
        if L.get("J") and L.get("I") and not ws.cell(L["_head"], L["J"]).value and not ws.cell(L["_head"] + 1, L["J"]).value:
            hc = ws.cell(L["_head"], L["J"])                     # у колонки нет названия — подписываем «Дата» (как столбец срока/даты документа)
            if isinstance(hc, openpyxl.cell.cell.MergedCell):
                hc = next((ws.cell(m.min_row, m.min_col) for m in ws.merged_cells.ranges if hc.coordinate in m), hc)
            if not isinstance(hc, openpyxl.cell.cell.MergedCell):
                hc.value = "Дата"
                hc._style = copy(ws.cell(L["_head"], L["I"])._style)
                if not any(hc.coordinate in m for m in ws.merged_cells.ranges) and any(ws.cell(L["_head"], L["I"]).coordinate in m for m in ws.merged_cells.ranges):
                    ws.merge_cells(start_row=L["_head"], start_column=L["J"], end_row=L["_head"] + 1, end_column=L["J"])
        first = L["_head"] + 2
        table_last = max(v for k, v in L.items() if k != "_head" and isinstance(v, int))
        head = L["_head"]

        def data_rows():
            tot = _total_row(ws, first) or ws.max_row + 1
            return [(r, ws.cell(r, L["D"]).value) for r in range(first, tot)
                    if isinstance(ws.cell(r, L["D"]).value, datetime.datetime)]

        # --- замечания справа от таблицы: колонки (или находим уже существующие) ---
        note_cols = None
        for c in ws[head]:
            if c.value == NOTE_TITLES[0]:
                note_cols = (c.column, c.column + 1, c.column + 2)
        if note_cols is None:
            note_cols = (table_last + 2, table_last + 3, table_last + 4)
            head_style = copy(ws.cell(head, L["E"])._style)
            for col, title, w in zip(note_cols, NOTE_TITLES, (45, 14, 60)):
                c = ws.cell(head, col, title)
                c._style = copy(head_style)
                ws.merge_cells(start_row=head, start_column=col, end_row=head + 1, end_column=col)
                ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

        # --- образец оформления: последняя строка данных без наших пометок, иначе первая заготовка ---
        existing = data_rows()
        last_used = existing[-1][0] if existing else first - 1
        total0 = _total_row(ws, first)
        proto = first if not existing else last_used
        for r, _ in reversed(existing):
            if not _is_mark(ws.cell(r, L["E"])) and ws.cell(r, L["E"]).fill.fgColor.rgb not in ("00" + MID, "FF" + MID):
                proto = r
                break
        styles = {col: copy(ws.cell(proto, col)._style) for col in range(1, ws.max_column + 1)}
        pending = {}                                   # метка -> (операция, строка, замечания, вставлена_по_дате)

        def vat_part(r, row):
            """Колонки НДС (если они есть в КУДиР): сумма НДС из назначения платежа и сумма без НДС. Возвращает замечания."""
            vk = row.get("_vat")
            if not vk or not (L.get("V") or L.get("Kv")):
                return []
            state, vat, rate = vk
            income = row.get("K") is not None
            gross = row.get("K") if income else row.get("N")
            if gross is None:
                return []
            vcol, ncol, gcol = (L.get("Kv"), L.get("Kn"), L.get("K")) if income else (L.get("V"), L.get("W"), L.get("M") or L.get("N"))
            who = "НДС (доход)" if income else "НДС (расход)"
            sign = -1 if gross < 0 else 1
            out = []
            if vcol and state in ("amount", "calc"):
                ws.cell(r, vcol).value = float(vat) * sign
                if sign < 0:
                    ws.cell(r, vcol).number_format = NEG_FORMAT
            if ncol and gcol:
                g_ = openpyxl.utils.get_column_letter(gcol)
                v_ = openpyxl.utils.get_column_letter(vcol) if vcol else None
                ws.cell(r, ncol).value = f"={g_}{r}-{v_}{r}" if v_ else f"={g_}{r}"
                if sign < 0:
                    ws.cell(r, ncol).number_format = NEG_FORMAT
            if state == "amount" and rate and rate > 0:           # сверка: названная сумма НДС должна сходиться со ставкой
                exp = (abs(Decimal(str(gross))) * rate / (100 + rate)).quantize(Decimal("0.01"))
                if abs(exp - vat) > Decimal("0.02"):
                    out.append(f"{who}: в назначении НДС {rate}% = {vat}, а по ставке выходит {exp} — проверь")
            elif state == "calc":
                out.append(f"{who}: в назначении названа только ставка {rate}%, сумма НДС {vat} посчитана мной — проверь")
            elif state == "unparsed":
                out.append(f"{who}: слово «НДС» в назначении есть, но сумму и ставку я не разобрала — впиши НДС сама")
            elif state == "unknown" and not VAT_NONE_CATEGORIES.search(str(row.get("E") or "") + " " + str(row.get("H") or "")):
                out.append(f"{who}: в назначении про НДС ничего нет — проверь, облагается ли эта операция (пока записано без НДС)")
            return out

        def fill(r, op, row, flags, mid, token):
            vat_notes = []
            for col, st in styles.items():
                ws.cell(r, col)._style = copy(st)
                if "\\-* " in (ws.cell(r, col).number_format or ""):      # минус отрицательных сумм — вплотную к числу, а не у левого края
                    ws.cell(r, col).number_format = ws.cell(r, col).number_format.replace("\\-* ", "_-* \\-")
            ws.row_dimensions[r].height = None
            for key in "BCDEFGHIJKLNPQ":
                if L.get(key):
                    ws.cell(r, L[key]).value = row.get(key)
            if L.get("M") and L.get("N") and L.get("O"):
                n_, o_ = openpyxl.utils.get_column_letter(L["N"]), openpyxl.utils.get_column_letter(L["O"])
                ws.cell(r, L["M"]).value = f"=SUM({n_}{r}:{o_}{r})"
            for key in "DJ":                         # даты — только дата, без времени (формат как в колонке «Дата»)
                if L.get(key) and isinstance(row.get(key), datetime.datetime):
                    ws.cell(r, L[key]).number_format = ws.cell(proto, L["D"]).number_format
            for key in "KLMN":                       # возврат: отрицательная сумма — красным, минус вплотную к числу (как у бухгалтеров)
                v = row.get(key) if key != "M" else row.get("N")
                if L.get(key) and isinstance(v, (int, float, Decimal)) and v < 0:
                    ws.cell(r, L[key]).number_format = NEG_FORMAT
            vat_notes = vat_part(r, row)
            flags = list(flags) + vat_notes
            notes = list(flags) + diffs.get(id(op), []) + infos.get(id(op), [])
            if mid:
                for col in range(1, table_last + 1):
                    ws.cell(r, col).fill = lilac
            if any(f.startswith(ROW_REDS) for f in flags):                    # возврат в другом году / займ: красим строку целиком
                for col in range(1, table_last + 1):
                    ws.cell(r, col).fill = red
            if notes:
                marks = cell_marks(flags, diffs.get(id(op), []), infos.get(id(op), []))
                for key, level in marks.items():
                    if L.get(key):
                        ws.cell(r, L[key]).fill = red if (level == "red" or any(f.startswith(ROW_REDS) for f in flags)) else yellow
                for f in flags:                      # комментарий прямо в ячейке: что новое и как записано
                    if f.startswith(ROW_RED):
                        key, txt = "E", "Возврат: " + f.split(": ", 1)[1]
                    elif f.startswith(NEEDED):
                        key, txt = "E", "Бухгалтеру: проверь, нужна ли эта операция в КУДиР.\n" + f.split(": ", 1)[1]
                    elif f.startswith("не распознано — такого назначения"):
                        key, txt = "E", "Раньше такого назначения не встречала. Записала как в выписке:\n«" + op["purpose"][:300] + "»"
                    elif f.startswith("новый контрагент"):
                        key, txt = "F", "Раньше такой организации не встречала. Название записано как в выписке:\n«" + op["cp_name"][:200] + "»"
                    else:
                        continue
                    if L.get(key):
                        cm = openpyxl.comments.Comment(txt, "Выписки → КУДиР")
                        cm.width, cm.height = 330, 120
                        ws.cell(r, L[key]).comment = cm
            for col, v in zip(note_cols, (("§" + token + "§ " if mid else "") + "; ".join(notes), op["cp_inn"], op["purpose"])):
                c = ws.cell(r, col, v)
                c._style = copy(styles[L["E"]])
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.fill = PatternFill(fill_type=None)
            if mid or notes:
                lvl = "red" if notes and "red" in cell_marks(flags, diffs.get(id(op), []), infos.get(id(op), [])).values() else ("yellow" if notes else None)
                ws.cell(r, note_cols[0]).fill = red if lvl == "red" else (yellow if lvl else lilac)

        # --- 1) строки, которые по дате раньше последней записи: вставляем в нужное место ---
        last_date = max((d for _, d in existing), default=None)
        mid_rows = [it for it in rows if last_date and pdate(it[0]) < last_date]
        tail_rows = [it for it in rows if not (last_date and pdate(it[0]) < last_date)]
        for k, (op, row, flags) in enumerate(mid_rows):
            d = pdate(op)
            prev = None
            for r, dd in data_rows():
                if dd <= d:
                    prev = r
            drows = data_rows()
            idx = prev + 1 if prev is not None else (drows[0][0] if drows else first)
            for m in ws.merged_cells.ranges:                  # не разрывать объединённые ячейки
                if m.min_row < idx <= m.max_row:
                    idx = m.max_row + 1
            _move_tail(wb, ws, idx, 1)
            token = f"{len(pending) + 1}"
            pending[token] = (op, row, flags)
            fill(idx, op, row, flags, True, token)
        if mid_rows:
            info_out.append(f"{len(mid_rows)} строк(и) на листе «{ws.title.strip()}» вставлено по дате между существующими записями — они сиреневые, в замечаниях написано, откуда.")

        # --- 2) остальные идут в конец ---
        total = _total_row(ws, first)
        last_used = data_rows()[-1][0] if data_rows() else first - 1
        start = last_used + 1
        if total and len(tail_rows) > total - start:
            extra = len(tail_rows) - (total - start)
            _move_tail(wb, ws, total, extra)
            total += extra
        for i, (op, row, flags) in enumerate(tail_rows):
            fill(start + i, op, row, flags, False, "")
        # --- 3) номера строк и итоги ---
        end = (total or ws.max_row + 1) - 1
        for r in range(first, end + 1):
            v = ws.cell(r, 1).value
            if (isinstance(v, str) and v.startswith("=ROW(")) or v is None:
                ws.cell(r, 1).value = f"=ROW({r}:{r})-{first - 1}"
            m = ws.cell(r, L["M"]).value if L.get("M") else None
            if isinstance(m, str) and m.startswith("=SUM(") and L.get("N") and L.get("O"):
                n_, o_ = openpyxl.utils.get_column_letter(L["N"]), openpyxl.utils.get_column_letter(L["O"])
                ws.cell(r, L["M"]).value = f"=SUM({n_}{r}:{o_}{r})"
        if total:
            for key in "KLMNO":
                if L.get(key) and isinstance(ws.cell(total, L[key]).value, str) and ws.cell(total, L[key]).value.startswith("=SUM("):
                    ltr = openpyxl.utils.get_column_letter(L[key])
                    ws.cell(total, L[key]).value = f"=SUM({ltr}{first}:{ltr}{total - 1})"
        # --- 4) пояснения для вставленных по дате строк: откуда они и между чем вставлены ---
        for r in range(first, end + 1):
            c = ws.cell(r, note_cols[0])
            if isinstance(c.value, str) and c.value.startswith("§"):
                token = c.value[1:c.value.index("§", 1)]
                op, row, flags = pending[token]
                prev_r = next((x for x in range(r - 1, first - 1, -1) if isinstance(ws.cell(x, L["D"]).value, datetime.datetime)), None)
                next_r = next((x for x in range(r + 1, end + 1) if isinstance(ws.cell(x, L["D"]).value, datetime.datetime)), None)

                def ref(x):
                    return ((f"№ {ws.cell(x, L['C']).value} от " if ws.cell(x, L['C']).value not in (None, "") else "строкой без № от ") + f"{ws.cell(x, L['D']).value:%d.%m.%Y}") if x else "начала таблицы"
                src = (f"справка о принадлежности сумм ЕНП «{op.get('src', '')}», списание с ЕНС от {op['date']}" if op.get("ens")
                       else f"{BANK_NAME.get(op.get('bank'), '')}, выписка «{op.get('src', '')}», платёж № {op['docno']} от {op['date']}")
                text = f"Вставлена по дате между записями {ref(prev_r)} и {ref(next_r) if next_r else 'концом таблицы'}. Источник: {src}."
                c.value = text + (" " + c.value[c.value.index("§", 1) + 2:] if c.value.index("§", 1) + 2 < len(c.value) else "")
                cm = openpyxl.comments.Comment("Добавлено программой по дате.\nИсточник: " + src, "Выписки → КУДиР")
                cm.width, cm.height = 330, 110
                ws.cell(r, L["C"]).comment = cm
    for half, loans in loans_by_half.items():
        if loans:
            info_out += _write_loans(wb, halves, half, loans, diffs, infos)
    try:
        razb_notes = razbivka_step(wb, base_path, [it for it in items if not any(f.startswith(LOAN_RED) for f in it[2])], skipped)
    except Exception as e:  # noqa: BLE001
        razb_notes = [f"Лист «Разбивка» не обновлён из-за ошибки: {type(e).__name__}: {e} — обнови его вручную"]
    for n in razb_notes:
        info_out.append(n)
    _skipped_sheet(wb, skipped)
    _summary_sheet(wb, summaries, info_out)
    del wb["Сверка"]          # лист «Сверка» в файле не нужен: итоги сверки печатаются в отчёте программы
    for w in info_out:
        print("ℹ " + w)
    wb.save(path)


def history_rows(path):
    """Все записи готового КУДиР (оба полугодия): для подсказок «как раньше записывали этого контрагента»."""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    for ws in _half_sheets(wb).values():      # листы полугодий находятся по началу названия («1 полугодие…», «2 полугодие…»)
        name = ws.title
        head_row, cols = kudir_columns(ws)
        if not cols:
            continue
        for r in range(head_row + 2, ws.max_row + 1):
            d, e, f = ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value
            if not isinstance(d, datetime.datetime) or not e or not f:
                continue
            amts = [(col, ws.cell(r, col).value) for col in cols["amounts"]
                    if isinstance(ws.cell(r, col).value, (int, float)) and ws.cell(r, col).value]
            if not amts:
                continue
            out.append(dict(date=d, E=str(e).strip(), F=" ".join(str(f).split()), H=ws.cell(r, 8).value,
                            J=ws.cell(r, 10).value, P=ws.cell(r, 16).value,
                            income=amts[0][0] in (cols["income"], cols["subsidy"])))
    return sorted(out, key=lambda x: x["date"])


def apply_history(items, hist):
    """Подсказки из прошлых записей этого же контрагента (по названию организации).
    Нераспознанное заполняется по последней записи (жёлтым — проверить); если распознанное отличается — только заметка."""
    filled = noted = 0
    for op, row, flags in items:
        org = " ".join(str(row.get("F") or "").split())
        if not org or org == " ".join(BANK_NAME.values()):
            continue
        income = bool(op["credit"])
        prev = [h for h in hist if h["F"] == org and h["income"] == income]
        if not prev:
            continue
        last = prev[-1]
        when = last["date"].strftime("%d.%m.%Y")
        generic = row["E"].startswith("Признан доход: оплата с/х продукции (овощи)") \
            and last["E"].startswith("Признан доход: оплата с/х продукции (") and "(овощи)" not in last["E"]
        if generic:
            row["E"] = last["E"]
            flags.append(f"в платеже «овощи», но у этого контрагента раньше писали «{last['E'].split('(')[-1].rstrip(')')}» (от {when}): проверь культуру")
            filled += 1
            continue
        unknown = any(f.startswith(("не распознано", "не понял")) for f in flags)
        if unknown and not row["E"].startswith("ЕНП"):
            flags[:] = [f for f in flags if not f.startswith(("не распознано", "не понял"))]
            row["E"] = last["E"]
            if last["H"]:
                row["H"] = last["H"]
            for k in ("J",):
                if last[k] is not None and not isinstance(last[k], datetime.datetime):
                    row[k] = last[k]
            flags.append(f"взято из прошлых записей этого контрагента (от {when}): проверь, что и сейчас то же")
            filled += 1
        elif " ".join(last["E"].split()) != " ".join((row["E"] or "").split()) and not row["E"].startswith("ЕНП"):
            flags.append(f"в прошлых записях у этого контрагента (от {when}) было: «{' '.join(last['E'].split())}»")
            noted += 1
    return filled, noted


def _summary_sheet(wb, summaries, warnings_out=()):
    """Лист «Сверка»: по каждой выписке сходится ли «итоги банка = черновик + не вошло». Плюс пояснения к цветам."""
    ws = wb.create_sheet("Сверка")
    f, b = Font(name="Arial", size=12), Font(name="Arial", size=12, bold=True)
    head_fill = PatternFill("solid", fgColor="D9E2F3")
    ws.append(["Выписка", "Списания: по выписке", "в черновике", "не вошло", "разница",
               "Поступления: по выписке", "в черновике", "не вошло", "разница"])
    for c in ws[1]:
        c.font, c.fill = b, head_fill
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[1].height = 34
    for sm in summaries:
        sd, sc = sm["stmt"]
        dd, dc = sm["draft"]
        kd, kc = sm["skipped"]
        diff_d = (dd + kd - sd) if sd is not None else None
        diff_c = (dc + kc - sc) if sc is not None else None
        ws.append([sm["label"], sd and float(sd), float(dd), float(kd), diff_d is not None and float(diff_d) or (0 if diff_d is not None else "нет итогов"),
                   sc and float(sc), float(dc), float(kc), diff_c is not None and float(diff_c) or (0 if diff_c is not None else "нет итогов")])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = f
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if c.column > 1:
                c.number_format = "#,##0.00"
    ws.column_dimensions["A"].width = 46
    for col in "BCDEFGHI":
        ws.column_dimensions[col].width = 17
    ws.append([])
    ws.append(["Разница должна быть 0: все операции выписки либо попали в черновик, либо перечислены на листе «Не вошло в черновик»."])
    ws.append([])
    ws.append(["Жёлтая ячейка — бухгалтеру проверить (причина в столбце замечаний справа от таблицы)."])
    ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=YELLOW)
    ws.append(["Красная ячейка — не распознано или отличается от готового КУДиР (причина справа)."])
    ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=RED)
    ws.append(["Сиреневая строка — вставлена по дате между уже существующими записями (в замечаниях написано, откуда она)."])
    ws.cell(ws.max_row, 1).fill = PatternFill("solid", fgColor=MID)
    ws.append(["Три столбца справа от таблицы (замечания, ИНН, назначение платежа) — только для проверки, в КУДиР они не нужны."])
    for w in warnings_out:
        ws.append([])
        ws.append(["ℹ " + w])
    for r in range(ws.max_row - 3 - 2 * len(warnings_out) + 0, ws.max_row + 1):
        ws.cell(r, 1).font = f


def _skipped_sheet(wb, skipped):
    """Два листа: «ЕНС» (пополнения единого налогового счёта) и «Не вошло в черновик» (всё остальное)."""
    for old in ("Не вошло в черновик", "Сверка"):          # листы прошлого запуска (КУДиР уже мог быть результатом программы): пересоздаём
        if old in wb.sheetnames:
            del wb[old]
    ens = [x for x in skipped if x[1] == ENS_REASON or x[1].startswith(ENS_PREFIX)]
    if "ЕНС" in wb.sheetnames:                             # лист ЕНС накапливается: прежние платежи остаются, новые дописываются
        have = {(op["date"], str(op["docno"]), op["debit"] or op["credit"]) for op, _ in ens}
        for row in wb["ЕНС"].iter_rows(min_row=2, values_only=True):
            row = list(row) + [None] * 8
            if not re.fullmatch(DATE_RE, str(row[0] or "")):
                continue
            amt = Decimal(str(row[2] or row[3] or 0))
            key = (str(row[0]), str(row[1]), amt)
            if key in have:
                continue
            have.add(key)
            ens.append((dict(date=str(row[0]), docno=str(row[1] or ""), debit=Decimal(str(row[2])) if row[2] else None,
                             credit=Decimal(str(row[3])) if row[3] else None, bank_text=row[4] or "", cp_name=row[5] or "",
                             purpose=row[6] or ""), row[7] or ENS_REASON))
        del wb["ЕНС"]
        had_ens = True
    else:
        had_ens = False
    if ens or had_ens:                                     # лист ЕНС из шаблона остаётся и пустым (человек сам решит, нужен ли он)
        _skipped_sheet_one(wb, ens, "ЕНС", "Пояснение")
    _skipped_sheet_one(wb, [x for x in skipped if not (x[1] == ENS_REASON or x[1].startswith(ENS_PREFIX))], "Не вошло в черновик", "Почему пропущено")


ENS_NOTE = ("Этот лист нужен тем, у кого есть работники. Пополнение ЕНС не считается расходом: расходом признаётся только списание с ЕНС налогов и взносов за работников. "
            "Поэтому ЕНС вынесен на отдельный лист: так операции не теряются. По справке ЕНС (КНД 1120502) Книговод раскладывает списания по строкам КУДиР, а здесь остаётся список самих пополнений. "
            "Как пользоваться: загрузите справку вместе с выпиской, и список заполнится сам; можно вносить и вручную. Если работников нет, лист можно удалить.")


def _skipped_sheet_one(wb, skipped, title, last_head):
    """Лист со списком операций: перенос текста, строки по высоте текста, итоги. Лист «ЕНС» оформлен как листы полугодий КУДиР (Times New Roman, голубая шапка, чёрная сетка)."""
    ws2 = wb.create_sheet(title)
    kudir_style = title == "ЕНС"
    if kudir_style:
        f, bold = Font(name="Times New Roman", size=9), Font(name="Times New Roman", size=9, bold=True)
        head_font = Font(name="Times New Roman", size=8, bold=True, italic=True)
        head_fill = PatternFill("solid", fgColor="DDEBF7")
        line = Side(style="thin", color="000000")
        body_h = "center"
    else:
        f, bold = Font(name="Arial", size=12), Font(name="Arial", size=12, bold=True)
        head_font, head_fill = bold, PatternFill("solid", fgColor="D9E2F3")
        line = Side(style="thin", color="BFBFBF")
        body_h = None
    group_fill = PatternFill("solid", fgColor="F2F2F2")
    widths = [13, 11, 15, 15, 20, 32, 75, 55] if not kudir_style else [11, 10, 13, 13, 16, 28, 60, 40]
    heads = ["Дата", "№", "Списано", "Поступило", "Банк", "Кто", "Назначение платежа", last_head]
    if kudir_style:
        ws2.append(["ЕНС — пополнения единого налогового счёта"])
        ws2["A1"].font = Font(name="Times New Roman", size=12, bold=True)
        ws2.append([ENS_NOTE])
        ws2["A2"].font = Font(name="Times New Roman", size=9, italic=True, color="595959")
        ws2["A2"].alignment = Alignment(wrap_text=True, vertical="top")
        ws2.merge_cells("A2:H2")
        ws2.row_dimensions[2].height = 66
        ws2.append([])
    ws2.append(heads)
    hr = ws2.max_row
    for c in ws2[hr]:
        c.font, c.fill = head_font, head_fill
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if kudir_style:
            c.border = Border(left=line, right=line, top=line, bottom=line)
    ws2.row_dimensions[hr].height = 30 if not kudir_style else 24
    border = Border(left=line, right=line, top=line, bottom=line)

    def lines(text, width):
        return sum(max(1, -(-len(part) // max(1, int(width * 0.95)))) for part in str(text or "").split("\n"))

    def dkey(x):
        d = x[0]["date"]
        if title == "ЕНС":                       # лист ЕНС — просто по датам, последняя операция внизу
            return (d[6:] + d[3:5] + d[:2], x[1])
        return (x[1], d[6:] + d[3:5] + d[:2])

    for op, reason in sorted(skipped, key=dkey):
        ws2.append([op["date"], op["docno"], op["debit"] and float(op["debit"]), op["credit"] and float(op["credit"]),
                    op.get("bank_text") or BANK_NAME.get(op.get("bank"), ""), op["cp_name"], op["purpose"], reason])
        r = ws2.max_row
        for c in ws2[r]:
            c.font, c.border = f, border
            c.alignment = Alignment(wrap_text=True, vertical="top" if not kudir_style else "center", horizontal=body_h if c.column in (1, 2, 3, 4, 5) else None)
        for col in (3, 4):
            ws2.cell(r, col).number_format = "#,##0.00"
        n = max(lines(ws2.cell(r, i + 1).value, w) for i, w in enumerate(widths) if i not in (2, 3))
        ws2.row_dimensions[r].height = max(24, (17 if not kudir_style else 13) * n + 6)
    if kudir_style and not skipped:                  # пустой лист (шаблон): показываем несколько пустых строк с сеткой
        for _ in range(8):
            ws2.append([None] * 8)
            for c in ws2[ws2.max_row]:
                c.font, c.border = f, border
                if c.column in (3, 4):
                    c.number_format = "#,##0.00"
    for i, w in enumerate(widths, start=1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws2.freeze_panes = f"A{hr + 1}"
    ws2.sheet_view.zoomScale = 110
    if kudir_style and not skipped:
        return
    ws2.append([])
    ws2.append(["Итого по причинам"])
    ws2.cell(ws2.max_row, 1).font = bold
    by = {}
    for op, reason in skipped:
        t = by.setdefault(reason, [0, Decimal(0), Decimal(0)])
        t[0] += 1
        t[1] += op["debit"] or 0
        t[2] += op["credit"] or 0
    for reason, (n, d, c) in by.items():
        ws2.append([f"{n} шт.", None, float(d) or None, float(c) or None, None, None, None, reason])
        r = ws2.max_row
        for cell in ws2[r]:
            cell.font, cell.fill = f, group_fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        for col in (3, 4):
            ws2.cell(r, col).number_format = "#,##0.00"
        ws2.row_dimensions[r].height = max(24, (17 if not kudir_style else 13) * lines(reason, 55) + 6)


def write_draft(items, skipped, path, diffs=None, infos=None, base=None, summaries=None):
    """Результат = КУДиР `base` (КУДиР клиента или пустой шаблон) + новые строки."""
    base = base or str(DATA_DIR / "kudir_template.xlsx")
    if not Path(base).exists():
        sys.exit("Не найден kudir_template.xlsx (лежит в папке с данными программы) — без него новый КУДиР не создать.")
    write_into_kudir(base, items, skipped, path, diffs or {}, infos or {}, summaries or [])



# ───────────────────────── ЕНС: справка о принадлежности сумм ЕНП (КНД 1120502) ─────────────────────────
ENS_KBK_RE = re.compile(r"(\d\d\.\d\d\.\d{4})\s*(\d+\.\d\d)\s+(18\d{18})\s+(\d{8})\s*(\d\d\.\d\d\.\d{4})?")
ENS_REFUND_KBK = "18201061201010000610"          # «возвращено на р/с»: деньги с ЕНС вернули на счёт
ENS_BUSINESS = {                                  # КБК, которые вносятся в КУДиР: (порядок, «Содержание операции», «Расшифровка»)
    "18210201000010000160": (1, "Признан расход: уплачены страховые взносы, распределяемые по видам страхования на ОПС, ОМС и ОСС (зачтено с ЕНС)", "за работников"),
    "18210202000010000160": (0, "Признан расход: уплачены страховые взносы в совокупном фиксированном размере (зачтено с ЕНС)", "за ИП за {year}г"),
    "18210102010010000110": (2, "Признан расход: уплачен НДФЛ агента (зачтено с ЕНС)", "за работников \n(НДФЛ)"),
    "18210102210010000110": (3, "Признан расход: уплачен НДФЛ с доходов в районах с особыми условиями 13%  (зачтено с ЕНС)", "за работников \n(НДФЛ  рк)"),
}
ENS_TYPE_WORDS = [("совокупном фиксированном", "18210202000010000160"), ("распределяемые по видам", "18210201000010000160"),
                  ("ндфл агента", "18210102010010000110"), ("особыми условиями", "18210102210010000110")]
ENS_ORG = "Казначейство России\n (ФНС России)"
ENS_PREFIX = "ЕНС: "          # причины для листа «ЕНС» начинаются так


def _edt(s):
    d, m, y = s.split(".")
    return (int(y), int(m), int(d))


def parse_spravka(path):
    """Справка КНД 1120502 -> dict(inn, fio, period, over [(дата, сумма, КБК)], writeoffs [(дата, сумма, КБК, срок)], контрольные суммы)."""
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        # электронная подпись (шрифт Tahoma) налезает на последнюю строку страницы и портит её — выкидываем знаки штампа
        txt = "\n".join((pg.filter(lambda o: o.get("object_type") != "char" or "Tahoma" not in str(o.get("fontname", ""))).extract_text() or "")
                        for pg in pdf.pages)
    if "1120502" not in txt or "Раздел II" not in txt:
        raise ValueError("это не справка о принадлежности сумм ЕНП (КНД 1120502)")
    i2 = txt.find("Раздел II")
    sec1, sec2 = txt[:i2], txt[i2:]
    inn = re.search(r"ИНН\s+(\d{10,12})", txt).group(1)
    fio = re.search(r"\n([А-ЯЁ][а-яё\-]+ [А-ЯЁ][а-яё]+(?: [А-ЯЁ][а-яё]+)?), ИНН", txt)
    per = re.search(r"за период с (\d\d\.\d\d\.\d{4}) по (\d\d\.\d\d\.\d{4})", txt)
    over = []
    if "3. Учет переплаты" in sec1:
        for m in ENS_KBK_RE.finditer(sec1.split("3. Учет переплаты")[-1]):
            over.append((m.group(1), Decimal(m.group(2)), m.group(3)))
    wr = []
    for m in ENS_KBK_RE.finditer(sec2):
        d, a, k, _, srok = m.groups()
        wr.append((d, Decimal(a), k, srok or d))
    def hdr(name):
        mm = re.search(name + r"\s+([\d\s]+\.\d\d)", txt)
        return Decimal(mm.group(1).replace(" ", "")) if mm else None
    mo = re.search(r"Итого по суммам, учтённым с\s*обязательств\s*x+\s+([\d.]+)", sec1)
    return dict(inn=inn, fio=fio.group(1) if fio else "", period=(per.group(1), per.group(2)) if per else None,
                over=over, wr=wr, head_writeoff=hdr("Списания"), head_over=Decimal(mo.group(1)) if mo else None,
                number=(re.search(r"№ (\d\d\d-\d+) от (\d\d\.\d\d\.\d{4})", txt) or [None, None])[0] if False else None)


def ens_build_rows(over, wr):
    """Что вносить в КУДиР из справки. Возвращает (rows, skipped_other, notes).
    rows: [(дата, КБК, срок, [плюсы], [минусы])]; строка = одно списание на (дату, КБК, срок уплаты).
    Переплата «из ОКНО» уменьшает расход: в строке с той же датой и КБК, иначе — в ближайших более ранних (пока не погасится),
    иначе в более поздних. Одинаковые плюс и минус гасят друг друга. Переплата, которую вернули на р/с, не вычитается
    (возврат придёт из выписки банка). Строка, ушедшая в ноль, не пишется."""
    notes, other = [], []
    over = list(over)
    refunds = [w for w in wr if w[2] == ENS_REFUND_KBK]
    for d, a, k, s in refunds:
        pair = next((x for x in sorted(over, key=lambda x: _edt(x[0]), reverse=True) if x[1] == a and _edt(x[0]) <= _edt(d)), None)
        if pair:
            over.remove(pair)
            notes.append(f"возврат на р/с {a:,.2f} ₽ от {d} гасит переплату от {pair[0]} — из ЕНС-строк не вычитаю, возврат вносится из выписки банка")
        else:
            notes.append(f"возврат на р/с {a:,.2f} ₽ от {d}: пары среди переплат не нашла — проверь вручную")
        other.append(((d, a, k, s), ENS_PREFIX + "возврат денежных средств с ЕНС на расчётный счёт — вносится из выписки банка (как возврат)"))
    groups = {}
    for d, a, k, s in wr:
        if k == ENS_REFUND_KBK:
            continue
        if k in ENS_BUSINESS:
            groups.setdefault((d, k, s), []).append(a)
        elif k.startswith("1821606") or k.startswith("1821060"):
            other.append(((d, a, k, s), ENS_PREFIX + "налог физического лица (земля, имущество, транспорт) — в КУДиР ИП не вносится"))
        elif k.startswith("18211617"):
            other.append(((d, a, k, s), ENS_PREFIX + "пени — в КУДиР не вносятся (бухгалтеру: подтвердить)"))
        else:
            other.append(((d, a, k, s), ENS_PREFIX + "другой КБК — в КУДиР не вносится, проверь"))
    minus = {g: [] for g in groups}
    left = {g: sum(v) for g, v in groups.items()}
    for d, a, k in sorted(over, key=lambda x: _edt(x[0])):
        if k not in ENS_BUSINESS:
            continue
        rest = a
        same = [g for g in groups if g[1] == k and g[0] == d]
        earlier = sorted((g for g in groups if g[1] == k and _edt(g[0]) < _edt(d)), key=lambda g: _edt(g[0]), reverse=True)
        later = sorted((g for g in groups if g[1] == k and _edt(g[0]) > _edt(d)), key=lambda g: _edt(g[0]))
        for g in same + earlier + later:
            if rest <= 0:
                break
            take = min(rest, left[g])
            if take > 0:
                minus[g].append(take)
                left[g] -= take
                rest -= take
        if rest > 0:
            notes.append(f"переплата {a:,.2f} ₽ от {d} (КБК …{k[-8:-5]}) не уместилась в расходы — {rest:,.2f} ₽ не вычтено, проверь")
    rows = []
    for g, plus in groups.items():
        p, m = plus[:], minus[g][:]
        for x in list(m):
            if x in p:
                p.remove(x)
                m.remove(x)
        if sum(p) - sum(m) == 0:
            continue
        rows.append((g[0], g[1], g[2], p, m))
    rows.sort(key=lambda r: (_edt(r[0]), ENS_BUSINESS[r[1]][0], _edt(r[2])))
    return rows, other, notes


def _dstr(x):
    s = format(Decimal(x).normalize(), "f")
    return s


def ens_amount(p, m):
    """Число или формула как у бухгалтеров: =7741.8-0.4 ; =0.2+2145+0.58."""
    if not m and len(p) == 1:
        return float(p[0])
    f = "=" + "+".join(_dstr(x) for x in p) if p else "=0"
    if m:
        f += "-" + _dstr(sum(m, Decimal(0)))
    return f


def _formula_value(v):
    """Значение ячейки-суммы: число или формула вида =a+b-c (только числа и + -)."""
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    if isinstance(v, str) and re.fullmatch(r"=?\s*[\d.,+\-\s]+", v):
        try:
            return sum((Decimal(t.replace(",", ".")) for t in re.findall(r"[+\-]?\s*\d+(?:[.,]\d+)?", v.replace(" ", ""))), Decimal(0))
        except Exception:  # noqa: BLE001
            return None
    return None


def kudir_ens_rows(path):
    """Строки «Казначейство» уже внесённые в КУДиР: {(дата, КБК-тип, срок): [суммы]}."""
    out = defaultdict(list)
    wbf = openpyxl.load_workbook(path)                     # с формулами: суммы вида =7741.8-0.4
    wbv = openpyxl.load_workbook(path, data_only=True)
    for ws in _half_sheets(wbf).values():
        wsv = wbv[ws.title]
        head_row, cols = kudir_columns(ws)
        if not cols or not cols.get("bez"):
            continue
        for r in range(head_row + 2, ws.max_row + 1):
            e, f, d = ws.cell(r, 5).value, ws.cell(r, 6).value, ws.cell(r, 4).value
            if not (isinstance(e, str) and isinstance(f, str) and "казначейство" in f.lower() and isinstance(d, datetime.datetime)):
                continue
            el = e.lower()
            kbk = next((k for w, k in ENS_TYPE_WORDS if w in el), None)
            if not kbk:
                continue
            srok = ws.cell(r, 10).value
            srok = srok.strftime("%d.%m.%Y") if isinstance(srok, datetime.datetime) else None
            val = wsv.cell(r, cols["bez"]).value
            val = Decimal(str(round(val, 2))) if isinstance(val, (int, float)) else _formula_value(ws.cell(r, cols["bez"]).value)
            out[(d.strftime("%d.%m.%Y"), kbk)].append((srok, val))
    return out


def kudir_inn(path):
    """ИНН владельца КУДиР с титульного листа (цифры по одной в ячейке)."""
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception:  # noqa: BLE001
        return None
    for ws in wb.worksheets:
        if ws.title.lower().startswith("титул"):
            for row in ws.iter_rows(min_row=8, max_row=24):
                digits = [str(c.value) for c in row if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and 0 <= c.value <= 9 and float(c.value).is_integer()]
                if len(digits) in (10, 12):
                    return "".join(str(int(float(x))) for x in digits)
    return None


# ───────────────────────── Проверка: та ли это выписка для этого КУДиР ─────────────────────────
_NOT_SURNAME = {"кудир", "есхн", "усн", "пример", "книга", "черновик", "клиент", "кфх", "гкфх", "год", "копия", "новый", "файл", "готовый", "ооо"}


def _inorm(t):
    return re.sub(r"\s+", " ", str(t or "")).lower().replace("ё", "е")


def statement_header(path):
    """Шапка выписки (где указан владелец счёта): первые строки PDF или Excel."""
    try:
        if Path(path).suffix.lower() in (".xlsx", ".xlsm"):
            ws = openpyxl.load_workbook(path, data_only=True, read_only=True).worksheets[0]
            rows = []
            for i, r in enumerate(ws.iter_rows(values_only=True)):
                if i >= 14:
                    break
                rows.append(" ".join(str(x) for x in r if x not in (None, "")))
            return " ".join(rows)
        with pdfplumber.open(path) as pdf:
            return " ".join((pdf.pages[0].extract_text() or "").split("\n")[:16])
    except Exception:  # noqa: BLE001
        return ""


def statement_owner_name(head):
    """Как владелец счёта назван в шапке выписки (для показа человеку), или None."""
    h = re.sub(r"\s+", " ", head)
    for rx in (r"ПРЕДПРИНИМАТЕЛЬ ([А-ЯЁ\-]+(?: [А-ЯЁ\-]+){1,2})", r"(?:Наименование:|Владелец сч[её]та:?|Клиент:?)\s*(?:Индивидуальный предприниматель |ГЛАВА КРЕСТЬЯНСКОГО \(ФЕРМЕРСКОГО\) ХОЗЯЙСТВА |ГЛАВА КФХ )?([А-ЯЁ][А-Яа-яЁё\-]+(?: [А-ЯЁ][А-Яа-яЁё\-]+){1,2})",
               r"Индивидуальный предприниматель ([А-ЯЁ][а-яё\-]+(?: [А-ЯЁ][а-яё\-]+){1,2})"):
        m = re.search(rx, h)
        if m:
            return m.group(1).title()
    return None


def book_identity(kudir_path, farmer):
    """Кто владелец КУДиР: ИНН с титульного листа, ФИО оттуда же, фамилия из названия файла и из имени клиента."""
    inn, names, words = None, [], []
    if kudir_path:
        inn = kudir_inn(kudir_path)
        names = kudir_owner_names(kudir_path)
        words += re.findall(r"[А-ЯЁ][а-яё\-]{3,}", Path(kudir_path).stem)
    words += re.findall(r"[А-ЯЁ][а-яё\-]{3,}", str(farmer or ""))
    surn = {_inorm(n.split()[0]) for n in names} | {_inorm(w) for w in words if _inorm(w) not in _NOT_SURNAME}
    shown = names[0] if names else (Path(kudir_path).stem if kudir_path else str(farmer or "")).strip()
    return dict(inn=inn, surnames={x for x in surn if len(x) >= 4}, shown=shown)


def identity_problem(stmt_paths, kudir_path=None, farmer=None):
    """Если владелец выписки и владелец КУДиР, похоже, разные люди — возвращает текст для человека, иначе None.
    Сначала сверяется ИНН (титульный лист КУДиР ↔ ИНН владельца счёта в выписке), если его нет — фамилия (титульный лист, название файла, имя клиента)."""
    book = book_identity(kudir_path, farmer)
    if not book["inn"] and not book["surnames"]:
        return None
    for p in stmt_paths:
        head = statement_header(p)
        hl = _inorm(head)
        same = None
        if book["inn"]:
            if book["inn"] in re.sub(r"[ \-]", "", head):
                same = True
            else:
                try:
                    with contextlib.redirect_stderr(io.StringIO()):
                        own = {i for i in _parse_statement_raw(p)[3] if len(i) == 12}
                except BaseException:  # noqa: BLE001
                    own = set()
                if own:
                    same = book["inn"] in own
        if same is None and book["surnames"] and hl.strip():
            if re.search(r"предпринимател|хозяйств|кфх|ип\b|владелец|клиент|наименование", hl):
                same = any(s[:max(4, len(s) - 2)] in hl for s in book["surnames"])
        if same is False:
            who = statement_owner_name(head)
            return (f"ФИО не совпадают. В выписке «{Path(p).name}» владелец счёта: {who or 'другой человек (по ИНН)'}, "
                    f"а КУДиР принадлежит: {(book['shown'] or 'другому человеку').rstrip('.')}.")
    return None



def ens_items(spr_paths, kudir_path, farmer_names=()):
    """Из справок(и) -> (items, skipped, report_lines). items — строки в формате общей записи (op, row, flags)."""
    items, skipped, rep = [], [], []
    have = kudir_ens_rows(kudir_path) if kudir_path else {}
    own_inn = kudir_inn(kudir_path) if kudir_path else None
    seen = set()
    for path in spr_paths:
        name = Path(path).name
        sp = parse_spravka(path)
        if own_inn and sp["inn"] != own_inn:
            raise SystemExit(f"Справка «{name}» выдана на ИНН {sp['inn']} ({sp['fio']}), а КУДиР — на ИНН {own_inn}. Это справка другого человека — не вношу.")
        sw = sum((w[1] for w in sp["wr"]), Decimal(0))
        so = sum((o[1] for o in sp["over"]), Decimal(0))
        ok_w = sp["head_writeoff"] is None or sw == sp["head_writeoff"]
        ok_o = sp["head_over"] is None or so == sp["head_over"]
        rep.append(f"Справка «{name}»: {sp['fio']}, ИНН {sp['inn']}, период {sp['period'][0]}–{sp['period'][1]}" if sp["period"] else f"Справка «{name}»")
        rep.append(f"  списаний {len(sp['wr'])} на {sw:,.2f} " + ("✓ сошлось с итогом справки" if ok_w else f"⚠ НЕ СОШЛОСЬ с итогом справки ({sp['head_writeoff']:,.2f}) — часть строк могла не прочитаться!")
                   + f"; переплат {len(sp['over'])} на {so:,.2f} " + ("✓" if ok_o else f"⚠ НЕ СОШЛОСЬ с итогом справки ({sp['head_over']:,.2f})"))
        rows, other, notes = ens_build_rows(sp["over"], sp["wr"])
        rep += ["  • " + n for n in notes]
        for (d, a, k, s), reason in other:
            op = dict(date=d, docno="справка", cp_inn="", cp_name="Казначейство России (ФНС России)", bank=None, bank_text="ЕНС",
                      purpose=f"Справка ЕНП: КБК {k}, срок уплаты {s}", debit=a, credit=None, src=name, ens=True)
            skipped.append((op, reason))
        new = dup = diff = 0
        for d, k, s, p, m in rows:
            key = (d, k, s)
            if key in seen:
                continue
            seen.add(key)
            tot = sum(p, Decimal(0)) - sum(m, Decimal(0))
            op = dict(date=d, docno="справка", cp_inn="", cp_name="Казначейство России (ФНС России)", bank=None, bank_text="ЕНС",
                      purpose=f"Справка ЕНП ({name}): списание {d}, срок уплаты {s}, КБК {k}: " + ("+".join(_dstr(x) for x in p) + (f" − {_dstr(sum(m, Decimal(0)))} (переплата)" if m else "")),
                      debit=tot, credit=None, src=name, ens=True)
            mine = [x for x in have.get((d, k), []) if x[0] == s]
            if mine:
                if any(v == tot for _, v in mine):
                    dup += 1
                    skipped.append((op, ENS_PREFIX + "уже есть в КУДиР (дата, срок и сумма совпали) — второй раз не вношу"))
                else:
                    diff += 1
                    skipped.append((op, ENS_PREFIX + f"в КУДиР на эту дату и срок уже есть строка на другую сумму ({', '.join(f'{v:,.2f}' for _, v in mine if v is not None)} вместо {tot:,.2f}) — не дублирую, проверь"))
                continue
            row = dict(B=None, C=None, D=datetime.datetime.strptime(d, "%d.%m.%Y"), E=ENS_BUSINESS[k][1], F=ENS_ORG, G="-",
                       H=ENS_BUSINESS[k][2].format(year=_edt(s)[0]), I="-", J=datetime.datetime.strptime(s, "%d.%m.%Y"),
                       K=None, L=None, N=ens_amount(p, m), P=None, Q=None)
            flags = []
            if tot < 0:
                flags.append(ROW_RED + ": итог строки отрицательный (переплат больше, чем списаний) — разберись вручную")
            elif m:
                flags.append("ЕНС: из справки вычтена переплата " + f"{sum(m, Decimal(0)):,.2f}".replace(",", " ") + " ₽ (учтена с обязательства из ОКНО)")
            op["_tot"] = tot
            items.append((op, row, flags))
            new += 1
        rep.append(f"  новых строк в КУДиР: {new}; уже были: {dup}; есть, но на другую сумму: {diff}; не вносится (физлица, пени, возвраты): {len(other)}")
    return items, skipped, rep



# ───────────────────────── Лист «Разбивка»: годовая сводка по КУДиР ─────────────────────────
# Бухгалтер ведёт её руками: по каждой категории (налоги, ГСМ, запчасти, семена…) — сумма строк КУДиР за 1 полугодие (колонка D)
# и 2 полугодие (колонка E); справа — доходы по культурам (J, K); внизу — таблица платежей в ЕНС. Программа дописывает туда новые строки:
# к числу, которое уже стоит у бухгалтера, прибавляется сумма новых строк этой категории (если ячейка пустая — ставится сумма всех строк
# категории за полугодие). Изменённые ячейки жёлтые, с комментарием: что было и что добавлено.
def razb_cat(e, h=""):
    """Категория строки КУДиР для сводки: ('exp', ключ) для расходов, ('inc', вид, подпись) для доходов."""
    e = re.sub(r"\s+", " ", str(e or "")).lower()
    h = re.sub(r"\s+", " ", str(h or "")).lower()
    if "доход" in e[:20]:
        if "наличн" in e:
            return ("inc", "внесено", "")
        m = re.search(r"\(([^)]*)\)", e)
        x = m.group(1) if m else ""
        if "с/х услуг" in e:
            return ("inc", "услуги", x)
        if "с/х продукц" in e:
            return ("inc", "продукция", x)
        if "субсиди" in e or "грант" in e:
            return ("inc", "субсидия", x)
        if "прочее" in e:
            return ("inc", "прочие", x)
        return ("inc", "?", e[:40])
    for word, key in (("ндфл", "ндфл"), ("оплату труда", "зарплата"), ("зар.плата", "зарплата"), ("на осс от нс", "осфр"),
                      ("распределяемые по видам", "фнс"), ("совокупном фиксированном", "ип_взносы"), ("бух", "бух"),
                      ("процент", "проценты"), ("банковское обслуживание", "комиссии"), ("лизинг", "лизинг"),
                      ("основных средств", "ос"), ("ремонт", "ремонт"), ("апробац", "апробация"), ("отбор проб", "апробация")):
        if word in e:
            return ("exp", key)
    if "гсм" in e or "дизельн" in e:
        return ("exp", "масло" if re.search(r"масл|смазк|тосол|антифриз", e + " " + h) else "дт")
    for word, key in (("запчаст", "запчасти"), ("семен", "семена"), ("удобрен", "удобрения")):
        if word in e:
            return ("exp", key)
    if re.search(r"оплата за пав|оплата пав", e):
        return ("exp", "пав")
    for word, key in (("сзр", "сзр"), ("электроэнерг", "электро"), ("стройматериал", "строй"), ("корм", "корма"),
                      ("вет.услуг", "вет_услуги"), ("вет.препарат", "вет_препараты"), ("крс", "крс"), ("транспортных услуг", "транспорт"),
                      ("услуг сторонних организаций", "сторонние"), ("услуг связи", "связь")):
        if word in e:
            return ("exp", key)
    if "аренд" in e:
        return ("exp", "аренда_земли" if "земл" in e else "аренда_имущества")
    if "материальный расход: прочее" in e:
        return ("exp", "прочие_тмц")
    return ("exp", "?")


RAZB_LABELS = [("подоходн", "ндфл"), ("зарплат", "зарплата"), ("осфр", "осфр"), ("(фнс)", "фнс"), ("за ип", "ип_взносы"),
               ("бухгалтерск", "бух"), ("ремонт", "ремонт"), ("запчасти", "запчасти"), ("масло", "масло"),
               ("вет. услуг", "вет_услуги"), ("вет. препарат", "вет_препараты"), ("сено", "корма"), ("корм", "корма"),
               ("семена", "семена"), ("удобрен", "удобрения"), ("защиты растений", "сзр"), ("электроэнерг", "электро"),
               ("стройматериал", "строй"), ("апробац", "апробация"), ("прочие тмц", "прочие_тмц"), ("транспортные", "транспорт"),
               ("услуги связи", "связь"), ("сторонних", "сторонние"), ("% по кредиту", "проценты"), ("кредитной организации", "комиссии"),
               ("крс", "крс"), ("оплата лизинга", "лизинг"), ("аренда земли", "аренда_земли"), ("аренда имущества", "аренда_имущества")]


def _razb_key(b, c):
    t = " ".join(str(c or "").lower().split())
    if not t:
        return "строй" if "стройматериал" in " ".join(str(b or "").lower().split()) else None
    if t == "пав":
        return "пав"
    if t.startswith("дт"):
        return "дт"
    for w, k in RAZB_LABELS:
        if w in t:
            return k
    return None


def _stems(text):
    skip = ("оплата", "услуги", "услуг", "продукция", "продукции", "доход")
    return {w[:5] for w in re.findall(r"[а-яёa-z]{4,}", str(text or "").lower().replace("ё", "е")) if w not in skip}


def _razb_cat_col(e, h, in_income_col):
    """Категория с поправкой на колонку, в которой стоит сумма (текст «Признан доход» у возвратов бывает при сумме в расходах и наоборот)."""
    cat = razb_cat(e, h)
    if in_income_col and cat[0] == "exp":
        return ("inc", "?", str(e)[:40])
    if not in_income_col and cat[0] == "inc":
        return ("exp", "?")
    return cat


def _refund_no(text):
    m = REF_RE.search(text or "")
    if m:
        return m.group(1)
    m = re.search(r"(?:№|n)\s*(\d+)", text or "", re.I)
    return m.group(1) if m else None


def _resolve_refunds(rows):
    """Возврат вносится в сводку со своим знаком (минус) в ту же категорию, что и исходный платёж: категорию берём по номеру платежа из назначения."""
    by_no = defaultdict(list)
    for o in rows:
        if o["cat"][1] != "?" and o.get("no"):
            by_no[o["no"]].append(o)
    for o in rows:
        if o["cat"][1] == "?" and "возврат" in o.get("text", "").lower():
            no = _refund_no(o["text"])
            hit = next((x for x in by_no.get(no, []) if x["income"] == o["income"] and x["year"] == o["year"]), None) if no else None
            if hit:
                o["cat"] = hit["cat"]


def razb_rows_of(path):
    """Строки КУДиР (оба полугодия): полугодие, категория, сумма. Суммы — из кэша Excel."""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    for ws in _half_sheets(wb).values():
        half = 1 if ws.title.lower().startswith("1") else 2
        head_row, cols = kudir_columns(ws)
        if not cols:
            continue
        for r in range(head_row + 2, ws.max_row + 1):
            d, e = ws.cell(r, 4).value, ws.cell(r, 5).value
            if not isinstance(d, datetime.datetime) or not e or str(e).startswith("Займ"):
                continue
            inc = sum((ws.cell(r, c).value for c in (cols["income"], cols["subsidy"]) if c and isinstance(ws.cell(r, c).value, (int, float))), 0)
            exp = sum((ws.cell(r, c).value for c in (cols["bez"], cols["cash"]) if c and isinstance(ws.cell(r, c).value, (int, float))), 0)
            out.append(dict(half=half, cat=_razb_cat_col(e, ws.cell(r, 8).value, bool(inc)), amt=Decimal(str(round(inc or exp, 2))),
                            no=str(ws.cell(r, 3).value or "").strip(), text=str(e), year=d.year, income=bool(inc)))
    _resolve_refunds(out)
    return out


# ───────────────────────── Лист «Разбивка» с формулами (наш) ─────────────────────────
RAZB_MODE = None        # None — как раньше (дописываем чужую «Разбивку», если есть); True — человек поставил «сделать разбивку»; False — не ставил


def razbivka_step(wb, base_path, items, skipped):
    """Что делать с листом «Разбивка» в этом черновике — зависит от галочки «сделать разбивку»."""
    name = next((n for n in wb.sheetnames if "разбив" in n.lower()), None)
    auto = bool(name) and "считается сама" in str(wb[name]["B1"].value or "").lower()
    new_file = Path(base_path).name.startswith("kudir_template")
    if name and "пустой шаблон" in str(wb[name]["A2"].value or "").lower():     # пустой лист из шаблона: подсказка + 2 строки-образца
        if not new_file or RAZB_MODE is None:
            return []
        del wb[name]
        if RAZB_MODE is True:
            add_auto_razbivka(wb)
            return ["Добавлен лист «Разбивка»: расходы и доходы по категориям, считается сама из строк КУДиР."]
        return []
    if RAZB_MODE is False:
        if auto and new_file:
            del wb[name]                      # в шаблоне лист есть как образец; человек его не просил
        return []
    if RAZB_MODE is True and not name:
        add_auto_razbivka(wb)
        return ["Добавлен лист «Разбивка»: расходы и доходы по категориям, считается сама из строк КУДиР."]
    return update_razbivka(wb, base_path, items, skipped)


_RZ_EXP = [   # порядок важен: как в razb_cat — первая подошедшая категория забирает строку
    ("ндфл", "Подоходный налог (НДФЛ)", "НДФЛ за работников", [("ндфл",)]),
    ("зарплата", "Зарплата", "оплата труда", [("оплату труда", "зар.плата")]),
    ("осфр", "Страховые взносы: ОСФР", "от несчастных случаев и профзаболеваний", [("на осс от нс",)]),
    ("фнс", "Страховые взносы: ФНС", "за работников", [("распределяемые по видам",)]),
    ("ип_взносы", "Взносы за ИП", "фиксированные взносы", [("совокупном фиксированном",)]),
    ("бух", "Бухгалтерское обслуживание", "", [("бух",)]),
    ("проценты", "Проценты по кредиту", "", [("процент",)]),
    ("комиссии", "Банковское обслуживание, комиссии", "", [("банковское обслуживание",)]),
    ("лизинг", "Лизинг", "", [("лизинг",)]),
    ("ос", "Основные средства (техника, оборудование)", "", [("основных средств",)]),
    ("ремонт", "Ремонт", "", [("ремонт",)]),
    ("апробация", "Апробация семян", "", [("апробац", "отбор проб")]),
    ("масло", "ГСМ: масло, смазки, антифриз", "", [("гсм", "дизельн"), ("масл", "смазк", "тосол", "антифриз", "*")]),
    ("дт", "ГСМ: дизельное топливо", "", [("гсм", "дизельн")]),
    ("запчасти", "Запчасти", "", [("запчаст",)]),
    ("семена", "Семена", "", [("семен",)]),
    ("удобрения", "Удобрения", "", [("удобрен",)]),
    ("пав", "ПАВ", "", [("оплата за пав", "оплата пав")]),
    ("сзр", "СЗР (средства защиты растений)", "", [("сзр",)]),
    ("электро", "Электроэнергия", "", [("электроэнерг",)]),
    ("строй", "Стройматериалы", "", [("стройматериал",)]),
    ("корма", "Корма", "", [("корм",)]),
    ("вет_услуги", "Ветеринарные услуги", "", [("вет.услуг",)]),
    ("вет_препараты", "Ветеринарные препараты", "", [("вет.препарат",)]),
    ("крс", "Покупка скота (КРС)", "", [("крс",)]),
    ("транспорт", "Транспортные услуги", "", [("транспортных услуг",)]),
    ("сторонние", "Услуги сторонних организаций", "лаборатории, регистрация и т.п.", [("услуг сторонних организаций",)]),
    ("связь", "Услуги связи", "", [("услуг связи",)]),
    ("аренда_земли", "Аренда земли", "", [("аренд",), ("земл",)]),
    ("аренда_имущества", "Аренда имущества и транспорта", "", [("аренд",), ("!земл",)]),
    ("прочие_тмц", "Прочие ТМЦ", "", [("материальный расход: прочее",)]),
]
_RZ_CROPS = [("картофель", "картофель"), ("пшениц", "пшеница"), ("ячмень", "ячмень"), ("рапс", "рапс"), ("лен", "лён"), ("подсолнечник", "подсолнечник"),
             ("овес", "овёс"), ("горох", "горох"), ("гречиха", "гречиха"), ("молоко", "молоко")]


def add_auto_razbivka(wb):
    """Добавляет лист «Разбивка»: суммы по категориям считаются формулами из листов полугодий (по колонкам «Содержание операции» и «Расшифровка»).
    Правила категорий — те же, что в razb_cat. Колонки находятся по заголовкам, поэтому работает с любым КУДиР ЕСХН."""
    from openpyxl.utils import get_column_letter as CL
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    halves = _half_sheets(wb)
    if set(halves) != {1, 2}:
        raise ValueError("нет листов «1 полугодие» и «2 полугодие»")
    info = {}
    for h, w in halves.items():
        L = template_layout(w)
        if not all(L.get(k) for k in ("E", "H", "K", "D")) or not (L.get("M") or L.get("N")):
            raise ValueError("в КУДиР не нашлись нужные колонки")
        info[h] = (w.title, L)
    if "Разбивка" in wb.sheetnames:
        del wb["Разбивка"]
    ws = wb.create_sheet("Разбивка", max(wb.sheetnames.index(t) for t, _ in info.values()) + 1)
    LAST = 2000

    def col(h, key):
        t, L = info[h]
        c = CL(L[key] if key in L and L[key] else L["N"])
        return f"'{t}'!${c}${L['_head'] + 2}:${c}${LAST}"

    def has(h, words, both=False):
        e = col(h, "E") if not both else f'{col(h, "E")}&" "&{col(h, "H")}'
        return "((" + "+".join(f'ISNUMBER(SEARCH("{w}",{e}))' for w in words) + ")>0)"

    def term(h, group):
        if group and group[-1] == "*":                     # поиск ещё и в «Расшифровке»
            return has(h, group[:-1], both=True)
        if len(group) == 1 and group[0].startswith("!"):
            return "(1-" + has(h, [group[0][1:]]) + ")"
        return has(h, list(group))

    def rule(h, rules):
        parts = [term(h, g) for g in rules]
        return "*".join(parts)

    def is_income(h):
        return f'ISNUMBER(SEARCH("доход",LEFT({col(h, "E")},20)))'

    def is_loan(h):
        return f'(LEFT({col(h, "E")},4)="Займ")'

    def exp_formula(h, idx):
        mine = rule(h, _RZ_EXP[idx][3])
        earlier = "".join(f"*(1-({rule(h, _RZ_EXP[j][3])}))" for j in range(idx))
        amount = col(h, "M") if info[h][1].get("M") else col(h, "N")
        return f"=SUMPRODUCT((1-{is_income(h)})*(1-{is_loan(h)})*{mine}{earlier}*{amount})"

    def inc_formula(h, kind, crop=None):
        E = col(h, "E")
        nal = has(h, ["наличн"]); usl = has(h, ["с/х услуг"]); prod = has(h, ["с/х продукц"]); sub = has(h, ["субсиди", "грант"]); pr = has(h, ["прочее"])
        base = f"{is_income(h)}"
        if kind == "внесено":
            cond = f"{base}*{nal}"
        elif kind == "услуги":
            cond = f"{base}*(1-{nal})*{usl}"
        elif kind == "продукция":
            cond = f"{base}*(1-{nal})*(1-{usl})*{prod}" + (f"*{has(h, [crop])}" if crop else "")
        elif kind == "субсидия":
            cond = f"{base}*(1-{nal})*(1-{usl})*(1-{prod})*{sub}"
        else:
            cond = f"{base}*(1-{nal})*(1-{usl})*(1-{prod})*(1-{sub})*{pr}"
        amt = col(h, "K") + ("+" + col(h, "L") if kind == "субсидия" and info[h][1].get("L") else "")
        return f"=SUMPRODUCT({cond}*({amt}))"

    T = Font(name="Times New Roman", size=10); B = Font(name="Times New Roman", size=10, bold=True)
    G = Font(name="Times New Roman", size=9, italic=True, color="808080")
    head = PatternFill("solid", fgColor="DDEBF7"); tot = PatternFill("solid", fgColor="F2F2F2"); warn = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(style="thin", color="999999"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    NUM = '#,##0.00;[Red]\\-#,##0.00;"-"'
    ws["B1"] = "Разбивка расходов и доходов по категориям — считается сама из листов «1 полугодие» и «2 полугодие»"
    ws["B1"].font = Font(name="Times New Roman", size=12, bold=True)
    for c, v in zip("BCDEFGIJKLM", ("РАСХОДЫ", "что входит", "I полугодие", "II полугодие", "ИТОГО", "%", "ДОХОДЫ", "I полугодие", "II полугодие", "ИТОГО", "%")):
        ws[c + "2"] = v; ws[c + "2"].font = B; ws[c + "2"].fill = head; ws[c + "2"].border = box
        ws[c + "2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = 3; first = r
    for i, (key, name, note, _) in enumerate(_RZ_EXP):
        ws.cell(r, 2, name); ws.cell(r, 3, note)
        ws.cell(r, 4, exp_formula(1, i)); ws.cell(r, 5, exp_formula(2, i)); ws.cell(r, 6, f"=D{r}+E{r}")
        r += 1
    last = r - 1
    r_sum = r; ws.cell(r, 2, "ИТОГО по категориям")
    for c in (4, 5):
        ws.cell(r, c, f"=SUM({CL(c)}{first}:{CL(c)}{last})")
    ws.cell(r, 6, f"=D{r}+E{r}"); r += 1
    r_rest = r; ws.cell(r, 2, "Не отнесено к категориям"); ws.cell(r, 3, "строки, которых нет в списке — проверь их в КУДиР"); r += 1
    r_all = r; ws.cell(r, 2, "РАСХОДЫ ПО КУДиР (все строки)")
    for c, h in ((4, 1), (5, 2)):
        amount = col(h, "M") if info[h][1].get("M") else col(h, "N")
        ws.cell(r, c, f'=SUMIFS({amount},{col(h, "D")},">0",{col(h, "E")},"<>Займ*")')
    ws.cell(r, 6, f"=D{r}+E{r}")
    for c in (4, 5, 6):
        ws.cell(r_rest, c, f"={CL(c)}{r_all}-{CL(c)}{r_sum}")
    for rr in range(first, r_all + 1):
        ws.cell(rr, 7, f"=IF($F${r_all}=0,0,F{rr}/$F${r_all})")
        for cc in range(2, 8):
            c = ws.cell(rr, cc); c.border = box
            c.font = B if rr in (r_sum, r_all) else (G if cc == 3 else T)
            if cc in (4, 5, 6): c.number_format = NUM
            if cc == 7: c.number_format = "0.0%"
            if rr in (r_sum, r_all): c.fill = tot
            if rr == r_rest: c.fill = warn
    # доходы
    ri = 3; inc_first = ri
    ws.cell(ri, 9, "Продукция (всего)")
    for c, h in ((10, 1), (11, 2)):
        ws.cell(ri, c, inc_formula(h, "продукция"))
    ws.cell(ri, 12, f"=J{ri}+K{ri}"); r_prod = ri; ri += 1
    c0 = ri
    for pat, nm in _RZ_CROPS:
        ws.cell(ri, 9, "   " + nm)
        for c, h in ((10, 1), (11, 2)):
            ws.cell(ri, c, inc_formula(h, "продукция", pat))
        ws.cell(ri, 12, f"=J{ri}+K{ri}"); ri += 1
    ws.cell(ri, 9, "   прочая продукция")
    for c in (10, 11):
        ws.cell(ri, c, f"={CL(c)}{r_prod}-SUM({CL(c)}{c0}:{CL(c)}{ri - 1})")
    ws.cell(ri, 12, f"=J{ri}+K{ri}"); ri += 1
    o0 = ri
    for kind, nm in (("внесено", "Наличная выручка (внесено на р/с)"), ("услуги", "Услуги"), ("прочие", "Прочие доходы"), ("субсидия", "Субсидии, гранты")):
        ws.cell(ri, 9, nm)
        for c, h in ((10, 1), (11, 2)):
            ws.cell(ri, c, inc_formula(h, kind))
        ws.cell(ri, 12, f"=J{ri}+K{ri}"); ri += 1
    o1 = ri - 1
    r_irest = ri; ws.cell(ri, 9, "Не отнесено к категориям"); ri += 1
    r_iall = ri; ws.cell(ri, 9, "ДОХОДЫ ПО КУДиР (с субсидиями)")
    for c, h in ((10, 1), (11, 2)):
        L_ = info[h][1]
        ws.cell(ri, c, f'=SUMIFS({col(h, "K")},{col(h, "D")},">0",{col(h, "E")},"<>Займ*")' + (f'+SUMIFS({col(h, "L")},{col(h, "D")},">0",{col(h, "E")},"<>Займ*")' if L_.get("L") else ""))
    ws.cell(ri, 12, f"=J{ri}+K{ri}")
    for c in (10, 11):
        ws.cell(r_irest, c, f"={CL(c)}{r_iall}-{CL(c)}{r_prod}-SUM({CL(c)}{o0}:{CL(c)}{o1})")
    ws.cell(r_irest, 12, f"=J{r_irest}+K{r_irest}")
    for rr in range(inc_first, r_iall + 1):
        ws.cell(rr, 13, f"=IF($L${r_iall}=0,0,L{rr}/$L${r_iall})")
        for cc in range(9, 14):
            c = ws.cell(rr, cc); c.border = box
            c.font = B if rr in (r_prod, r_iall) else T
            if cc in (10, 11, 12): c.number_format = NUM
            if cc == 13: c.number_format = "0.0%"
            if rr in (r_prod, r_iall): c.fill = tot
            if rr == r_irest: c.fill = warn
    n = r_all + 2
    ws.cell(n, 2, "Как это работает: Книговод смотрит на колонки «Содержание операции» и «Расшифровка» каждой строки КУДиР и раскладывает суммы по категориям. "
                  "Строки, которые не подошли ни к одной категории (например, внесённые вручную с непривычной формулировкой), попадают в «Не отнесено» — их стоит проверить.").font = G
    ws.cell(n, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=n, end_row=n + 2, start_column=2, end_column=7)
    for c, w in zip("ABCDEFGHIJKLM", (2, 40, 34, 15, 15, 15, 8, 3, 36, 15, 15, 15, 8)):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A3"
    return ws



def update_razbivka(wb, base_path, items, skipped):
    """Дописывает новые строки в лист «Разбивка». Возвращает список сообщений (что внесено, что не получилось)."""
    name = next((n for n in wb.sheetnames if "разбив" in n.lower()), None)
    if not name:
        return []
    ws = wb[name]
    if "пустой шаблон" in str(ws["A2"].value or "").lower():
        return []
    if "считается сама" in str(ws["B1"].value or "").lower():          # наш лист с формулами: сам пересчитывается из КУДиР, руками не правим
        return []
    if str(ws["B2"].value or "").strip().upper() != "РАСХОДЫ" or "полугод" not in str(ws["D2"].value or "").lower():
        return ["Лист «Разбивка» устроен иначе, чем в КУДиР ЕСХН (например, у УСН) — его не трогаю."]
    notes = []
    try:
        old = razb_rows_of(base_path)
    except Exception as e:  # noqa: BLE001
        return [f"Лист «Разбивка» не обновлён: не смогла прочитать суммы КУДиР ({e})"]
    yellow = PatternFill("solid", fgColor=YELLOW)

    # ---------- где что лежит ----------
    exp_rows = defaultdict(list)
    for r in range(3, min(ws.max_row, 46) + 1):
        k = _razb_key(ws.cell(r, 2).value, ws.cell(r, 3).value)
        if k:
            exp_rows[k].append(r)
    inc, grp = [], ""                                    # (строка, группа, подпись)
    for r in range(3, min(ws.max_row, 40) + 1):
        t = ws.cell(r, 9).value
        tt = " ".join(str(t).split()) if isinstance(t, str) and t.strip() else ""
        if re.match(r"\d\)|\d\.\d\)", tt) or tt in ("ИТОГО", "Доходы"):
            grp = tt
            continue
        if grp:
            inc.append((r, grp, tt))

    def inc_target(cat):
        """Строка листа для дохода: по подписи (совпадение корней слов); если такой строки нет — первая пустая в нужной группе."""
        kind, label = cat[1], cat[2] if len(cat) > 2 else ""
        if kind == "внесено":
            cand = [x for x in inc if "внесено" in x[1].lower()]
        elif kind == "прочие":
            cand = [x for x in inc if x[1].startswith("3)")]
        elif kind == "услуги":
            cand = [x for x in inc if "услуг" in x[1].lower() or x[1].startswith("1")]
        elif kind == "продукция":
            cand = [x for x in inc if x[1].startswith("1)")] or [x for x in inc if x[1].startswith("1")]
        elif kind == "субсидия":
            cand = [x for x in inc if x[1].startswith("5)" if "грант" in label else "4)")]
        else:
            return None
        if kind == "внесено":
            named = [x for x in cand if x[2]]
            return (named[0] if named else (cand[0] if cand else None)), None
        cand = [x for x in cand if not str(ws.cell(x[0], 10).value or "").startswith("=")]      # строки-итоги (с формулой) не трогаем
        st = _stems(label)
        best = max(((len(st & _stems(x[2])), x) for x in cand if x[2]), key=lambda t: t[0], default=(0, None))
        if best[0] > 0:
            return best[1], None
        blank = next((x for x in cand if not x[2]), None)
        return (blank, label or "субсидия") if blank else (None, None)

    # ---------- что добавили новыми строками ----------
    add = defaultdict(lambda: Decimal(0))
    for op, row, flags in items:
        cat = _razb_cat_col(row.get("E"), row.get("H"), row.get("K") not in (None, "", 0))
        half = 1 if int(op["date"][3:5]) <= 6 else 2
        v = row.get("K") if row.get("K") not in (None, "") else row.get("N")
        v = Decimal(str(v)) if isinstance(v, (int, float)) else (_formula_value(v) if isinstance(v, str) else None)
        if v is None:
            v = op.get("_tot") or Decimal(0)
        yr = row["J"].year if cat[1] == "ип_взносы" and isinstance(row.get("J"), datetime.datetime) else None
        if cat[1] == "?" and "возврат" in (str(row.get("E")) + " " + str(op.get("purpose"))).lower():
            fake = dict(cat=cat, no="", text=str(row.get("E")) + " " + str(op.get("purpose")), year=int(op["date"][6:]), income=row.get("K") not in (None, "", 0))
            _resolve_refunds(old + [fake])
            cat = fake["cat"]
        if cat[1] == "?":
            notes.append(f"в «Разбивку» не вошла строка от {op['date']} «{str(row.get('E'))[:60]}» на {v:,.2f} — категория неизвестна, внеси вручную")
            continue
        add[(cat, half, yr)] += v
    if add:
        old_sum = defaultdict(lambda: Decimal(0))
        for o in old:
            old_sum[(o["cat"], o["half"])] += o["amt"]

        def put(cell, delta, full_old, what):
            ex = cell.value
            if isinstance(ex, str) and ex.startswith("="):
                notes.append(f"«Разбивка», {what}: в ячейке {cell.coordinate} формула — не трогаю, добавь вручную {delta:,.2f}")
                return
            if ex in (None, "", 0):
                new = full_old + delta
                txt = f"Заполнено программой по КУДиР: сумма всех строк категории за полугодие (ячейка была пустая)."
            else:
                new = Decimal(str(ex)) + delta
                txt = f"Было {Decimal(str(ex)):,.2f}, программа добавила {delta:,.2f} (новые строки КУДиР)."
                if abs(Decimal(str(ex)) - full_old) > 1:
                    txt += f" До добавления по КУДиР в этой категории было {full_old:,.2f}: у бухгалтера другое число — проверь."
            if new == 0:
                return
            cell.value = float(new)
            cell.fill = yellow
            cm = openpyxl.comments.Comment(txt, "Выписки → КУДиР")
            cm.width, cm.height = 300, 100
            cell.comment = cm
            if delta != 0:
                notes.append(f"«Разбивка», {what}: {cell.coordinate} = {new:,.2f} ({'+' if delta >= 0 else ''}{delta:,.2f})")
            else:
                filled_whole.append(cell.coordinate)

        # --- если за это полугодие в сводке ещё пусто — заполняем всю колонку целиком, а не только затронутые категории ---
        def col_empty(rows, col):
            return not any(isinstance(ws.cell(r, col).value, (int, float)) and ws.cell(r, col).value for r in rows)
        exp_all = [r for rs in exp_rows.values() for r in rs]
        inc_all = [x[0] for x in inc]
        for h in sorted({k[1] for k in add}):
            fill_exp, fill_inc = col_empty(exp_all, 4 if h == 1 else 5), col_empty(inc_all, 10 if h == 1 else 11)
            for (cat, half), tot_old in list(old_sum.items()):
                if half != h or cat[1] == "?" or tot_old == 0:
                    continue
                if (cat[0] == "exp" and fill_exp) or (cat[0] == "inc" and fill_inc):
                    add[(cat, half, None)] += Decimal(0)
            if fill_exp or fill_inc:
                notes.append(f"«Разбивка»: за {h} полугодие там было пусто — заполнила по всем строкам КУДиР за это полугодие")
                odd = [o for o in old if o["half"] == h and o["cat"][1] == "?" and ((o["cat"][0] == "exp" and fill_exp) or (o["cat"][0] == "inc" and fill_inc))]
                if odd:
                    notes.append(f"«Разбивка»: за {h} полугодие {len(odd)} строк(и) КУДиР на {sum((o['amt'] for o in odd), Decimal(0)):,.2f} ₽ не отнесла ни к одной категории "
                                 "(возвраты, необычные назначения) — в сводку они не вошли, проверь")
        unplaced = defaultdict(lambda: Decimal(0))
        filled_whole = []
        done_inc = defaultdict(lambda: Decimal(0))        # (строка, полугодие) -> прибавка
        inc_meta = {}
        for (cat, half, yr), delta in sorted(add.items(), key=lambda x: str(x[0])):
            if cat[0] == "exp":
                rows = exp_rows.get(cat[1])
                if not rows and cat[1] == "ос":
                    if delta:
                        notes.append(f"«Разбивка»: покупка техники/оборудования на {delta:,.2f} ({half} полугодие) — блок «ТЕХНИКА и ОБОРУДОВАНИЕ» заполняется вручную (нужен НДС и УПД)")
                    continue
                if not rows:
                    unplaced[(cat[1], half)] += delta + old_sum[(cat, half)] if delta == 0 else delta
                    continue
                r = rows[0]
                if cat[1] == "ип_взносы" and len(rows) > 1 and yr:
                    r = next((x for x in rows if str(yr) in str(ws.cell(x, 3).value)), rows[0])
                put(ws.cell(r, 4 if half == 1 else 5), delta, old_sum[(cat, half)], str(ws.cell(r, 3).value or ws.cell(r, 2).value).strip())
            else:
                tgt, newlabel = inc_target(cat) if cat[1] != "?" else (None, None)
                if not tgt:
                    unplaced[("доход: " + cat[1] + " " + (cat[2] if len(cat) > 2 else ""), half)] += delta + old_sum[(cat, half)] if delta == 0 else delta
                    continue
                done_inc[(tgt[0], half)] += delta
                inc_meta[tgt[0]] = (cat, newlabel)
        if filled_whole:
            notes.append(f"«Разбивка»: заполнено целиком по КУДиР ячеек: {len(filled_whole)} ({', '.join(sorted(filled_whole))})")
        for (what, half), v in sorted(unplaced.items()):
            if v:
                notes.append(f"«Разбивка»: нет подходящей строки для «{what.strip()}» ({half} полугодие) на {v:,.2f} — внеси вручную")
        for (r, half), delta in done_inc.items():
            cat, newlabel = inc_meta[r]
            if newlabel:
                ws.cell(r, 9).value = newlabel
                ws.cell(r, 9).fill = yellow
            full_old = sum((o["amt"] for o in old if o["half"] == half and o["cat"][0] == "inc" and o["cat"][1] == cat[1]
                            and (cat[1] == "внесено" or (inc_target(o["cat"])[0] or (None,))[0] == r)), Decimal(0))
            put(ws.cell(r, 10 if half == 1 else 11), delta, full_old, "доход «" + str(ws.cell(r, 9).value) + "»")

    # ---------- таблица платежей в ЕНС (внизу листа) ----------
    notes += razb_enp(ws, skipped)
    return notes


def razb_enp(ws, skipped):
    """Новые пополнения ЕНС из выписок — в таблицу «ЕНП»: банк, «Платежное поручение», №, дата, сумма."""
    head = next((r for r in range(30, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip() == "ЕНП" and str(ws.cell(r, 1).value or "").strip() == "Банк"), None)
    if not head:
        return []
    end = next((r for r in range(head + 1, ws.max_row + 1) if str(ws.cell(r, 2).value or "").strip().upper() == "ПРОЧЕЕ"), head + 14)
    have, free = set(), []
    for r in range(head + 1, end - 1):
        d, e = ws.cell(r, 4).value, ws.cell(r, 5).value
        if isinstance(d, datetime.datetime) and isinstance(e, (int, float)):
            have.add((str(ws.cell(r, 3).value).strip(), d.strftime("%d.%m.%Y")))
        elif e in (None, "") and d in (None, ""):
            free.append(r)
    new = sorted(((op, why) for op, why in skipped if why == ENS_REASON and op.get("bank") and op.get("debit")),
                 key=lambda x: (x[0]["date"][6:], x[0]["date"][3:5], x[0]["date"][:2]))
    notes, yellow = [], PatternFill("solid", fgColor=YELLOW)
    for op, _ in new:
        key = (str(op["docno"]).strip(), op["date"])
        if key in have:
            continue
        if not free:
            notes.append(f"«Разбивка», таблица ЕНП: не хватило строк — внеси вручную платёж № {op['docno']} от {op['date']} на {op['debit']:,.2f}")
            continue
        r = free.pop(0)
        have.add(key)
        ws.cell(r, 1).value = BANK_CODE.get(op["bank"], "")
        ws.cell(r, 2).value = "Платежное поручение"
        ws.cell(r, 3).value = int(op["docno"]) if str(op["docno"]).isdigit() else op["docno"]
        ws.cell(r, 4).value = datetime.datetime.strptime(op["date"], "%d.%m.%Y")
        ws.cell(r, 4).number_format = ws.cell(head + 1, 4).number_format
        ws.cell(r, 5).value = float(op["debit"])
        for c in range(1, 6):
            ws.cell(r, c).fill = yellow
        notes.append(f"«Разбивка», таблица ЕНП: добавлен платёж № {op['docno']} от {op['date']} на {op['debit']:,.2f}")
    return notes


# ───────────────────────── 6. Запуск ─────────────────────────
DATA_BUNDLED = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))

# ───────────────────────── Шаблон из КУДиР человека ─────────────────────────
LAYOUT_NEED = ("num", "B", "E", "F", "H", "K", "N")       # без этих колонок строки в КУДиР вносить некуда


def layout_report(path):
    """Как устроены листы полугодий в этом КУДиР: {'ok': bool, 'problem': текст, 'sig': {лист: {колонка: номер}}}."""
    try:
        wb = openpyxl.load_workbook(path)
    except Exception as e:  # noqa: BLE001
        return dict(ok=False, problem=f"файл не открылся ({type(e).__name__})", sig={})
    halves = _half_sheets(wb)
    if len(halves) < 2:
        return dict(ok=False, problem="нет листов «1 полугодие» и «2 полугодие» (форма КУДиР для ЕСХН)", sig={})
    sig = {}
    for h, ws in halves.items():
        try:
            head_row, cols = kudir_columns(ws)
            if not head_row:
                return dict(ok=False, problem=f"на листе «{ws.title}» не нашла шапку таблицы", sig={})
            L = template_layout(ws)
        except Exception:  # noqa: BLE001
            return dict(ok=False, problem=f"лист «{ws.title}» устроен непривычно: колонки не разобрала", sig={})
        miss = [k for k in LAYOUT_NEED if not L.get(k)]
        if miss:
            return dict(ok=False, problem=f"на листе «{ws.title}» нет колонок: {', '.join(miss)}", sig={})
        sig[h] = {k: v for k, v in L.items() if k != "_head" and v}
        sig[h]["_head"] = L["_head"]
    return dict(ok=True, problem="", sig=sig)


def compare_with_standard(paths):
    """Сверка КУДиР человека с нашим шаблоном. Для каждого: same — устроен так же, differs — иначе, но работать можно, bad — не наша форма."""
    std = layout_report(str(DATA_BUNDLED / "kudir_template.xlsx"))
    out = []
    for p in paths:
        r = layout_report(p)
        if not r["ok"]:
            out.append(dict(file=Path(p).name, status="bad", problem=r["problem"]))
        elif r["sig"] == std["sig"]:
            out.append(dict(file=Path(p).name, status="same", problem=""))
        else:
            out.append(dict(file=Path(p).name, status="differs", problem="", sigkey=json.dumps(r["sig"], sort_keys=True)))
    return out


def _copy_sheet(src, dst):
    """Копирует лист между книгами: значения, оформление, ширины, высоты, объединённые ячейки."""
    for row in src.iter_rows():
        for c in row:
            d = dst.cell(c.row, c.column)
            d.value = c.value
            if c.has_style:
                d.font, d.fill, d.border = copy(c.font), copy(c.fill), copy(c.border)
                d.alignment, d.number_format, d.protection = copy(c.alignment), c.number_format, copy(c.protection)
    for k, dim in src.column_dimensions.items():
        dst.column_dimensions[k].width = dim.width
        dst.column_dimensions[k].hidden = dim.hidden
    for k, dim in src.row_dimensions.items():
        dst.row_dimensions[k].height = dim.height
    for m in src.merged_cells.ranges:
        dst.merge_cells(str(m))
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines


def make_template(src_path, dst_path, keep_rows=10):
    """Делает шаблон из КУДиР человека: его листы полугодий (пустые, 10 заготовок строк) + наш стандартный титульный лист.
    Возвращает текст ошибки или None. Личные данные не переносятся: титульный лист берётся наш чистый, строки операций очищаются."""
    rep = layout_report(src_path)
    if not rep["ok"]:
        return "Этот КУДиР не подходит: " + rep["problem"]
    wb = openpyxl.load_workbook(src_path)
    halves = _half_sheets(wb)
    keep = {ws.title for ws in halves.values()}
    for ws in list(wb.worksheets):                        # лишние листы (титульный, разделы, разбивка, документы) убираем
        if ws.title not in keep:
            wb.remove(ws)
    for ws in halves.values():                            # формулы остальных листов не должны ссылаться на убранные
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and "!" in c.value:
                    names = re.findall(r"(?:'([^']+)'|([A-Za-z0-9_]+))!", c.value)
                    if any((a or b) not in keep for a, b in names):
                        c.value = None                    # ссылка на убранный лист: чистим, пересчитывать нечего
    for ws in halves.values():
        head_row = template_layout(ws)["_head"]
        first = head_row + 2
        tot = _total_row(ws, first)
        if not tot:
            return f"На листе «{ws.title}» не нашла строку «Итого за …» — не понимаю, где кончаются операции."
        for r in range(first, tot):
            for c in ws[r]:
                if isinstance(c, openpyxl.cell.cell.MergedCell):
                    continue
                v = c.value
                c.comment = None
                if v is None:
                    continue
                if isinstance(v, str) and v.startswith("=") and "!" not in v and "ROW(" in v.upper():
                    continue                              # нумерация строк
                if isinstance(v, str) and v.startswith("=") and "!" not in v and "SUM(" in v.upper() and ":" in v:
                    continue                              # итог по строке, например =SUM(N5:O5)
                c.value = None
        n = tot - first
        if n > keep_rows:
            _move_tail(wb, ws, tot, -(n - keep_rows))
    std = openpyxl.load_workbook(str(DATA_BUNDLED / "kudir_template.xlsx"))
    t = wb.create_sheet(std.worksheets[0].title, 0)
    _copy_sheet(std.worksheets[0], t)
    for nm in list(wb.defined_names):                     # имена диапазонов могут ссылаться на убранные листы
        del wb.defined_names[nm]
    for w in wb.worksheets:
        w.print_area = None
        w.print_title_rows = None
    wb.properties.creator = wb.properties.lastModifiedBy = wb.properties.title = wb.properties.description = wb.properties.subject = None
    wb.properties.keywords = wb.properties.category = None
    wb.save(dst_path)
    return None


def template_selftest(path):
    """Проверка готового шаблона: вносим в него тестовую строку и читаем её обратно. Возвращает (ошибка или None, предпросмотр)."""
    import tempfile
    op = dict(date="15.03.2026", debit="1234.56", credit=None, docno="999001", doc_type="Платежное поручение", cp_inn="7707083893",
              cp_name="ТЕСТОВЫЙ БАНК", purpose="Комиссия за обслуживание счёта", bank="sber")
    op["debit"] = Decimal(op["debit"])
    try:
        row, flags = classify(op, NamedRef({}), "sber")
        tmp = Path(tempfile.mkdtemp(prefix="tpl_")) / "t.xlsx"
        write_draft([(op, row, flags)], [], str(tmp), {}, {}, base=str(path), summaries=[])
        k = kudir_rows(str(tmp))
        got = k.get(("999001", Decimal("1234.56")))
        if not got:
            return "Тестовая строка не нашлась в шаблоне после записи: колонки определены неверно.", None
        wb = openpyxl.load_workbook(str(tmp))
        ws = _half_sheets(wb)[1]
        L = template_layout(ws)
        r = next((r for r in range(L["_head"] + 2, ws.max_row + 1) if str(ws.cell(r, L["C"]).value) == "999001"), None)
        if r is None:
            return "Тестовая строка записалась не туда, где ждёт шапка.", None
        if ws.cell(r, L["N"]).value in (None, ""):
            return "Сумма попала не в ту колонку.", None
        tot = _total_row(ws, r)
        f = str(ws.cell(tot, L["N"]).value or "") if tot else ""
        m = re.search(r"SUM\(\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)\)", f.upper())
        if not m or not (int(m.group(1)) <= r <= int(m.group(2))):
            return "Итог в шаблоне не охватывает новую строку.", None
        heads = []
        for rr in range(1, L["_head"] + 2):
            heads.append([str(ws.cell(rr, cc).value or "").replace("\n", " ").strip() for cc in range(1, ws.max_column + 1)])
        used = [i for i in range(ws.max_column) if any(h[i] for h in heads) or str(ws.cell(r, i + 1).value or "").strip()]
        prev = dict(head=[[h[i] for i in used] for h in heads[-2:]],
                    row=[(lambda v: "1" if isinstance(v, str) and v.upper().startswith("=ROW(") else (lambda v: v.strftime("%d.%m.%Y") if isinstance(v, datetime.datetime) else str(v if v is not None else "").replace("\n", " "))(v))(ws.cell(r, i + 1).value) for i in used])
        return None, prev
    except SystemExit as e:
        return f"Не получилось внести тестовую строку: {e}", None
    except Exception as e:  # noqa: BLE001
        return f"Не получилось внести тестовую строку ({type(e).__name__}: {e}).", None


def make_example(dst):
    """Пример КУДиР для знакомства: наш шаблон + две выдуманные операции (доход и расход) + лист «Разбивка». Возвращает текст ошибки или None."""
    global RAZB_MODE
    old_mode = RAZB_MODE
    try:
        ops = [dict(date="12.03.2026", debit=None, credit=Decimal("250000.00"), docno="101", doc_type="Платежное поручение", cp_inn="7700000001",
                    cp_name="ООО ПРИМЕР-ПОКУПАТЕЛЬ", purpose="Оплата за пшеницу по договору 5 от 01.03.2026. НДС не облагается", bank="sber"),
               dict(date="14.03.2026", debit=Decimal("48600.00"), credit=None, docno="102", doc_type="Платежное поручение", cp_inn="7700000002",
                    cp_name="ООО ПРИМЕР-ЗАПЧАСТИ", purpose="Оплата за запчасти по счету 77 от 10.03.2026. НДС не облагается", bank="sber")]
        items = []
        for op in ops:
            row, flags = classify(op, NamedRef({}), "sber")
            if op["credit"]:
                row.update(E="Признан доход: оплата с/х продукции (пшеница)", F="ООО Пример-Покупатель", H="пшеница", K=op["credit"], N=None)
            else:
                row.update(E="Признан материальный расход: оплата за запчасти", F="ООО Пример-Запчасти", H="запчасти")
            items.append((op, row, []))
        RAZB_MODE = True
        ens_op = dict(date="20.03.2026", debit=Decimal("30000.00"), credit=None, docno="103", doc_type="Платежное поручение", cp_inn="7727406020",
                      cp_name="Казначейство России (ФНС России)", purpose="Единый налоговый платёж. Пополнение ЕНС (пример)", bank="sber")
        write_draft(items, [(ens_op, ENS_REASON)], str(dst), {}, {}, base=str(DATA_BUNDLED / "kudir_template.xlsx"), summaries=[])
        wb = openpyxl.load_workbook(str(dst))
        for n in ("Не вошло в черновик", "Замечания"):
            if n in wb.sheetnames:
                del wb[n]
        wb.save(str(dst))
        return None
    except Exception as e:  # noqa: BLE001
        return f"{type(e).__name__}: {e}"
    finally:
        RAZB_MODE = old_mode


MEMORY_DIR = DATA_DIR / "_память"           # платежи из выписок, по которым делались черновики: нужны, чтобы научиться на исправленном черновике


def remember_draft(out, ops, own_inns):
    """Запоминает платежи, из которых сделан черновик (только на этом компьютере, в папке данных)."""
    try:
        import pickle
        MEMORY_DIR.mkdir(exist_ok=True)
        with (MEMORY_DIR / (Path(out).stem + ".ops")).open("wb") as f:
            pickle.dump(dict(ops=ops, own=set(own_inns), t=time.time()), f)
        old = sorted(MEMORY_DIR.glob("*.ops"), key=lambda p: p.stat().st_mtime)[:-60]       # храним последние 60
        for p in old:
            p.unlink()
    except Exception:  # noqa: BLE001
        pass


def learn_from_drafts(paths, farmer, names):
    """Человек исправил черновик и принёс его обратно: находим платежи, из которых он сделан (по номерам операций),
    и учимся на разнице «как написала программа» и «как исправил человек»."""
    import pickle
    mem = []
    for p in MEMORY_DIR.glob("*.ops") if MEMORY_DIR.exists() else []:
        try:
            with p.open("rb") as f:
                mem.append(pickle.load(f))
        except Exception:  # noqa: BLE001
            continue
    if not mem:
        print("⚠ Программа ещё не делала черновиков на этом компьютере (или память очищена), поэтому не знает, что было в выписке. "
              "Сначала сделайте черновик по выписке, исправьте его и принесите сюда.")
        return 1
    common, fref = load_ref(farmer)
    rules = load_rules(farmer)
    tot = 0
    for kp in paths:
        k = kudir_rows(kp)
        ops, own, seen = [], set(), set()
        for m in sorted(mem, key=lambda x: -x.get("t", 0)):
            for op in m["ops"]:
                key = (op["docno"], op["debit"] or op["credit"])
                if key in seen or key not in k:
                    continue
                seen.add(key)
                ops.append(op)
                own |= m["own"]
        print(f"Файл «{Path(kp).name}»: нашёл платежей из прежних выписок — {len(ops)}.")
        if not ops:
            print("  ⚠ Ни один платёж не совпал по номеру с тем, что делала программа. Это точно исправленный черновик, сделанный здесь?")
            continue
        rep = learn(ops, kp, common, fref, own, farmer)
        save_ref(common, fref, farmer)
        print_learn_report(rep, kp, farmer, common, verbose=True)
        changed = learn_rules(ops, kp, {**common, **fref}, own, farmer, rules) if farmer else []
        save_rules(farmer, rules)
        tot += len(changed)
        print(f"• Правки человека: запомнила новых или изменённых правил — {len(changed)} (всего у «{farmer}»: {len(rules)}).")
        for _, was, now in changed[:20]:
            print(f"    программа писала «{was}» → человек пишет «{now}»")
        if not changed:
            print("  Расхождений с тем, как пишет программа, не нашла — править было нечего.")
        try:
            learn_names(kp, names)
        except Exception:  # noqa: BLE001
            pass
    save_names(names)
    if tot:
        print("Теперь в следующих черновиках программа будет писать так же, как исправил человек.")
    return 0


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):       # старая консоль Windows (cp866/cp1251) не знает значков ✓ ⚠ — не падаем, а заменяем
        try:
            stream.reconfigure(errors="replace")
        except Exception:  # noqa: BLE001
            pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf", nargs="*", help="одна или несколько выписок (разных банков тоже можно)")
    ap.add_argument("--learn-names", nargs="+", metavar="КУДиР.xlsx", help="запомнить названия организаций из КУДиР (выписка не нужна)")
    ap.add_argument("--kudir", metavar="КУДиР.xlsx", help="КУДиР клиента: в него дописываются новые строки (всё прежнее остаётся); "
                    "заодно берутся прошлые записи, платежи, уже внесённые в него, пропускаются, база контрагентов пополняется")
    ap.add_argument("--learn", metavar="КУДиР.xlsx", help="пополнить справочник контрагентов из готового КУДиР")
    ap.add_argument("--check", metavar="КУДиР.xlsx", help="сверить результат с готовым КУДиР (для проверки точности)")
    ap.add_argument("--razbivka", action="store_true", help="сделать лист «Разбивка» (или обновить ту, что уже есть в КУДиР)")
    ap.add_argument("--no-razbivka", action="store_true", help="не делать и не обновлять «Разбивку»")
    ap.add_argument("--template", metavar="КУДиР.xlsx", help="в какой файл дописывать (по умолчанию — пустой kudir_template.xlsx)")
    ap.add_argument("--history", metavar="КУДиР.xlsx", help="КУДиР с прошлыми месяцами: нераспознанное заполняется по тому, как "
                    "контрагента записывали раньше (берутся только записи ДО даты выписки)")
    ap.add_argument("--existing", metavar="КУДиР.xlsx", help="платежи, которые уже есть в этом КУДиР (по № и сумме), в черновик не попадут")
    ap.add_argument("--spravka", nargs="+", metavar="справка.pdf", help="справка налоговой о принадлежности сумм ЕНП (КНД 1120502): строки «зачтено с ЕНС» "
                    "вносятся в КУДиР (нужен --kudir); выписка при этом не обязательна")
    ap.add_argument("--farmer", metavar="ИМЯ", help="имя клиента: для него ведутся отдельные поправки к общей базе контрагентов")
    ap.add_argument("--learn-draft", nargs="+", metavar="черновик.xlsx", help="учиться на черновике, который человек исправил: платежи берутся из памяти программы "
                    "(сохраняются при каждом черновике), правки сравниваются с тем, что написала программа")
    ap.add_argument("--only-learn", action="store_true", help="только пополнить базу контрагентов из КУДиР (нужен --learn), черновик не делать")
    ap.add_argument("-o", "--out", help="куда сохранить результат")
    a = ap.parse_args(argv)
    global RAZB_MODE
    RAZB_MODE = True if a.razbivka else (False if a.no_razbivka else None)
    if a.kudir:
        a.learn, a.history, a.existing, a.template = a.learn or a.kudir, a.history or a.kudir, a.existing or a.kudir, a.template or a.kudir

    names = load_names()
    if a.learn_names:
        for kp in a.learn_names:
            total, new = learn_names(kp, names)
            print(f"ОБУЧЕНИЕ по КУДиР «{Path(kp).stem}»")
            print(f"• Организаций в этом КУДиР: {total}. Новых для программы: {len(new)}.")
            for n in new:
                print(f"    + {n}")
            if not new:
                print("  Нового нет — всё из этого КУДиР уже запомнено.")
        save_names(names)
        print(f"• Всего названий в памяти программы: {len(names)}. Теперь, увидев в выписке такую организацию, "
              "программа узнает её по названию и запишет так же, как в КУДиР (даже если ИНН ей ещё не знаком).")
        if not a.pdf:
            return 0
    if a.learn_draft:
        return learn_from_drafts(a.learn_draft, a.farmer, names)
    if not a.pdf and not a.spravka:
        ap.error("укажи выписку или справку ЕНС (или --learn-names КУДиР.xlsx)")
    if a.spravka and not (a.kudir or a.existing):
        ap.error("для справки ЕНС нужен КУДиР клиента (--kudir): без него не понять, что уже внесено")
    stmts, all_ops, own_inns = [], [], set()
    for path in a.pdf:
        try:
            bank, ops, (tot_deb, tot_cred), own = parse_statement(path)
        except SystemExit as e:
            raise SystemExit(f"Файл «{Path(path).name}»: {e}")
        for o in ops:
            o["bank"] = bank
            o["src"] = Path(path).name
        stmts.append(dict(path=path, bank=bank, ops=ops, tot=(tot_deb, tot_cred)))
        all_ops += ops
        own_inns |= own
    # собственные ИНН ещё и по назначению платежа («между своими счетами»)
    own_inns |= {o["cp_inn"] for o in all_ops if has(o["purpose"].lower(), OWN_TRANSFER_WORDS)
                 and o["cp_inn"] and o["cp_inn"] not in BANK_INNS}
    own_inns.discard("")
    common, fref = load_ref(a.farmer)
    if a.learn and (all_ops or a.only_learn):
        report = learn(all_ops, a.learn, common, fref, own_inns, a.farmer)
        save_ref(common, fref, a.farmer)
        print_learn_report(report, a.learn, a.farmer, common, verbose=a.only_learn)
        rules = load_rules(a.farmer)
        changed = learn_rules(all_ops, a.learn, {**common, **fref}, own_inns, a.farmer, rules) if a.farmer else []
        save_rules(a.farmer, rules)
        if a.only_learn:
            if a.farmer:
                print(f"• Правки бухгалтера: запомнила новых или изменённых правил — {len(changed)} (всего у клиента «{a.farmer}»: {len(rules)}).")
                for _, was, now in changed[:15]:
                    print(f"    программа писала «{was}» → бухгалтер пишет «{now}»")
                if not changed:
                    print("  Расхождений с тем, как пишет программа, не нашла — править нечего.")
            return 0 if report["matched"] else 1
    ref = NamedRef({**common, **fref})
    FARMER_NAMES.clear()
    for kp in {x for x in (a.kudir, a.learn, a.history) if x}:
        FARMER_NAMES.extend(kudir_owner_names(kp))
    if a.farmer and len(a.farmer.split()) >= 2:
        FARMER_NAMES.append(a.farmer)
    for kp in {x for x in (a.learn, a.history) if x}:      # КУДиР, с которым работаем, тоже пополняет память названий
        try:
            learn_names(kp, names)
        except Exception:  # noqa: BLE001
            pass
    save_names(names)
    ref.names = names

    z = Decimal(0)
    all_ok = True
    for st in stmts:
        deb = sum((o["debit"] for o in st["ops"] if o["debit"]), z)
        cred = sum((o["credit"] for o in st["ops"] if o["credit"]), z)
        td, tc = st["tot"]
        if td is None:
            verdict = "⚠ итоги в подвале выписки не нашёл — проверь суммы вручную"
        elif (deb, cred) == (td, tc):
            verdict = "✓ итоги совпали с выпиской"
        else:
            verdict = f"⚠ ИТОГИ НЕ СОВПАЛИ с выпиской ({td:,.2f} / {tc:,.2f}) — часть операций могла не прочитаться!"
        all_ok &= verdict.startswith("✓")
        print(f"Банк: {BANK_NAME[st['bank']]}. Операций: {len(st['ops'])}. Списания {deb:,.2f}, поступления {cred:,.2f}. {verdict}")

    skipped = [(o, r) for o in all_ops if (r := skip_reason(o, own_inns))]
    partial = {}
    if a.existing:
        have = kudir_rows(a.existing)
        done = {id(o) for o, _ in skipped}
        for o in all_ops:
            if id(o) in done:
                continue
            amt = o["debit"] or o["credit"]
            if have.get((o["docno"], amt)):
                skipped.append((o, "уже есть в КУДиР (по № и сумме) — второй раз не вношу"))
                continue
            same_no = have.get(("№", str(o["docno"]).strip())) if o["docno"] not in (None, "") else None
            if same_no:       # ОБЯЗАТЕЛЬНОЕ ПРАВИЛО: операция с этим номером уже есть в КУДиР — второй раз не вносим
                code = BANK_CODE[o["bank"]]
                hit = [r for r in same_no if r["date"] == o["date"] or (o["debit"] and r["bank"] == code)]
                if hit:
                    skipped.append((o, f"уже есть в КУДиР операция с № {o['docno']} (от {hit[0]['date']}, {hit[0]['amt']:,.2f}) — второй раз не вношу"))
                    continue
            parts = have.get((o["docno"], o["date"]))
            if parts:
                tot = sum((r["amt"] for r in parts), Decimal(0))
                if tot == amt:
                    skipped.append((o, f"уже есть в КУДиР: платёж разбит на {len(parts)} строк(и), сумма сходится — второй раз не вношу"))
                else:
                    partial[id(o)] = f"в КУДиР по этому платежу уже есть {len(parts)} стр. на {tot:,.2f} из {amt:,.2f}: проверь, не записан ли он дважды"
    skipped_ids = {id(o) for o, _ in skipped}
    work = [o for o in all_ops if id(o) not in skipped_ids]
    by_reason = defaultdict(list)
    for o, r in skipped:
        by_reason[r].append(o)
    for r, lst in by_reason.items():
        print(f"Не вошло: {len(lst)} шт. на {sum((o['debit'] or o['credit']) for o in lst):,.2f} — {r}")
    if skipped:
        print("  (полный список — на листе «Не вошло в черновик»)")
    items = [(o, *classify(o, ref, o["bank"])) for o in work]
    for o, _, fl in items:
        if id(o) in partial:
            fl.append(partial[id(o)])
    items.sort(key=lambda it: (datetime.datetime.strptime(it[0]["date"], "%d.%m.%Y"), it[0].get("bank") or "", str(it[0]["docno"])))
    try:
        refund_have = kudir_rows(a.existing or a.kudir) if (a.existing or a.kudir) else {}
    except Exception:  # noqa: BLE001
        refund_have = {}
    n_ref = check_refund_periods(items, all_ops, refund_have)
    if n_ref:
        print(f"⚠ Возвратов, которые надо проверить по периоду (строка красная): {n_ref}")
    if a.farmer:
        n_rules = apply_rules(items, load_rules(a.farmer))
        if n_rules:
            print(f"Правки бухгалтера: применено {n_rules}")
    if a.history and all_ops:
        start = min(datetime.datetime.strptime(o["date"], "%d.%m.%Y") for o in all_ops)
        filled, noted = apply_history(items, [h for h in history_rows(a.history) if h["date"] < start])
        print(f"История: заполнено по прошлым записям {filled}, заметок «раньше писали иначе» {noted}")
    diffs, infos = check(items, a.check) if a.check else ({}, {})
    if a.spravka:
        ens_i, ens_sk, ens_rep = ens_items(a.spravka, a.existing or a.kudir)
        for line in ens_rep:
            print(line)
        items += ens_i
        skipped += ens_sk
        items.sort(key=lambda it: (datetime.datetime.strptime(it[0]["date"], "%d.%m.%Y"), it[0].get("bank") or "", str(it[0]["docno"])))
    summaries = []
    for st in stmts:
        mine = {id(o) for o in st["ops"]}
        summaries.append(dict(
            label=f"{BANK_NAME[st['bank']]} — {Path(st['path']).stem}"[:90], stmt=st["tot"],
            draft=(sum((o["debit"] or z for o, _, _ in items if id(o) in mine), z), sum((o["credit"] or z for o, _, _ in items if id(o) in mine), z)),
            skipped=(sum((o["debit"] or z for o, _ in skipped if id(o) in mine), z), sum((o["credit"] or z for o, _ in skipped if id(o) in mine), z))))
    out = a.out or str(Path((a.pdf or a.spravka)[0]).with_suffix("")) + "_черновик_КУДиР.xlsx"
    write_draft(items, skipped, out, diffs, infos, base=a.template, summaries=summaries)
    marked = sum(1 for o, _, fl in items if fl or diffs.get(id(o)) or infos.get(id(o)))
    print(f"Сохранено: {out}  (новых строк: {len(items)}, из них подсвечено: {marked})")
    remember_draft(out, all_ops, own_inns)
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
