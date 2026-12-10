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
# Как записывать проценты по кредиту (у разных фермеров формулировки отличаются): (содержание операции, расшифровка; {d} — дата договора)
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
def _data_dir():
    """Папка с данными (справочник, поправки по фермерам, шаблон). Рядом со скриптом; у собранного приложения — в домашней папке."""
    if os.environ.get("KUDIR_DATA"):
        d = Path(os.environ["KUDIR_DATA"])
    elif getattr(sys, "frozen", False):
        d = Path.home() / "КУДиР_программа"
    else:
        d = Path(__file__).resolve().parent
    d.mkdir(parents=True, exist_ok=True)
    bundle = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    for name in ("counterparties.json", "kudir_template.xlsx"):          # при первом запуске кладём заготовки
        if not (d / name).exists() and (bundle / name).exists():
            shutil.copy(bundle / name, d / name)
    return d


DATA_DIR = _data_dir()
REF_FILE = DATA_DIR / "counterparties.json"   # общая база: ИНН -> как писать в КУДиР (для всех фермеров)
FARMERS_DIR = DATA_DIR / "farmers"            # поправки по каждому фермеру: farmers/<имя>.json (если у него название пишется иначе)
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
    """(общая база, поправки фермера). Для работы используется {**общая, **поправки}."""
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
    """Подходит ли название из КУДиР («ИП Сурашев Р.Р.», «АО РосАгроЛизинг») к названию из выписки (полное, капсом, с формой собственности)."""
    k, r = _tokens(known), _tokens(raw)
    main = [w for w in k if len(w) > 1]
    inits = [w for w in k if len(w) == 1]
    if not main or sum(len(w) for w in main) < 5:
        return False
    for w in main:
        if not any(x == w or (len(w) >= 5 and x.startswith(w)) or (len(x) >= 6 and w.startswith(x)) for x in r):
            return False
    if inits:                                    # «Сурашев Р.Р.» — инициалы должны совпасть с именем и отчеством в выписке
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


RULES_DIR = DATA_DIR / "rules"                   # правки бухгалтера по каждому фермеру: rules/<имя>.json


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
    for e0, c in seen_inn.items():             # одна и та же правка у разных организаций — это общее правило фермера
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


FARMER_NAMES = []        # ФИО фермера, чей КУДиР заполняем (берём с титульного листа КУДиР): нужно, чтобы узнать «вноситель — сам фермер»
CASH_SHORT_WORDS = ["прием ден", "приём ден", "внесение ден", "взнос ден", "прием средств", "приём средств", "внесение средств"]


def kudir_owner_names(path):
    """ФИО владельца КУДиР с титульного листа (три слова с заглавной буквы, например «Болаченцев Александр Сергеевич»)."""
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
    """В тексте есть тот же человек, что и владелец КУДиР: совпадают фамилия и ИНИЦИАЛЫ («Болаченцев А.С.» / «БОЛАЧЕНЦЕВ АЛЕКСАНДР СЕРГЕЕВИЧ»)."""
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


def classify(op, ref, bank):
    """Строка КУДиР по операции. Колонку «Документы» (P) программа не заполняет никогда: её отмечает бухгалтер."""
    row, flags = _classify(op, ref, bank)
    row["P"] = None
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
            flags.append("взнос наличных через банкомат: у этого фермера записывают как доход (наличная выручка); проверь, что это не собственные деньги")
        elif has(p, CASH_SHORT_WORDS) and depositor_is_farmer(op["purpose"] + " " + op["cp_name"]):   # «прием ден. нал.», «прием денежных средств» от самого фермера
            row.update(E="Признан доход: внесение наличных", F=None, H="внесение наличных", K=amount, J="фл", P="фл")
            flags.append("внесение наличных: вноситель — сам фермер (фамилия и инициалы совпали с КУДиР); проверь, что это не собственные деньги")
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
            flags.append("комиссия: проверь, как у этого фермера записывают банк и тип документа")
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
    if has(p, CARD_WORDS) or has(p, CASH_WORDS):          # покупки картой и снятие наличных — у всех фермеров всегда мимо КУДиР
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
    return out


def learn(ops, kudir_path, common, farmer_ref, own_inns, farmer=None):
    """Пополняет общую базу организаций из КУДиР. Если у этого фермера организация записана иначе, чем в общей базе, —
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
        print(f"Справочник: в общую базу добавлено организаций — {nc}" + (f"; в поправки фермера «{farmer}» — {nf}" if farmer else ""))
        return
    hist = history_rows(kudir_path)
    print(f"ОБУЧЕНИЕ{(' на КУДиР «' + Path(kudir_path).stem + '»') if kudir_path else ''}")
    print(f"• Платежей в выписках: {rep['ops']}. Нашла им пару в КУДиР: {rep['matched']}. Без пары (нет в КУДиР): {len(rep['unmatched'])}.")
    if rep["matched"] == 0:
        print("  ⚠ Ни один платёж не нашёлся в КУДиР. Скорее всего, выписка и КУДиР за разные периоды или от разных фермеров — "
              "учиться не на чем.")
    print(f"• Новых организаций в общую базу: {nc}")
    for inn, name, raw in rep["new_common"]:
        print(f"    + {inn} → {name}")
    print(f"• Уже знала, названия совпали: {rep['known'] + rep['farmer_known']}")
    if farmer or nf:
        print(f"• У этого фермера записано не так, как у других (его поправки): {nf}")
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
    L["K"] = find(lambda h: h.startswith("доходы"))
    L["L"] = find(lambda h: h.startswith("субсидии"))
    L["M"] = find(lambda h: h.startswith("расходы"))
    L["N"] = find(lambda h: "безнал" in h)
    L["O"] = find(lambda h: "налич" in h and "безнал" not in h)
    L["P"] = find(lambda h: h.startswith("документы"))
    L["Q"] = find(lambda h: h.startswith("комментар"))
    L["_head"] = head_row
    return L


def note_targets(note):
    """Какие столбцы КУДиР надо подсветить для этого замечания (ключи колонок: C, D, E, F, H, I, K, N...)."""
    n = note.lower()
    rules = [("организация узнана", "F"), ("по прошлым правкам", "E"), ("новый контрагент", "F"), ("субсидия/грант", "FH"), ("не понял", "E"), ("единый налоговый", "EH"),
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
    for note, level in [(f, "red" if f.startswith(("не распознано", "не понял", NEEDED)) else "yellow") for f in flags] \
            + [(d, "red") for d in diffs_] + [(i, "yellow") for i in infos_]:
        for col in note_targets(note):
            if marks.get(col) != "red":
                marks[col] = level
    return marks


# ───────────────────────── 5. Запись в КУДиР ─────────────────────────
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


def write_into_kudir(base_path, items, skipped, path, diffs, infos, summaries):
    """Дописывает новые строки в КУДиР (base_path): всё, что там было, остаётся.
    Строки, которые по дате позже последней записи, идут в конец (в пустые заготовки, а если их не хватает — вставкой перед итогами).
    Строки, которые по дате раньше последней записи, вставляются в нужное место по дате (сиреневым), с пояснением, откуда они.
    Итоги и номера строк пересчитываются."""
    wb = openpyxl.load_workbook(base_path)
    halves = _half_sheets(wb)
    by_half = {1: [], 2: []}
    for it in items:
        by_half[1 if int(it[0]["date"][3:5]) <= 6 else 2].append(it)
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

        def fill(r, op, row, flags, mid, token):
            for col, st in styles.items():
                ws.cell(r, col)._style = copy(st)
            ws.row_dimensions[r].height = None
            for key in "BCDEFGHIJKLNPQ":
                if L.get(key):
                    ws.cell(r, L[key]).value = row.get(key)
            if L.get("M") and L.get("N") and L.get("O"):
                n_, o_ = openpyxl.utils.get_column_letter(L["N"]), openpyxl.utils.get_column_letter(L["O"])
                ws.cell(r, L["M"]).value = f"=SUM({n_}{r}:{o_}{r})"
            notes = list(flags) + diffs.get(id(op), []) + infos.get(id(op), [])
            if mid:
                for col in range(1, table_last + 1):
                    ws.cell(r, col).fill = lilac
            if notes:
                marks = cell_marks(flags, diffs.get(id(op), []), infos.get(id(op), []))
                for key, level in marks.items():
                    if L.get(key):
                        ws.cell(r, L[key]).fill = red if level == "red" else yellow
                for f in flags:                      # комментарий прямо в ячейке: что новое и как записано
                    if f.startswith(NEEDED):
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
                    return f"№ {ws.cell(x, L['C']).value} от {ws.cell(x, L['D']).value:%d.%m.%Y}" if x else "начала таблицы"
                src = f"{BANK_NAME.get(op.get('bank'), '')}, выписка «{op.get('src', '')}», платёж № {op['docno']} от {op['date']}"
                text = f"Вставлена по дате между записями {ref(prev_r)} и {ref(next_r) if next_r else 'концом таблицы'}. Источник: {src}."
                c.value = text + (" " + c.value[c.value.index("§", 1) + 2:] if c.value.index("§", 1) + 2 < len(c.value) else "")
                cm = openpyxl.comments.Comment("Добавлено программой по дате.\nИсточник: " + src, "Выписки → КУДиР")
                cm.width, cm.height = 330, 110
                ws.cell(r, L["C"]).comment = cm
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
    ens = [x for x in skipped if x[1] == ENS_REASON]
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
                             purpose=row[6] or ""), ENS_REASON))
        del wb["ЕНС"]
    if ens:
        _skipped_sheet_one(wb, ens, "ЕНС", "Пояснение")
    _skipped_sheet_one(wb, [x for x in skipped if x[1] != ENS_REASON], "Не вошло в черновик", "Почему пропущено")


def _skipped_sheet_one(wb, skipped, title, last_head):
    """Лист со списком операций: крупный шрифт, перенос текста, строки по высоте текста, итоги."""
    ws2 = wb.create_sheet(title)
    f, bold = Font(name="Arial", size=12), Font(name="Arial", size=12, bold=True)
    head_fill = PatternFill("solid", fgColor="D9E2F3")
    group_fill = PatternFill("solid", fgColor="F2F2F2")
    widths = [13, 11, 15, 15, 20, 32, 75, 55]
    heads = ["Дата", "№", "Списано", "Поступило", "Банк", "Кто", "Назначение платежа", last_head]
    ws2.append(heads)
    for c in ws2[1]:
        c.font, c.fill = bold, head_fill
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws2.row_dimensions[1].height = 30
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def lines(text, width):
        return sum(max(1, -(-len(part) // max(1, int(width * 0.95)))) for part in str(text or "").split("\n"))

    def dkey(x):
        d = x[0]["date"]
        return (x[1], d[6:] + d[3:5] + d[:2])

    for op, reason in sorted(skipped, key=dkey):
        ws2.append([op["date"], op["docno"], op["debit"] and float(op["debit"]), op["credit"] and float(op["credit"]),
                    op.get("bank_text") or BANK_NAME.get(op.get("bank"), ""), op["cp_name"], op["purpose"], reason])
        r = ws2.max_row
        for c in ws2[r]:
            c.font, c.border = f, border
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for col in (3, 4):
            ws2.cell(r, col).number_format = "#,##0.00"
        n = max(lines(ws2.cell(r, i + 1).value, w) for i, w in enumerate(widths) if i not in (2, 3))
        ws2.row_dimensions[r].height = max(24, 17 * n + 6)
    for i, w in enumerate(widths, start=1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"
    ws2.sheet_view.zoomScale = 110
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
        ws2.row_dimensions[r].height = max(24, 17 * lines(reason, 55) + 6)


def write_draft(items, skipped, path, diffs=None, infos=None, base=None, summaries=None):
    """Результат = КУДиР `base` (КУДиР фермера или пустой шаблон) + новые строки."""
    base = base or str(DATA_DIR / "kudir_template.xlsx")
    if not Path(base).exists():
        sys.exit("Не найден kudir_template.xlsx (лежит в папке с данными программы) — без него новый КУДиР не создать.")
    write_into_kudir(base, items, skipped, path, diffs or {}, infos or {}, summaries or [])


# ───────────────────────── 6. Запуск ─────────────────────────
def main(argv=None):
    for stream in (sys.stdout, sys.stderr):       # старая консоль Windows (cp866/cp1251) не знает значков ✓ ⚠ — не падаем, а заменяем
        try:
            stream.reconfigure(errors="replace")
        except Exception:  # noqa: BLE001
            pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pdf", nargs="*", help="одна или несколько выписок (разных банков тоже можно)")
    ap.add_argument("--learn-names", nargs="+", metavar="КУДиР.xlsx", help="запомнить названия организаций из КУДиР (выписка не нужна)")
    ap.add_argument("--kudir", metavar="КУДиР.xlsx", help="КУДиР фермера: в него дописываются новые строки (всё прежнее остаётся); "
                    "заодно берутся прошлые записи, платежи, уже внесённые в него, пропускаются, база контрагентов пополняется")
    ap.add_argument("--learn", metavar="КУДиР.xlsx", help="пополнить справочник контрагентов из готового КУДиР")
    ap.add_argument("--check", metavar="КУДиР.xlsx", help="сверить результат с готовым КУДиР (для проверки точности)")
    ap.add_argument("--template", metavar="КУДиР.xlsx", help="в какой файл дописывать (по умолчанию — пустой kudir_template.xlsx)")
    ap.add_argument("--history", metavar="КУДиР.xlsx", help="КУДиР с прошлыми месяцами: нераспознанное заполняется по тому, как "
                    "контрагента записывали раньше (берутся только записи ДО даты выписки)")
    ap.add_argument("--existing", metavar="КУДиР.xlsx", help="платежи, которые уже есть в этом КУДиР (по № и сумме), в черновик не попадут")
    ap.add_argument("--farmer", metavar="ИМЯ", help="имя фермера: для него ведутся отдельные поправки к общей базе контрагентов")
    ap.add_argument("--only-learn", action="store_true", help="только пополнить базу контрагентов из КУДиР (нужен --learn), черновик не делать")
    ap.add_argument("-o", "--out", help="куда сохранить результат")
    a = ap.parse_args(argv)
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
    if not a.pdf:
        ap.error("укажи выписку (или --learn-names КУДиР.xlsx)")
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
    if a.learn:
        report = learn(all_ops, a.learn, common, fref, own_inns, a.farmer)
        save_ref(common, fref, a.farmer)
        print_learn_report(report, a.learn, a.farmer, common, verbose=a.only_learn)
        rules = load_rules(a.farmer)
        changed = learn_rules(all_ops, a.learn, {**common, **fref}, own_inns, a.farmer, rules) if a.farmer else []
        save_rules(a.farmer, rules)
        if a.only_learn:
            if a.farmer:
                print(f"• Правки бухгалтера: запомнила новых или изменённых правил — {len(changed)} (всего у фермера «{a.farmer}»: {len(rules)}).")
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
    items.sort(key=lambda it: (datetime.datetime.strptime(it[0]["date"], "%d.%m.%Y"), it[0]["bank"], str(it[0]["docno"])))
    if a.farmer:
        n_rules = apply_rules(items, load_rules(a.farmer))
        if n_rules:
            print(f"Правки бухгалтера: применено {n_rules}")
    if a.history:
        start = min(datetime.datetime.strptime(o["date"], "%d.%m.%Y") for o in all_ops)
        filled, noted = apply_history(items, [h for h in history_rows(a.history) if h["date"] < start])
        print(f"История: заполнено по прошлым записям {filled}, заметок «раньше писали иначе» {noted}")
    diffs, infos = check(items, a.check) if a.check else ({}, {})
    summaries = []
    for st in stmts:
        mine = {id(o) for o in st["ops"]}
        summaries.append(dict(
            label=f"{BANK_NAME[st['bank']]} — {Path(st['path']).stem}"[:90], stmt=st["tot"],
            draft=(sum((o["debit"] or z for o, _, _ in items if id(o) in mine), z), sum((o["credit"] or z for o, _, _ in items if id(o) in mine), z)),
            skipped=(sum((o["debit"] or z for o, _ in skipped if id(o) in mine), z), sum((o["credit"] or z for o, _ in skipped if id(o) in mine), z))))
    out = a.out or str(Path(a.pdf[0]).with_suffix("")) + "_черновик_КУДиР.xlsx"
    write_draft(items, skipped, out, diffs, infos, base=a.template, summaries=summaries)
    marked = sum(1 for o, _, fl in items if fl or diffs.get(id(o)) or infos.get(id(o)))
    print(f"Сохранено: {out}  (новых строк: {len(items)}, из них подсвечено: {marked})")
    return 0 if all_ok else 1


if __name__ == "__main__":
    sys.exit(main())
