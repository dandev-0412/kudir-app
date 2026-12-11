# -*- coding: utf-8 -*-
"""Проверка «чистоты» перед выпуском для других людей.
Берёт всё, что у нас есть про клиентов (ИНН и названия из базы контрагентов, названия организаций, имена фермеров из файлов КУДиР)
и ищет это во всём, что попадёт в выпуск: в коде, шаблоне, подготовленных данных, в готовой папке/архиве приложения.
Нашлось хоть что-то — выпуск НЕ делается.
Использование: python clean_check.py <что проверить: папки/файлы/zip> --data <папки с нашими данными> [--data ...]"""
import argparse
import io
import json
import re
import sys
import zipfile
from pathlib import Path


PUBLIC = ("казначейство россии", "фнс россии", "пфр", "социальный фонд", "сбербанк", "т-банк", "тинькофф", "альфа-банк", "россельхозбанк",
          "банк точка", "ифнс", "межрайонная ифнс")      # государственные органы и банки — не клиенты, они вшиты в программу законно


def _secret(n):
    return len(n) >= 6 and not any(w in n.lower() for w in PUBLIC)


def collect_secrets(data_dirs):
    inns, names = set(), set()
    for d in data_dirs:
        d = Path(d)
        if not d.exists():
            continue
        for f in list(d.rglob("counterparties.json")) + list(d.rglob("known_names.json")):
            try:
                js = json.loads(f.read_text(encoding="utf-8"))
            except Exception:  # noqa: BLE001
                continue
            if isinstance(js, dict):
                for k, v in js.items():
                    if re.fullmatch(r"\d{10}|\d{12}", str(k)):
                        inns.add(str(k))
                    if isinstance(v, str) and _secret(v):
                        names.add(v)
            elif isinstance(js, list):
                names |= {x for x in js if isinstance(x, str) and _secret(x)}
        for sub in ("КУДиР клиентов", "КУДиР фермеров", "Книги", "farmers", "rules"):          # имена фермеров из названий файлов
            for f in (d / sub).rglob("*") if (d / sub).exists() else []:
                if f.is_file() and f.suffix in (".xlsx", ".json") and not f.name.startswith(("~", ".")):
                    stem = f.stem
                    if _secret(stem) and not stem.startswith("_"):
                        names.add(stem)
    return inns, names


def _chunks(path):
    """Отдаёт (имя, текст) содержимого файла; zip/xlsx/jar раскрываются, внутри тоже ищем."""
    p = Path(path)
    try:
        data = p.read_bytes()
    except Exception:  # noqa: BLE001
        return
    yield from _bytes_chunks(str(p), data, 0)


def _bytes_chunks(name, data, depth):
    yield name, data.decode("utf-8", "ignore") + "\n" + data.decode("cp1251", "ignore")
    if depth < 3 and data[:2] == b"PK":
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                for n in z.namelist():
                    if n.endswith("/"):
                        continue
                    yield from _bytes_chunks(f"{name}::{n}", z.read(n), depth + 1)
        except Exception:  # noqa: BLE001
            pass


def scan(targets, inns, names):
    bad = []
    files = []
    for t in targets:
        t = Path(t)
        files += [f for f in t.rglob("*") if f.is_file()] if t.is_dir() else [t]
    skip = {".dll", ".pyd", ".so", ".dylib", ".exe", ".png", ".ico", ".icns"}      # библиотеки и картинки наших данных содержать не могут
    for f in files:
        if f.suffix.lower() in skip and f.stat().st_size > 20000:
            continue
        for name, text in _chunks(f):
            low = text.lower()
            for i in inns:
                if re.search(rf"(?<!\d){i}(?!\d)", text):
                    bad.append((name, f"ИНН {i}"))
            for n in names:
                if n.lower() in low:
                    bad.append((name, f"«{n}»"))
    return files, bad


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("targets", nargs="+")
    ap.add_argument("--data", action="append", default=[], help="ещё папка с нашими данными (можно несколько раз); «КУДиР — данные», «КУДиР_программа» и «_старые_данные» ищутся сами")
    a = ap.parse_args()
    here = Path(__file__).resolve().parent
    auto = [here / "_старые_данные", Path.home() / "КУДиР — данные", Path.home() / "КУДиР_программа"]     # где обычно лежат наши данные
    inns, names = collect_secrets(a.data + [str(x) for x in auto])
    if not inns and not names:
        print("⚠ Не нашёл наших данных для сверки (проверьте --data): проверка ничего не доказывает.")
        return 2
    files, bad = scan(a.targets, inns, names)
    print(f"Проверено файлов: {len(files)}. Образцов из наших данных для поиска: {len(inns)} ИНН и {len(names)} названий.")
    if bad:
        print("❌ НАЙДЕНЫ НАШИ ДАННЫЕ — выпуск делать нельзя:")
        for n, what in sorted(set(bad))[:30]:
            print(f"   {what}  →  {n}")
        return 1
    print("✓ Наших данных в выпуске нет.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
