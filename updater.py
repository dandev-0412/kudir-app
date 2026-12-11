# -*- coding: utf-8 -*-
"""Проверка и установка обновлений программы.
Из интернета берётся только маленький файл version.json и (по кнопке «Обновить») архив с КОДОМ программы.
Ничего с компьютера наружу не отправляется. Данные (справочники, КУДиР, правила) обновление не трогает."""
import hashlib
import io
import json
import os
import shutil
import sys
import urllib.request
import zipfile
from pathlib import Path

VERSION = "1.4.0"
REPO = "dandev-0412/kudir-app"            # "владелец/репозиторий" на GitHub; пусто — проверка обновлений выключена
CODE_FILES = ("app.py", "statement_to_kudir.py", "updater.py")     # что входит в обновление кода
DATA_FILES = ("kudir_template.xlsx", "kudir_template_nds.xlsx")                                # пустой шаблон КУДиР — тоже обновляется


def data_dir():
    """Служебная папка программы (скачанные обновления, шаблон). Пользователю не показывается."""
    if os.environ.get("KUDIR_DATA"):
        d = Path(os.environ["KUDIR_DATA"])
    elif getattr(sys, "frozen", False):
        if sys.platform.startswith("win"):
            d = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "Knigovod"
        elif sys.platform == "darwin":
            d = Path.home() / "Library" / "Application Support" / "Knigovod"
        else:
            d = Path.home() / ".local" / "share" / "Knigovod"
    else:
        d = Path(__file__).resolve().parent
    d.mkdir(parents=True, exist_ok=True)
    return d


user_dir = data_dir        # шаблон кладём туда же, где его ищет ядро


def _ver(s):
    out = []
    for p in str(s).strip().lstrip("vV").split("."):
        try:
            out.append(int(p))
        except ValueError:
            out.append(0)
    return tuple(out)


def newer(a, b):
    return _ver(a) > _ver(b)


def version_url():
    if os.environ.get("KUDIR_UPDATE_URL"):
        return os.environ["KUDIR_UPDATE_URL"]
    return f"https://raw.githubusercontent.com/{REPO}/main/version.json" if REPO else ""


def _get(url, timeout=15):
    req = urllib.request.Request(url, headers={"User-Agent": "kudir-updater"})
    with urllib.request.urlopen(req, timeout=timeout) as r:      # noqa: S310
        return r.read()


def check():
    """Возвращает dict(version, notes, zip, sha256) если есть версия новее, иначе None. Ошибки сети — тихо None."""
    url = version_url()
    if not url:
        return None
    try:
        info = json.loads(_get(url).decode("utf-8"))
        if newer(info["version"], VERSION) and info.get("zip"):
            return info
    except Exception:       # noqa: BLE001
        return None
    return None


def install(info):
    """Скачивает архив, проверяет контрольную сумму и раскладывает в <данные>/code/<версия>/. Возвращает текст ошибки или None."""
    try:
        raw = _get(info["zip"], timeout=60)
        if info.get("sha256") and hashlib.sha256(raw).hexdigest().lower() != info["sha256"].lower():
            return "Скачанный файл повреждён (не сошлась контрольная сумма). Попробуйте ещё раз."
        zf = zipfile.ZipFile(io.BytesIO(raw))
        names = {Path(n).name: n for n in zf.namelist() if not n.endswith("/")}
        for need in ("app.py", "statement_to_kudir.py", "updater.py"):
            if need not in names:
                return f"В обновлении нет файла {need}."
        base = data_dir() / "code"
        tmp = base / f"_tmp_{info['version']}"
        shutil.rmtree(tmp, ignore_errors=True)
        tmp.mkdir(parents=True)
        for short, full in names.items():
            if short in CODE_FILES or short in DATA_FILES:
                (tmp / short).write_bytes(zf.read(full))
        for f in CODE_FILES:                                  # проверка, что код хотя бы компилируется
            compile((tmp / f).read_text(encoding="utf-8"), f, "exec")
        dest = base / info["version"]
        shutil.rmtree(dest, ignore_errors=True)
        tmp.rename(dest)
        for f in DATA_FILES:                                  # пустой шаблон обновляем сразу (это не данные клиентов)
            if (dest / f).exists() and not (f == "kudir_template.xlsx" and (data_dir() / "template.custom").exists()):     # свой шаблон человека не затираем
                shutil.copy(dest / f, data_dir() / f)
        (base / "current.json").write_text(json.dumps({"version": info["version"]}), encoding="utf-8")
        for old in sorted((p for p in base.iterdir() if p.is_dir() and not p.name.startswith("_")), key=lambda p: _ver(p.name))[:-2]:
            shutil.rmtree(old, ignore_errors=True)            # храним две последние версии
        return None
    except Exception as e:      # noqa: BLE001
        return f"Не получилось обновить: {type(e).__name__}: {e}"
