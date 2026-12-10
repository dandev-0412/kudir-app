# -*- coding: utf-8 -*-
"""Точка входа. Выбирает самый свежий код: встроенный или скачанный обновлением, и запускает программу.
Если скачанная версия не запускается — тихо откатывается на встроенную."""
import importlib.util
import json
import os
import sys
from pathlib import Path


def _hints():                       # только чтобы сборщик (PyInstaller) увидел все нужные модули
    import app, statement_to_kudir, updater, pdfplumber, openpyxl  # noqa: F401


def _data_dir():
    if os.environ.get("KUDIR_DATA"):
        return Path(os.environ["KUDIR_DATA"])
    if getattr(sys, "frozen", False):
        if sys.platform.startswith("win"):
            return Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "Knigovod"
        if sys.platform == "darwin":
            return Path.home() / "Library" / "Application Support" / "Knigovod"
        return Path.home() / ".local" / "share" / "Knigovod"
    return Path(__file__).resolve().parent


def _load(name, path):
    spec = importlib.util.spec_from_file_location(name, str(path))
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


def _bundled_version():
    import updater
    return updater.VERSION, updater


def main():
    here = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    code = None
    try:
        base = _data_dir() / "code"
        cur = json.loads((base / "current.json").read_text(encoding="utf-8"))["version"]
        cand = base / cur
        bv, upd = _bundled_version()
        if cand.is_dir() and (cand / "app.py").exists() and upd.newer(cur, bv):
            code = cand
    except Exception:       # noqa: BLE001
        code = None
    if code is not None:
        saved = dict(sys.modules)
        try:
            sys.path.insert(0, str(code))
            for name in ("updater", "statement_to_kudir", "app"):
                _load(name, code / f"{name}.py")
            sys.modules["app"].main()
            return
        except SystemExit:
            raise
        except Exception:   # noqa: BLE001  # обновлённый код сломан — откат на встроенный
            try:
                (_data_dir() / "code" / "current.json").unlink()
            except OSError:
                pass
            for k in ("updater", "statement_to_kudir", "app"):
                sys.modules.pop(k, None)
            sys.modules.update({k: v for k, v in saved.items() if k in ("updater", "statement_to_kudir", "app")})
            if code and str(code) in sys.path:
                sys.path.remove(str(code))
    import app
    app.main()


if __name__ == "__main__":
    main()
