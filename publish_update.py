# -*- coding: utf-8 -*-
"""Готовит обновление к выпуску (запускается у разработчика, не у бухгалтеров).
Использование: python publish_update.py 1.1.0 "Что нового: ..."
Создаёт updates/code.zip и version.json. Дальше их кладут на GitHub (делает Claude)."""
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
FILES = ["app.py", "statement_to_kudir.py", "updater.py", "kudir_template.xlsx", "kudir_template_nds.xlsx"]


def main():
    if len(sys.argv) < 3:
        sys.exit('Нужно: python publish_update.py <версия> "<что нового>"')
    ver, notes = sys.argv[1].lstrip("vV"), sys.argv[2]
    src = (HERE / "updater.py").read_text(encoding="utf-8")
    src = re.sub(r'^VERSION = ".*"', f'VERSION = "{ver}"', src, count=1, flags=re.M)
    (HERE / "updater.py").write_text(src, encoding="utf-8")
    repo = re.search(r'^REPO = "(.*?)"', src, flags=re.M).group(1)
    if not repo:
        sys.exit("В updater.py не заполнен REPO (владелец/репозиторий).")
    out = HERE / "updates"
    out.mkdir(exist_ok=True)
    zp = out / "code.zip"
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        for f in FILES:
            z.write(HERE / f, f)
    import subprocess
    chk = HERE / "clean_check.py"
    if chk.exists():                       # в обновление не должно попасть ничего из данных клиентов
        r = subprocess.run([sys.executable, str(chk), str(zp)] + (["--data", str(HERE / "tests")] if (HERE / "tests").exists() else []), capture_output=True, text=True)
        print(r.stdout.strip())
        if r.returncode != 0:
            zp.unlink()
            sys.exit("ОБНОВЛЕНИЕ НЕ ВЫПУЩЕНО: в нём нашлись данные клиентов.")
    sha = hashlib.sha256(zp.read_bytes()).hexdigest()
    info = {"version": ver, "notes": notes, "sha256": sha,
            "zip": f"https://raw.githubusercontent.com/{repo}/main/updates/code.zip"}
    (HERE / "version.json").write_text(json.dumps(info, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"Готово: версия {ver}, {zp.stat().st_size // 1024} КБ")


if __name__ == "__main__":
    main()
