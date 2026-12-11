#!/usr/bin/env python3
"""Окно программы «Книговод».

Запускает на ЭТОМ компьютере маленький сервер (адрес 127.0.0.1, наружу он не виден) и открывает вкладку браузера.
Файлы никуда не отправляются: выписки копируются во временную папку, обрабатываются и удаляются.
Когда вкладку закрывают, программа сама завершается.
"""
import contextlib
import datetime
import http.server
import io
import json
import os
import re
import secrets
import shutil
import socketserver
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.parse
import warnings
import webbrowser
from pathlib import Path

warnings.simplefilter("ignore")
import statement_to_kudir as core  # noqa: E402
import updater  # noqa: E402

TOKEN = secrets.token_urlsafe(16)          # защита: запросы без этого кода сервер не принимает
DATA = core.DATA_DIR
USER = core.USER_DIR                        # видимая пользователю папка с книгами (человек сам выбирает, где она лежит)
def books_dir(user):
    """Папка с книгами: сама выбранная папка (без подпапок). В режиме разработки (папка данных = папка кода) — подпапка «Книги»."""
    u = Path(user)
    try:
        same = u.resolve() == Path(DATA).resolve()
    except OSError:
        same = False
    return u / "Книги" if same else u


def flatten_books(user, books):
    """Старые подпапки «КУДиР клиентов» и «Готовые черновики» разбираем: файлы — в общую папку книг, ничего не затирая."""
    user, books = Path(user), Path(books)
    try:
        books.mkdir(parents=True, exist_ok=True)
        for name in (core.LIB_NAME, core.LEGACY_LIB_NAME, "Готовые черновики"):
            src = user / name
            if not src.is_dir() or src.resolve() == books.resolve():
                continue
            for f in sorted(src.iterdir()):
                if f.is_dir():
                    if f.name == "_архив" and not (books / "_архив").exists():
                        shutil.move(str(f), str(books / "_архив"))
                    continue
                shutil.move(str(f), str(unique_path(books / f.name)))
            try:
                src.rmdir()
            except OSError:
                pass
    except OSError:
        pass


def unique_path(p):
    p = Path(p)
    n, q = 1, p
    while q.exists():
        n += 1
        q = p.with_name(f"{p.stem} ({n}){p.suffix}")
    return q


DATE_TAIL = re.compile(r"\s*\d{2}\.\d{2}\.\d{4}(\s*\(\d+\))?\s*$")


def strip_date(stem):
    """«Иванов А.С. 11.12.2026» → «Иванов А.С.»: ключ клиента не зависит от даты в имени файла."""
    return DATE_TAIL.sub("", stem).strip() or stem


def old_versions():
    """Группы книг одного клиента (имя без даты): оставляем самую свежую, остальные — «старые версии»."""
    groups = {}
    for p in LIB_DIR.glob("*.xlsx"):
        if p.name.startswith(("~", ".")):
            continue
        groups.setdefault(strip_date(p.stem).lower(), []).append(p)
    out = []
    for g in groups.values():
        if len(g) > 1:
            g.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            out.append({"keep": g[0].name, "remove": [p.name for p in g[1:]]})
    return sorted(out, key=lambda x: x["keep"])


def dated_name(stem):
    return f"{strip_date(stem)} {datetime.datetime.now():%d.%m.%Y}.xlsx"


LIB_DIR = books_dir(USER)                   # сюда складываются книги клиентов — они появляются в выпадающем списке
OUT_DIR = LIB_DIR                           # результат кладём туда же
LOG_FILE = DATA / "журнал.txt"
SETTINGS_FILE = DATA / "settings.json"


def load_settings():
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:       # noqa: BLE001
        return {}


def save_settings(upd):
    st = load_settings()
    st.update({k: v for k, v in upd.items() if k in ("onboarded", "dev", "folder", "write_mode")})
    try:
        SETTINGS_FILE.write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass
    return st
WORK = Path(tempfile.mkdtemp(prefix="kudir_"))
STATE = dict(last_ping=time.time(), seen=False, bye_at=None, last_file=None, window=False)
UPD = dict(info=None, busy=False, error=None, checked=0)
JOBS = {}
LOCK = threading.Lock()
RUN_LOCK = threading.Lock()
flatten_books(USER, LIB_DIR)


def default_folder():
    """Предлагаемое место для файлов: «Документы\\Книги» (с учётом OneDrive и русских названий)."""
    h = Path.home()
    for c in (h / "OneDrive" / "Documents", h / "OneDrive" / "Документы", h / "Documents", h / "Документы"):
        if c.is_dir():
            return c / "Книги"
    return h / "Книги"


def apply_user_dir(path):
    """Переключает программу на выбранную папку: книги лежат там."""
    global USER, OUT_DIR, LIB_DIR
    USER = Path(path)
    LIB_DIR = OUT_DIR = books_dir(USER)
    core.migrate_lib_name(USER)
    flatten_books(USER, LIB_DIR)


def folder_state():
    f = load_settings().get("folder")
    ok = True
    if f:
        try:
            apply_user_dir(f)
        except OSError:
            ok = False
    return dict(path=str(USER), default=str(default_folder()), chosen=bool(f), ok=ok)


def move_user_files(old, new):
    """Переносит книги в новую папку, ничего не затирая."""
    old, new = Path(old), Path(new)
    if old.resolve() == new.resolve() or not old.is_dir():
        return 0
    flatten_books(old, books_dir(old))
    ob, nb = books_dir(old), books_dir(new)
    if not ob.is_dir() or ob.resolve() == nb.resolve():
        return 0
    nb.mkdir(parents=True, exist_ok=True)
    n = 0
    for f in sorted(ob.iterdir()):
        if f.is_dir():
            if f.name == "_архив" and not (nb / "_архив").exists():
                shutil.move(str(f), str(nb / "_архив"))
            continue
        if f.name.startswith((".", "~")):
            continue
        shutil.move(str(f), str(unique_path(nb / f.name)))
        n += 1
    return n


WIN_PICK_PS = r"""
[Console]::OutputEncoding=[Text.Encoding]::UTF8
try {
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class KnigovodPick {
  [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")] class FileOpenDialogCls {}
  [ComImport, Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  interface IShellItem {
    void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
    void GetParent(out IShellItem ppsi);
    void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string name);
    void GetAttributes(uint mask, out uint attr);
    void Compare(IShellItem psi, uint hint, out int order);
  }
  [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  interface IFileOpenDialog {
    [PreserveSig] int Show(IntPtr hwnd);
    void SetFileTypes(uint c, IntPtr p);
    void SetFileTypeIndex(uint i);
    void GetFileTypeIndex(out uint i);
    void Advise(IntPtr p, out uint c);
    void Unadvise(uint c);
    void SetOptions(uint o);
    void GetOptions(out uint o);
    void SetDefaultFolder(IShellItem s);
    void SetFolder(IShellItem s);
    void GetFolder(out IShellItem s);
    void GetCurrentSelection(out IShellItem s);
    void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string n);
    void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string n);
    void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string t);
    void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string t);
    void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string t);
    void GetResult(out IShellItem s);
  }
  [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
  public static string Pick(string title) {
    var d = (IFileOpenDialog)new FileOpenDialogCls();
    d.SetOptions(0x20 | 0x40);
    d.SetTitle(title);
    d.SetOkButtonLabel("Выбрать папку");
    int hr = d.Show(GetForegroundWindow());
    if (hr != 0) return "";
    IShellItem it; d.GetResult(out it);
    string p; it.GetDisplayName(0x80058000, out p);
    return p;
  }
}
'@
$r = [KnigovodPick]::Pick('Где хранить файлы Книговода?')
Write-Output $r
} catch { Write-Output 'ERR' }
"""

WIN_PICK_OLD_PS = r"""
[Console]::OutputEncoding=[Text.Encoding]::UTF8
Add-Type -AssemblyName System.Windows.Forms
$d=New-Object System.Windows.Forms.FolderBrowserDialog
$d.Description='Где хранить файлы Книговода?'
if($d.ShowDialog() -eq 'OK'){$d.SelectedPath}
"""



def pick_folder():
    """Системное окно выбора папки (не зависит от того, в окне программа или в браузере). Возвращает путь или None."""
    try:
        if sys.platform == "darwin":
            r = subprocess.run(["osascript", "-e", 'POSIX path of (choose folder with prompt "Где хранить файлы Книговода?")'],
                               capture_output=True, text=True, timeout=600)
            return r.stdout.strip() or None
        if sys.platform.startswith("win"):
            import base64
            for script in (WIN_PICK_PS, WIN_PICK_OLD_PS):
                enc = base64.b64encode(script.encode("utf-16-le")).decode()
                r = subprocess.run(["powershell", "-NoProfile", "-STA", "-EncodedCommand", enc],
                                   capture_output=True, timeout=600)
                out = r.stdout.decode("utf-8", "ignore").strip()
                if out == "ERR":
                    continue            # современное окно не открылось — пробуем старое
                return out or None
            return None
        r = subprocess.run(["zenity", "--file-selection", "--directory"], capture_output=True, text=True, timeout=600)
        return r.stdout.strip() or None
    except Exception:       # noqa: BLE001
        return None


try:
    folder_state()
except Exception:       # noqa: BLE001
    pass


def safe_name(text, default="файл", limit=60):
    cleaned = re.sub(r"[^\w .\-]", "", text or "", flags=re.U).strip(" .")
    return (cleaned or default)[:limit]


def log_error(text):
    try:
        with LOG_FILE.open("a", encoding="utf-8") as f:
            f.write(f"\n=== {datetime.datetime.now():%d.%m.%Y %H:%M:%S} ===\n{text}\n")
    except OSError:
        pass


def library():
    ps = [p for p in LIB_DIR.glob("*.xlsx") if not p.name.startswith(("~", "."))]
    return [p.name for p in sorted(ps, key=lambda p: p.stat().st_mtime, reverse=True)]


def run_core(args):
    """Запускает ядро программы, возвращает (код, текст журнала)."""
    buf = io.StringIO()
    code = 1
    with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(buf):
        try:
            code = core.main(args)
        except SystemExit as e:
            if e.code not in (None, 0):
                if not isinstance(e.code, int):
                    print(str(e.code))
                code = e.code if isinstance(e.code, int) else 2
            else:
                code = 0
        except Exception as e:  # noqa: BLE001
            tb = traceback.format_exc()
            log_error(tb)
            print(f"Ошибка: {type(e).__name__}: {e}\nПодробности записаны в файл «журнал.txt» в папке данных программы:\n{LOG_FILE}")
            code = 2
    return code, buf.getvalue().strip()


def is_spravka(path):
    """Справка налоговой о принадлежности сумм ЕНП (КНД 1120502) — по тексту первой страницы."""
    try:
        import pdfplumber
        with pdfplumber.open(str(path)) as pdf:
            return "1120502" in (pdf.pages[0].extract_text() or "")
    except Exception:  # noqa: BLE001
        return False


def reveal_path(path):
    """Показывает файл в проводнике / Finder (файл выделен)."""
    try:
        if sys.platform.startswith("win"):
            subprocess.Popen(["explorer", "/select,", str(path)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(Path(path).parent)])
    except OSError:
        pass


def download_template(kind):
    """Кладёт чистый шаблон в папку «Загрузки» и показывает его в проводнике / Finder."""
    name, title = (("kudir_template_nds.xlsx", "Шаблон КУДиР с НДС") if kind == "nds" else ("kudir_template.xlsx", "Шаблон КУДиР"))
    src = core.DATA_BUNDLED / name
    if not src.exists():
        src = DATA / name
    dl = Path.home() / "Downloads"
    if not dl.exists():
        dl = Path.home() / "Загрузки"
    dl.mkdir(parents=True, exist_ok=True)
    dst = dl / f"{title}.xlsx"
    n = 1
    while dst.exists():
        n += 1
        dst = dl / f"{title} ({n}).xlsx"
    shutil.copy(src, dst)
    reveal_path(dst)
    return dst


def open_path(path):
    if sys.platform.startswith("win"):
        os.startfile(str(path))                       # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


PAGE = r"""<!doctype html>
<html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Книговод</title>
<style>
:root{--bg:#f4f5f2;--card:#fff;--ink:#1d2320;--muted:#5d6a63;--line:#dfe3dc;--acc:#1f6f4a;--acc-ink:#fff;--warn:#9a5b00;--bad:#a02b2b;--ok:#1f6f4a;--log:#10231a;--logink:#d8efe2}
@media (prefers-color-scheme:dark){:root{--bg:#141a17;--card:#1d2621;--ink:#e8efe9;--muted:#9bab9f;--line:#2f3b34;--acc:#4fb582;--acc-ink:#0c1a12;--warn:#e0a44a;--bad:#f08a8a;--ok:#6cd09b;--log:#0b120e;--logink:#cfe8da}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 -apple-system,"Segoe UI",Roboto,Arial,sans-serif}
#app{display:flex;min-height:100vh}
#sidebar{width:236px;flex:none;background:var(--card);border-right:1px solid var(--line);padding:22px 12px;display:flex;flex-direction:column;gap:2px}
body.sb-closed #sidebar{display:none}
#sidebar .lg{font-weight:700;font-size:19px;padding:0 12px 16px;display:flex;gap:8px;align-items:center}
#sidebar .lg i{width:24px;height:24px;border-radius:8px;background:var(--acc);display:inline-block}
#sidebar a{padding:9px 12px;border-radius:10px;color:var(--ink);font-size:15px;display:flex;justify-content:space-between;cursor:pointer;user-select:none}
#sidebar a:hover{background:color-mix(in srgb,var(--acc) 12%,transparent);color:var(--acc)}
#sidebar .sep{height:1px;background:var(--line);margin:8px 6px}
#sidebar .push{flex:1}
#sidebar .ver{padding:0 12px;color:var(--muted);font-size:12.5px;display:flex;flex-direction:column;gap:2px}
#where{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:200px}
.subm{display:none;padding:0 0 4px 12px}.subm.open{display:block}
button.tm{display:block;width:100%;text-align:left;background:none;border:0;color:var(--muted);padding:7px 12px;border-radius:8px;font-size:14px;cursor:pointer}
button.tm:hover:not(:disabled){background:color-mix(in srgb,var(--acc) 12%,transparent);color:var(--acc)}
main{flex:1;min-width:0;padding:22px 34px 50px;position:relative}
#sbToggle{position:absolute;left:14px;top:16px}
button.icon{width:36px;height:36px;border:1px solid var(--line);border-radius:10px;background:var(--card);color:var(--ink);font-size:16px;cursor:pointer;display:inline-grid;place-items:center}
button.icon:hover{border-color:var(--acc);color:var(--acc)}
main h1{text-align:center;margin:0 0 2px;font-size:30px}.tag{text-align:center;color:var(--muted);font-size:13.5px;margin:0 0 24px}
.flow{display:flex;align-items:stretch;gap:12px;max-width:980px;margin:0 auto}
.flow .op{display:flex;align-items:center;font-size:28px;color:var(--muted);font-weight:300}
.flow .card{flex:1;min-width:0;min-height:270px;display:flex;flex-direction:column;border-radius:20px;border-width:1.5px;padding:18px;margin:0}
.card h2.t{font-size:12.5px;text-transform:uppercase;letter-spacing:.8px;color:var(--muted);font-weight:600;margin:0 0 12px}
.zone{margin-top:10px;flex:1;border:2px dashed var(--line);border-radius:14px;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;color:var(--muted);text-align:center;padding:10px;font-size:13.5px;cursor:pointer;transition:.15s}
.zone:hover,.zone.over,.zone.on{border-color:var(--acc);background:color-mix(in srgb,var(--acc) 7%,transparent)}
.zone b{color:var(--ink);font-size:16px}.zone .plus{font-size:26px;color:var(--acc);line-height:1}.zone a{color:var(--acc);cursor:pointer;text-decoration:underline}
.lv{font-size:13px;color:var(--muted);margin-top:8px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#stmtCard .drop{flex:1;flex-direction:column;justify-content:center;text-align:center;padding:12px;font-size:13.5px}
#stmtCard .drop div b{font-size:16px}
#bookCard .bi{flex:1;display:flex;align-items:center;justify-content:center;text-align:center;color:var(--muted);font-size:14px;padding:0 4px;word-break:break-word}
#bookCard .bi b{color:var(--ink)}
button.go{margin-top:12px;border:0;background:var(--acc);color:var(--acc-ink);border-radius:14px;padding:15px;font-size:17px;font-weight:600;width:100%;cursor:pointer}
button.go:disabled{opacity:1;background:color-mix(in srgb,var(--acc) 30%,var(--card));color:color-mix(in srgb,var(--acc-ink) 85%,transparent);cursor:not-allowed}
#status{margin:0;flex:1;display:none;flex-direction:column;gap:8px;border:0;padding:0;background:none}
#status .fname{font-size:14.5px;word-break:break-all}
#status .btns{margin-top:2px}#status .btns button{flex:1;min-width:0;padding:10px 8px;font-size:14px;border-radius:12px}
#showLog{font-size:13px;color:var(--muted);cursor:pointer;text-decoration:underline}
#bookCard .spin{margin:auto}
.more{display:flex;align-items:center;justify-content:center;gap:10px;margin:22px auto 0;color:var(--muted);font-size:14px;cursor:pointer;width:max-content;user-select:none}
.opts{display:none;max-width:980px;margin:12px auto 0;background:var(--card);border:1.5px solid var(--line);border-radius:18px;padding:18px 24px;gap:50px}
.opts.open{display:flex;flex-wrap:wrap}
.opts .w{flex:1;min-width:230px}.opts h3{margin:0 0 8px;font-size:12.5px;color:var(--muted);text-transform:uppercase;letter-spacing:.8px;font-weight:600}
.o{display:flex;gap:10px;align-items:flex-start;padding:5px 0;font-size:15px;cursor:pointer}.o small{display:block;color:var(--muted);font-size:13px}
.o input{margin-top:5px;accent-color:var(--acc);width:17px;height:17px}.o a{color:var(--acc);cursor:pointer;text-decoration:underline}
#chkMsg{position:fixed;left:50%;bottom:22px;transform:translateX(-50%);background:var(--ink);color:var(--bg);padding:10px 18px;border-radius:12px;font-size:14px;z-index:900;max-width:80vw;box-shadow:0 8px 24px rgba(0,0,0,.25)}
#chkMsg:empty{display:none}
#upd{max-width:980px;margin:0 auto 14px}
@media (max-width:900px){.flow{flex-direction:column}.flow .op{justify-content:center}.flow .card{min-height:0}}
h1{font-size:26px;margin:0 0 4px} .sub{color:var(--muted);margin:0 0 22px}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:18px 18px 16px;margin-bottom:14px}
.card h2{font-size:15px;margin:0 0 10px;letter-spacing:.02em}
.num{display:inline-grid;place-items:center;width:24px;height:24px;border-radius:50%;background:var(--acc);color:var(--acc-ink);font-size:13px;margin-right:8px}
select,input[type=text]{width:100%;padding:11px 12px;border:1px solid var(--line);border-radius:10px;background:var(--bg);color:var(--ink);font-size:16px}
.row{display:flex;gap:10px;align-items:center;flex-wrap:wrap} .row>select{flex:1;min-width:240px}
.drop{display:flex;align-items:center;gap:12px;border:2px dashed var(--line);border-radius:12px;padding:14px;cursor:pointer;transition:.15s}
.drop:hover,.drop.over{border-color:var(--acc);background:color-mix(in srgb,var(--acc) 7%,transparent)}
.drop b{font-weight:600} .drop span{color:var(--muted);font-size:14px} .drop input{display:none}
.files{margin-top:10px;display:flex;flex-direction:column;gap:6px}
.file{display:flex;align-items:center;gap:10px;border:1px solid var(--acc);border-radius:10px;padding:8px 12px}
.file span{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap} .file small{color:var(--muted)}
.x{background:none;border:0;color:var(--muted);cursor:pointer;font-size:20px;line-height:1}
.btns{display:flex;gap:10px;flex-wrap:wrap;margin-top:6px}
button.main{background:var(--acc);color:var(--acc-ink);border:0;border-radius:12px;padding:14px 22px;font-size:17px;font-weight:600;cursor:pointer;flex:1;min-width:220px}
button.sec{background:var(--card);color:var(--ink);border:1px solid var(--line);border-radius:12px;padding:12px 16px;font-size:15px;cursor:pointer}
button:disabled{opacity:.45;cursor:not-allowed}
.badge{display:inline-block;padding:3px 10px;border-radius:99px;font-size:14px;font-weight:600;margin-bottom:8px}
.badge.ok{background:color-mix(in srgb,var(--ok) 18%,transparent);color:var(--ok)}
.badge.bad{background:color-mix(in srgb,var(--bad) 18%,transparent);color:var(--bad)}
.badge.warn{background:color-mix(in srgb,var(--warn) 18%,transparent);color:var(--warn)}
pre{background:var(--log);color:var(--logink);border-radius:12px;padding:14px;font:13.5px/1.55 ui-monospace,Menlo,Consolas,monospace;white-space:pre-wrap;word-break:break-word;max-height:380px;overflow:auto;margin:8px 0 0}
.spin{display:none;align-items:center;gap:10px;color:var(--muted);margin-top:14px}
.spin i{width:18px;height:18px;border:3px solid var(--line);border-top-color:var(--acc);border-radius:50%;animation:r .8s linear infinite}
@keyframes r{to{transform:rotate(360deg)}}
.foot{color:var(--muted);font-size:13px;margin-top:18px;display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap}
.foot a{color:var(--muted);cursor:pointer;text-decoration:underline}
button.choice{display:block;width:100%;text-align:left;background:var(--card);color:var(--ink);border:2px solid var(--line);border-radius:14px;padding:14px 18px;margin-top:10px;font-size:15px;cursor:pointer;line-height:1.4}
button.choice:hover{border-color:var(--acc)}
button.choice b{font-size:17px;display:block;margin-bottom:2px}
.hint{color:var(--muted);font-size:14px;margin:8px 0 0}
#newBox{display:none;margin-top:10px}
.chk{display:inline-flex;align-items:center;gap:6px;font-size:14px;cursor:pointer;margin:0 6px;user-select:none}

#ob{position:fixed;inset:0;background:rgba(10,20,15,.72);z-index:1000;display:none;align-items:center;justify-content:center;padding:20px}
#ob .box{background:var(--card);color:var(--ink);border-radius:16px;max-width:560px;width:100%;padding:26px 28px;box-shadow:0 20px 60px rgba(0,0,0,.4)}
#ob h2{margin:0 0 10px;font-size:22px}
.pill{border:1.5px solid var(--line);border-radius:14px;padding:10px 18px;background:var(--card)}.pill.on{border-color:var(--acc);background:color-mix(in srgb,var(--acc) 12%,transparent);color:var(--acc)}
#ob p{margin:8px 0;line-height:1.5}
#ob .dots{display:flex;gap:6px;margin-bottom:14px}
#ob .dots i{width:26px;height:4px;border-radius:2px;background:var(--line)}
#ob .dots i.on{background:var(--acc)}
#ob .nav{display:flex;gap:10px;justify-content:space-between;align-items:center;margin-top:18px;flex-wrap:wrap}
#obDrop{border:2px dashed var(--line);border-radius:12px;padding:22px;text-align:center;cursor:pointer;margin-top:12px;color:var(--muted)}
#obDrop.over{border-color:var(--acc);background:rgba(31,111,74,.08)}
#obFiles{font-size:14px;color:var(--muted);margin-top:8px;max-height:110px;overflow:auto}
#obTip{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);z-index:1002;max-width:540px;width:calc(100% - 40px)}
#obTip .nav{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-top:12px}
.hl{position:relative;z-index:1001;box-shadow:0 0 0 4px var(--acc),0 0 0 9999px rgba(10,20,15,.6);border-radius:10px}
</style></head><body>
<div id="app">
<aside id="sidebar">
 <div class="lg"><i></i>Книговод</div>
 <a id="tour">Обучение</a>
 <div><a id="tplLink">Шаблон <span>▾</span></a><div class="subm" id="tplMenu"><button class="tm" data-k="std">КУДиР без НДС</button><button class="tm" data-k="nds">КУДиР с НДС</button></div></div>
 <a id="openData">Ваши книги</a>
 <a id="chgFolder">Перевезти данные</a>
 <div class="sep"></div>
 <div id="learnItem"><a id="learnLink">Обучусь на ваших книгах :)</a></div>
 <a id="cleanVer" title="Для каждого клиента оставить только самую свежую книгу">Почистить старые версии</a>
 <div class="sep"></div>
 <a id="chk">Проверить обновления</a>
 <span id="devLinks" style="display:none"><a id="openLog">Журнал</a><a id="openSvc">Служебная папка</a></span>
 <div class="push"></div>
 <div class="ver"><span id="where"></span><span id="ver"></span></div>
</aside>
<main>
<button class="icon" id="sbToggle" title="Меню">☰</button>
<h1>Книговод</h1>
<p class="tag">Всё работает на этом компьютере. Файлы никуда не отправляются.</p>
<div id="upd" class="card" style="display:none;border-color:var(--acc)"><b id="updTitle"></b><div id="updNotes" style="color:var(--muted);white-space:pre-wrap;margin:6px 0 10px"></div><button id="updBtn" class="main">Обновить</button> <span id="updMsg" style="color:var(--muted)"></span></div>

<div class="flow">
 <div class="card" id="kudirCard"><h2 class="t">1 · КУДиР</h2>
  <select id="kudir"></select>
  <div class="lv" id="lastVer"></div>
  <div id="newBox"><input type="text" id="newName" placeholder="Имя клиента" autocomplete="off"></div>
  <div class="zone" id="newZone"><span class="plus">+</span><b>Новая книга</b><span>или перетащите готовый КУДиР сюда</span><a id="addLib">выбрать файл</a></div>
  <input type="file" id="libFile" accept=".xlsx,.xlsm" style="display:none"></div>
 <div class="op">+</div>
 <div class="card" id="stmtCard"><h2 class="t">2 · Выписка</h2>
  <label class="drop" id="drop"><input type="file" id="pick" multiple accept=".pdf,application/pdf,.xlsx">
   <div><b>Перетащите выписки</b><br><span>PDF или Excel, можно несколько банков сразу. Справку ЕНС тоже сюда: программа узнает её сама</span></div></label>
  <div class="files" id="files"></div></div>
 <div class="op">=</div>
 <div class="card" id="bookCard"><h2 class="t">3 · Книга</h2>
  <div class="bi" id="bookInfo"></div>
  <div class="spin" id="spin"><i></i><span id="spinText">Читаю выписки…</span></div>
  <div id="status"><div id="badge"></div><div class="fname" id="fname"></div>
   <div class="btns" id="resBtns" style="display:none"><button class="main" id="openFile">Открыть</button><button class="sec" id="openDir">Показать в папке</button></div>
   <a id="showLog">Показать подробности</a><pre id="log" style="display:none"></pre></div>
  <button class="go" id="go" disabled>Заполнить книгу</button></div>
</div>

<div class="more" id="moreBtn"><button class="icon" tabindex="-1">≡</button><span>Дополнительные параметры</span></div>
<div class="opts" id="opts">
 <div class="w"><h3>Результат</h3>
  <label class="o"><input type="radio" name="wm" value="copy" checked><div>Новый файл с изменениями<small>исходная книга не меняется</small></div></label>
  <label class="o"><input type="radio" name="wm" value="inplace"><div>Изменять в самой книге</div></label></div>
 <div class="w"><h3>Добавить в книгу</h3>
  <label class="o"><input type="checkbox" id="razbBox"><div>Лист «Разбивка»<small>расходы и доходы по категориям</small></div></label>
  <label class="o"><input type="checkbox" id="vatBox"><div>Колонки НДС<small>для новой книги плательщика НДС · <a id="vatView">посмотреть шаблон</a></small></div></label></div>
</div>
</main></div>
<div id="chkMsg"></div>
<div id="ob"><div class="box"><div class="dots" id="obDots"></div><div id="obBody"></div><div class="nav" id="obNav"></div></div></div>
<div id="obTip" class="card" style="display:none"><div id="obTipBody"></div><div class="nav" id="obTipNav"></div></div>
<script>
const TOKEN="__TOKEN__"; const NEW="__new__"; const $=id=>document.getElementById(id);
let stmts=[],uid=0,lastFarmer="";
async function api(path,opt={}){opt.headers=Object.assign({"X-Token":TOKEN},opt.headers||{});return fetch(path,opt)}
async function jpost(path,obj){const r=await api(path,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify(obj||{})});return r.json()}
async function loadLib(select){
  const j=await (await api("/library")).json(); const sel=$("kudir"); const cur=select||sel.value;
  sel.innerHTML="";
  const add=(v,t)=>{const o=document.createElement("option");o.value=v;o.textContent=t;sel.appendChild(o)};
  const DT=/\s*\d{2}\.\d{2}\.\d{4}(\s*\(\d+\))?\s*$/, nm=f=>f.replace(/\.xlsx$/i,"").replace(DT,"").trim(), seen={};
  const add2=(v,t,k)=>{add(v,t); if(k) sel.lastChild.dataset.key=k};
  add("","Выберите клиента"); j.files.forEach(f=>{ const k=nm(f).toLowerCase(); if(seen[k]) return; seen[k]=1; add2(f,nm(f),k); }); add(NEW,"+ Новая книга");
  let want=[...sel.options].find(o=>o.value===cur);
  if(!want && cur && cur!==NEW){ const k=nm(cur).toLowerCase(); want=[...sel.options].find(o=>o.dataset.key===k); }
  if(want) sel.value=want.value; refresh();}
let lwFiles=[], lwMode="kudir";
function learnWindow(){ lwFiles=[]; lwMode="kudir"; $("ob").style.display="flex"; $("obTip").style.display="none"; $("obDots").innerHTML=""; lwRender(); }
function lwRender(msg){
  const opts=[...$("kudir").options].filter(o=>o.value&&o.value!==NEW).map(o=>`<option value="${esc(o.value)}">${esc(o.textContent)}</option>`).join("");
  $("obBody").innerHTML=`<h2>Обучусь на ваших книгах :)</h2>
  <p>Перетащите книги, на которых мне стоит поучиться. Я запомню организации и формулировки и дальше буду писать так же.</p>
  <label class="o"><input type="radio" name="lwm" value="kudir" ${lwMode==="kudir"?"checked":""}><div>Готовые КУДиР<small>любые ваши книги: за любые годы и по любым клиентам</small></div></label>
  <label class="o"><input type="radio" name="lwm" value="fixed" ${lwMode==="fixed"?"checked":""}><div>Книга, которую заполнил Книговод, а вы поправили<small>я сравню и пойму, что вы изменили. Выберите клиента этой книги:</small>
   <select id="lwClient" style="margin-top:6px"><option value="">— клиент —</option>${opts}</select></div></label>
  <div id="obDrop" style="margin-top:10px">Перетащить файлы сюда или нажать, чтобы выбрать</div><input type="file" id="lwPick" multiple accept=".xlsx,.xlsm" style="display:none">
  <div id="obFiles">${lwFiles.map(f=>"• "+esc(f.name)).join("<br>")}</div>
  <p id="obMsg" class="hint">${msg||""}</p>
  <a id="lwAll" style="cursor:pointer;color:var(--muted);font-size:14px;text-decoration:underline">или обучиться на всех книгах из папки «Ваши книги»</a>`;
  $("obNav").innerHTML=`<button class="sec" id="lwCancel">Отмена</button><button class="main" id="lwGo" style="flex:none;min-width:160px">Обучить</button>`;
  const drop=$("obDrop"); drop.onclick=()=>$("lwPick").click();
  const add=list=>{ for(const f of list) if(/\.xls[xm]$/i.test(f.name)&&!lwFiles.some(x=>x.name===f.name)) lwFiles.push(f); lwRender(); };
  $("lwPick").onchange=e=>add([...e.target.files]);
  for(const ev of ["dragenter","dragover"]) drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add("over")});
  for(const ev of ["dragleave","drop"]) drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove("over")});
  drop.addEventListener("drop",e=>add([...e.dataTransfer.files]));
  document.querySelectorAll("input[name=lwm]").forEach(r=>r.onchange=()=>{lwMode=r.value});
  $("lwCancel").onclick=()=>{$("ob").style.display="none"};
  $("lwAll").onclick=()=>lwRun("all"); $("lwGo").onclick=()=>lwRun(lwMode); }
async function lwPoll(j){ for(;;){ await new Promise(r=>setTimeout(r,1000)); const st=await (await api("/job?id="+j.job)).json(); if(st.state==="done") return st.result; } }
async function lwRun(mode){
  const client=$("lwClient")?$("lwClient").value:"";
  if(mode!=="all"&&!lwFiles.length){ lwRender("Добавьте хотя бы один файл."); return; }
  if(mode==="fixed"&&!client){ lwRender("Выберите клиента, чьё это книга."); return; }
  $("obBody").innerHTML=`<h2>Учусь…</h2><p>Читаю файлы и запоминаю. Это может занять минуту.</p>`; $("obNav").innerHTML="";
  let text="Готово.";
  try{
    if(mode==="fixed"){
      const ids=[]; for(const f of lwFiles){ const id="s"+Math.random().toString(36).slice(2,10); const r=await api("/upload/stmt",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name),"X-Id":id},body:f}); if(r.ok) ids.push(id); }
      const res=await lwPoll(await jpost("/run",{mode:"learn_draft",kudir:client,stmts:ids}));
      text=res.ok?"Посмотрела, что вы поменяли, и в следующий раз напишу так же.":(res.log||"Не получилось.");
    } else {
      const names=[]; if(mode==="kudir") for(const f of lwFiles){ const r=await api("/library/add",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name)},body:f}); const j=await r.json(); if(j.ok) names.push(j.name); }
      const res=await lwPoll(await jpost("/run",{mode:"learn_all",stmts:[],only:mode==="kudir"?names:undefined}));
      const m=(res.log||"").match(/Всего названий в памяти программы: (\d+)/);
      text=res.ok?(m?"Запомнено организаций: "+m[1]+".":"Запомнила всё, что нашла."):(res.log||"Не получилось.");
    }
  }catch(e){ text="Не получилось доучиться. Попробуйте ещё раз."; }
  loadLib(); $("obBody").innerHTML=`<h2>Готово</h2><p style="white-space:pre-line">${esc(text)}</p>`;
  $("obNav").innerHTML=`<span></span><button class="main" id="lwDone">Закрыть</button>`; $("lwDone").onclick=()=>{$("ob").style.display="none"}; }
function esc(t){ return String(t).replace(/[&<>]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;"}[c])); }
function bookHint(){
  const k=$("kudir").value, nameNew=$("newName").value.trim(), wm=document.querySelector("input[name=wm]:checked").value;
  if(!k) return "Выберите клиента или создайте новую книгу";
  if(k===NEW&&!nameNew) return "Впишите имя клиента";
  if(!stmts.length) return "Добавьте выписку";
  const d=new Date(), dd=String(d.getDate()).padStart(2,"0")+"."+String(d.getMonth()+1).padStart(2,"0")+"."+d.getFullYear();
  const base=k===NEW?nameNew:k.replace(/\.xlsx$/i,"").replace(/\s*\d{2}\.\d{2}\.\d{4}(\s*\(\d+\))?\s*$/,"").trim();
  if(wm==="inplace"&&k!==NEW) return "Изменения будут записаны прямо в книгу<br><b>"+esc(k)+"</b>";
  return "Будет создан файл<br><b>"+esc(wm==="inplace"?base+".xlsx":base+" "+dd+".xlsx")+"</b>";}
function refresh(){
  const k=$("kudir").value; $("newBox").style.display=k===NEW?"block":"none"; $("newZone").classList.toggle("on",k===NEW);
  $("lastVer").textContent=(k&&k!==NEW)?"Последняя версия: "+k:""; $("bookInfo").innerHTML="<div>"+bookHint()+"</div>";
  const ready=stmts.length>0 && (k && (k!==NEW || $("newName").value.trim()));
  $("go").disabled=!ready; $("go").textContent="Заполнить книгу";
  $("files").innerHTML=""; stmts.forEach(s=>{const d=document.createElement("div");d.className="file";
    d.innerHTML=`<span></span><small>${s.size}</small><button class="x" title="Убрать">×</button>`;d.querySelector("span").textContent=s.name;
    d.querySelector("button").onclick=()=>{resetResult();stmts=stmts.filter(x=>x!==s);api("/remove",{method:"POST",body:JSON.stringify({id:s.id})});refresh()};$("files").appendChild(d)});}
$("kudir").onchange=()=>{resetResult();refresh()}; $("newName").oninput=()=>{resetResult();refresh()};
document.querySelectorAll("input[name=wm]").forEach(r=>r.addEventListener("change",()=>{resetResult();refresh()}));
async function addStmt(f){
  const id="s"+Math.random().toString(36).slice(2,10)+(++uid); const r=await api("/upload/stmt",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name),"X-Id":id},body:f});
  if(r.ok){resetResult();stmts.push({id,name:f.name,size:(f.size/1024/1024).toFixed(1)+" МБ"});refresh()}}
async function addMany(list){for(const f of list) await addStmt(f)}
$("pick").addEventListener("change",async e=>{await addMany([...e.target.files]);e.target.value=""});
for(const ev of ["dragenter","dragover"]) $("drop").addEventListener(ev,e=>{e.preventDefault();$("drop").classList.add("over")});
for(const ev of ["dragleave","drop"]) $("drop").addEventListener(ev,e=>{e.preventDefault();$("drop").classList.remove("over")});
$("drop").addEventListener("drop",e=>addMany([...e.dataTransfer.files]));
$("cleanVer").onclick=async()=>{ const j=await jpost("/versions/scan",{}); const g=j.groups||[];
  if(!g.length){ $("chkMsg").textContent="Старых версий нет: у каждого клиента одна книга."; return; }
  const txt=g.map(x=>"Останется: "+x.keep+"\nУдалится: "+x.remove.join(", ")).join("\n\n");
  if(!(await askConfirm("Убрать старые версии?","Для каждого клиента остаётся самая свежая книга, остальные удаляются насовсем.\n\n"+txt,"Удалить","Отмена"))) return;
  const r=await jpost("/versions/clean",{}); $("chkMsg").textContent=r.ok?"Готово, удалено файлов: "+r.deleted:"Не всё удалось (возможно, файл открыт в Excel): "+(r.failed||[]).join(", "); loadLib(); };
$("addLib").onclick=e=>{e.stopPropagation();$("libFile").click()};
$("newZone").onclick=()=>{ $("kudir").value=NEW; resetResult(); refresh(); $("newName").focus(); };
async function addKudirFiles(list){ let last=null; for(const f of list){ if(!/\.xlsx$/i.test(f.name)) continue;
  const r=await api("/library/add",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name)},body:f}); const j=await r.json(); if(j.ok) last=j.name; else alert(j.error||"Не получилось добавить файл"); }
  if(last){ await loadLib(last); resetResult(); refresh(); } }
for(const ev of ["dragenter","dragover"]) $("newZone").addEventListener(ev,e=>{e.preventDefault();$("newZone").classList.add("over")});
for(const ev of ["dragleave","drop"]) $("newZone").addEventListener(ev,e=>{e.preventDefault();$("newZone").classList.remove("over")});
$("newZone").addEventListener("drop",e=>addKudirFiles([...e.dataTransfer.files]));
$("libFile").onchange=async e=>{const f=e.target.files[0]; if(!f)return;
  const r=await api("/library/add",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name)},body:f}); const j=await r.json();
  e.target.value=""; await loadLib(j.name); if(!j.ok) alert(j.error||"Не получилось добавить файл");};
function resetResult(){ $("status").style.display="none"; $("bookInfo").style.display="flex"; $("log").style.display="none"; $("showLog").textContent="Показать подробности"; }
$("showLog").onclick=()=>{ const on=$("log").style.display==="none"; $("log").style.display=on?"block":"none"; $("showLog").textContent=on?"Скрыть подробности":"Показать подробности"; };
function showResult(j){
  $("status").style.display="flex"; $("bookInfo").style.display="none"; $("log").textContent=j.log||"";
  const warn=/⚠|ИТОГИ НЕ СОВПАЛИ/.test(j.log||"");
  $("badge").innerHTML=!j.ok?'<span class="badge bad">Не получилось</span>':(warn?'<span class="badge warn">Готово, есть что проверить</span>':'<span class="badge ok">Готово</span>');
  $("fname").textContent=j.name||""; if(j.name) loadLib(j.name);
  $("resBtns").style.display=j.file?"flex":"none"; if(!j.ok) $("log").style.display="block";
  $("status").scrollIntoView({behavior:"smooth",block:"nearest"});}
async function run(mode){
  $("go").disabled=true; $("status").style.display="none"; $("bookInfo").style.display="none"; $("spin").style.display="flex";
  $("spinText").textContent=(mode==="learn"||mode==="learn_all"||mode==="learn_draft")?"Учусь…":"Читаю выписки, это может занять до пары минут…";
  const body={mode,kudir:$("kudir").value,newName:$("newName").value.trim(),vat:$("vatBox").checked,razb:$("razbBox").checked,wm:document.querySelector("input[name=wm]:checked").value,stmts:stmts.map(s=>s.id)}; lastFarmer=body;
  if(mode==="draft"){
    try{ const c=await jpost("/identity/check",body);
      if(c.problem && !(await askConfirm("Проверьте, та ли это выписка",c.problem+"\n\nВсё равно заполнить книгу?","Создать","Отмена"))){
        $("spin").style.display="none"; $("bookInfo").style.display="flex"; refresh(); return; }
    }catch(e){}
  }
  try{
    const j=await jpost("/run",body); if(!j.job){showResult(j);}
    else{ for(;;){ await new Promise(r=>setTimeout(r,1000)); let st; try{st=await (await api("/job?id="+j.job)).json()}catch(e){continue}
        if(st.state==="done"){showResult(st.result);break} } }
  }catch(e){showResult({ok:false,log:"Ошибка связи с программой: "+e.message+"\nПопробуйте ещё раз. Если повторится — откройте программу заново."})}
  $("spin").style.display="none"; refresh();}
document.querySelectorAll("input[name=wm]").forEach(r=>r.onchange=()=>jpost("/settings",{write_mode:r.value}));
$("go").onclick=()=>run("draft");
$("openFile").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"file"})});
window.addEventListener("focus",()=>loadLib());
$("openDir").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"dir"})});
$("openData").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"lib"})});
$("openSvc").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"service"})});
$("openLog").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"log"})});
$("chk").onclick=async()=>{$("chkMsg").textContent="Проверяю…";try{const j=await jpost("/update/check",{});
  if(j.available){$("chkMsg").textContent="Есть новая версия "+j.version+" — кнопка «Обновить» вверху.";$("upd").style.display="block";$("updTitle").textContent="Вышла новая версия "+j.version+" (у вас "+j.current+")";$("updNotes").textContent=j.notes||"";window.scrollTo(0,0);}
  else $("chkMsg").textContent="У вас последняя версия ("+j.current+").";}catch(e){$("chkMsg").textContent="Не удалось проверить: нет интернета?";}};
$("where").textContent="__OUT__"; $("where").title="Ваши книги: __OUT__";
async function updCheck(){try{const j=await (await api("/update/status")).json(); $("ver").textContent="Версия "+j.current;
  if(j.available){$("upd").style.display="block";$("updTitle").textContent="Вышла новая версия "+j.version+" (у вас "+j.current+")";$("updNotes").textContent=j.notes||"";}}catch(e){}}
$("updBtn").onclick=async()=>{$("updBtn").disabled=true;$("updMsg").textContent="Обновляю, программа сама перезапустится…";
  try{const j=await jpost("/update/install",{}); if(!j.ok){$("updMsg").textContent=j.error||"Не получилось";$("updBtn").disabled=false;}
  else{$("updMsg").textContent="Готово, перезапускаюсь…"; setTimeout(()=>{document.body.innerHTML="<main><h1>Обновлено</h1><p class='sub'>Программа перезапускается. Если окно не появилось за 10 секунд — откройте программу снова.</p></main>"},800);}}catch(e){}};
updCheck(); setTimeout(updCheck,8000); setInterval(updCheck,600000); window.addEventListener("focus",updCheck);

// ---------- знакомство (показывается один раз) ----------
const OB_TIPS=[
 ["#kudirCard","Клиент уже есть: выберите его в списке. Клиента нет? Перетащите его КУДиР сюда или нажмите «Новая книга», и Книговод заведёт книгу по нашему шаблону."],
 ["#stmtCard","Сюда перетаскиваются выписки банков (PDF или Excel) и справка ЕНС. Можно сразу несколько, из разных банков."],
 ["#bookCard","Когда есть КУДиР и выписка, нажмите «Заполнить книгу». Ячейки, которые стоит проверить, будут подсвечены, а причина написана справа от таблицы."],
 ["#moreBtn","Здесь «Дополнительные параметры»: куда записывать результат (в новый файл или в саму книгу), лист «Разбивка» и колонки НДС для новой книги."],
 ["#learnItem","Здесь можно научить Книговод на ваших книгах: готовых КУДиР или тех, что вы поправили руками. Он запомнит организации и формулировки и дальше будет писать так же."],
 ["#sidebar","Меню слева: обучение, шаблоны для скачивания, ваши книги, перенос данных, чистка старых версий и проверка обновлений. Его можно свернуть кнопкой ☰."]];
let obAdded=[], obStep=0, obFiles=[], obTip=0, obFolder="", obOnlyFolder=false, obFolderMsg="";
let obChoice="";
function obDots(n,on){ $("obDots").innerHTML=Array.from({length:n},(_,i)=>`<i class="${i<=on?"on":""}"></i>`).join("") }
function obShow(){ $("ob").style.display="flex"; $("obTip").style.display="none"; document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl")); obRender(); }
function obRender(){
  if(obStep===3){ obTemplateRender(); return; }
  const B=$("obBody"),N=$("obNav"); obDots(obOnlyFolder?1:4,obOnlyFolder?0:(obStep===5?3:obStep));
  if(obStep===0){
    B.innerHTML=`<h2>Добро пожаловать в Книговод</h2>
    <div style="display:flex;align-items:center;justify-content:center;gap:10px;margin:14px 0 8px;font-weight:600"><span class="pill">КУДиР</span><span style="color:var(--muted);font-size:22px">+</span><span class="pill">Выписка</span><span style="color:var(--muted);font-size:22px">=</span><span class="pill on">Книга</span></div>
    <p style="text-align:center">Добавили КУДиР клиента и выписку банка, нажали кнопку, и книга заполнена: платежи разложены по строкам, а то, что стоит проверить, подсвечено.</p>
    <p><b>Всё работает только на этом компьютере.</b> Ваши файлы никуда не отправляются.</p>
    <p style="color:var(--muted)">Знакомство займёт пару минут. Его можно пройти ещё раз в меню слева («Обучение»).</p>`;
    N.innerHTML=`<span></span><button class="main" id="obNext">Дальше</button>`; $("obNext").onclick=()=>{obStep=1;obRender()};
  } else if(obStep===1){
    B.innerHTML=`<h2>Где хранить ваши файлы?</h2><p>Здесь Книговод будет хранить ваши книги (КУДиР) всех клиентов, одним списком. Можно оставить предложенное место или выбрать своё, например папку, которая копируется в облако или на диск бухгалтерии.</p><div id="obPath" style="background:var(--bg);border:1px solid var(--line);border-radius:10px;padding:10px 12px;word-break:break-all;margin-top:10px"></div><p class="hint" id="obFolderMsg">${obFolderMsg}</p>`;
    $("obPath").textContent=obFolder;
    N.innerHTML=`<button class="sec" id="obChange">Выбрать другую…</button><button class="main" id="obFolderOk">${obOnlyFolder?"Готово":"Дальше"}</button>`;
    $("obChange").onclick=async()=>{ const j=await (await api("/folder/pick",{method:"POST"})).json(); if(!j.path) return;
      const p=j.path.replace(/[\\/]+$/,""), sep=/\\/.test(p)?"\\":"/", last=p.split(/[\\/]/).pop();
      obFolder=(["книги","книговод"].includes(last.toLowerCase()))?p:p+sep+"Книги"; obFolderMsg="";
      if(obOnlyFolder){ $("obFolderOk").click(); } else obRender(); };
    $("obFolderOk").onclick=async()=>{ $("obFolderOk").disabled=true; const j=await jpost("/folder/set",{path:obFolder});
      if(!j.ok){ obFolderMsg=j.error||"Не получилось."; obRender(); return; }
      obFolder=j.path; loadLib(); $("where").textContent=j.path; if(obOnlyFolder){ $("ob").style.display="none"; $("chkMsg").textContent="Папка изменена: "+j.path+(j.moved?" (перенесено файлов: "+j.moved+")":""); } else {obStep=2;obRender();} };
  } else if(obStep===2){
    B.innerHTML=`<h2>Как делать ваши книги?</h2><p>Книговод может заполнять КУДиР в вашем оформлении или в нашем. Выберите, как удобнее.</p>
    <button class="choice" id="chOwn"><b>Как у меня</b>Покажите свои готовые КУДиР: Книговод запомнит оформление и организации и будет делать новые книги так же.</button>
    <button class="choice" id="chOur"><b>В оформлении Книговода</b>Стандартный КУДиР со всеми проверками. Дальше коротко покажем, как он устроен, на примере с операциями.</button>
    <p class="hint">Если выберете наше оформление, дальше проведём обучение, как устроен наш шаблон. Если останетесь на своём, отдельного обучения по нашему шаблону не будет.</p>`;
    N.innerHTML=`<button class="sec" id="chDl">Скачать шаблон</button><span style="color:var(--muted);font-size:13px">Пустой шаблон сохраним в «Загрузки» и покажем в папке</span>`;
    $("chDl").onclick=async()=>{ const j=await jpost("/template/download",{kind:"std"}); $("chDl").textContent=j.ok?"Сохранено в «Загрузки»":"Не получилось" };
    $("chOwn").onclick=()=>{obChoice="own";obStep=5;obRender()};
    $("chOur").onclick=async()=>{obChoice="our"; try{await jpost("/template/reset",{})}catch(e){} obBookStep()};
  } else {
    B.innerHTML=`<h2>Научим Книговод вашему стилю</h2><p>Перетащите сюда <b>все ваши готовые КУДиР</b> (Excel), за любые годы и по любым клиентам. Чем больше, тем точнее Книговод запомнит организации и формулировки.</p><div id="obDrop"><b>Перетащить файлы сюда</b> или нажать, чтобы выбрать<input type="file" id="obPick" multiple accept=".xlsx,.xlsm" style="display:none"></div><div id="obFiles"></div><p class="hint" id="obMsg"></p>`;
    N.innerHTML=`<a id="obSkip" style="cursor:pointer;color:var(--muted)">Пропустить, сделаю позже</a><button class="main" id="obGo" disabled>Обучить</button>`;
    const drop=$("obDrop"); drop.onclick=()=>$("obPick").click();
    $("obPick").onchange=e=>{obAdd([...e.target.files]);e.target.value=""};
    for(const ev of ["dragenter","dragover"]) drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add("over")});
    for(const ev of ["dragleave","drop"]) drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove("over")});
    drop.addEventListener("drop",e=>obAdd([...e.dataTransfer.files]));
    $("obSkip").onclick=obStartTour; $("obGo").onclick=obLearn; obList();
  }
}
function obList(){ if(!$("obFiles"))return; $("obFiles").innerHTML=obFiles.map(f=>"• "+f.name.replace(/</g,"&lt;")).join("<br>"); $("obGo").disabled=!obFiles.length; }
function obAdd(list){ for(const f of list){ if(/\.xls[xm]$/i.test(f.name)&&!obFiles.some(x=>x.name===f.name)) obFiles.push(f); } obList(); }
async function obLearn(){
  $("obBody").innerHTML=`<h2>Учусь на ваших КУДиР…</h2><p>Читаю файлы и запоминаю организации и формулировки. Это может занять минуту.</p><p id="obMsg" class="hint"></p>`;
  $("obNav").innerHTML="";
  let done=0; obAdded=[];
  for(const f of obFiles){ try{ const r=await api("/library/add",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name)},body:f}); const j=await r.json(); if(j.ok){ done++; obAdded.push(j.name); } }catch(e){} }
  let msg="";
  try{
    const j=await jpost("/run",{mode:"learn_all",stmts:[],only:obAdded});
    for(;;){ await new Promise(r=>setTimeout(r,1000)); const st=await (await api("/job?id="+j.job)).json();
      if(st.state==="done"){ const m=(st.result.log||"").match(/Всего названий в памяти программы: (\d+)/);
        msg=`Изучено КУДиР: ${done}`+(m?`, запомнено организаций: ${m[1]}`:"")+". Они же появились в списке клиентов."; break; } }
  }catch(e){ msg="Не получилось доучиться. Это можно сделать позже: «Обучусь на ваших книгах» в меню слева."; }
  loadLib();
  $("obBody").innerHTML=`<h2>Готово</h2><p>${msg}</p>`;
  $("obNav").innerHTML=`<span></span><button class="main" id="obAfter">Дальше</button>`; $("obAfter").onclick=()=>{ $("obAfter").disabled=true; obTemplateStart(false); };
}
let obTpl={};
async function obTemplateStart(manual){
  obStep=3; let j;
  try{ j=await jpost("/template/check",{files:manual?[]:obAdded}); }catch(e){ if(!manual) obStartTour(); return; }
  const bad=(j.results||[]).filter(r=>r.status==="bad"), diff=(j.results||[]).filter(r=>r.status==="differs");
  obTpl={cand:j.candidate,bad,diff,total:(j.results||[]).length,custom:j.custom,phase:"ask",preview:null,error:""};
  if(obTpl.cand && !manual){ obTpl.phase="making"; obShow(); obTplMake({file:obTpl.cand}); return; }     // человек уже выбрал «как у меня»: просто делаем образец
  if(!obTpl.cand){
    if(!bad.length && !manual){ obStartTour(); return; }                 // всё совпало с нашим шаблоном: человеку ничего показывать не надо
    obTpl.phase="info"; }
  obShow(); }
function obPrev(p){ if(!p) return ""; const e=x=>String(x||"").replace(/</g,"&lt;");
  const rows=p.row.map((v,i)=>[((p.head[0][i]||"")+" "+(p.head[1][i]||"")).replace(/\s+/g," ").trim(),v]).filter(r=>r[0]||r[1]);
  return `<div style="overflow:auto;max-height:230px;margin-top:8px;border:1px solid var(--line);border-radius:8px"><table style="border-collapse:collapse;width:100%;font-size:13px"><tr><th style="text-align:left;padding:4px 8px;background:var(--bg)">Колонка в шаблоне</th><th style="text-align:left;padding:4px 8px;background:var(--bg)">Тестовая строка</th></tr>`
   +rows.map(r=>`<tr><td style="border-top:1px solid var(--line);padding:4px 8px">${e(r[0])}</td><td style="border-top:1px solid var(--line);padding:4px 8px">${e(r[1])}</td></tr>`).join("")+`</table></div>`; }
const AI_TEXT="Вот мой файл КУДиР (ЕСХН). Сделай из него пустой шаблон: оставь листы «1 полугодие» и «2 полугодие» со всем оформлением, шапкой, формулами итогов, удали все строки с операциями (оставь 10 пустых строк с формулами нумерации и суммы), очисти титульный лист от моих данных. Верни файл Excel.";
function obTemplateRender(){
  const B=$("obBody"),N=$("obNav"),t=obTpl; obDots(4,3);
  const bads=t.bad.map(b=>b.file.replace(/</g,"&lt;")+" ("+b.problem.replace(/</g,"&lt;")+")").join("; ");
  const badTxt=t.bad.length?`<p class="hint">Эти файлы не похожи на КУДиР для ЕСХН, я их пропустил: ${bads}.</p>`:"";
  if(t.phase==="making"){
    B.innerHTML=`<h2>Подгоняю шаблон под ваши книги…</h2><p id="obTplMsg" class="hint">Делаю образец и проверяю его тестовой строкой.</p>`; N.innerHTML="";
  } else if(t.phase==="info"){
    B.innerHTML=`<h2>Шаблон КУДиР</h2><p>${t.bad.length?"Эти файлы не похожи на КУДиР для ЕСХН, поэтому образец по ним не сделать: "+bads+". Книговод пока работает только с формой КУДиР для ЕСХН.":"Понял: ваши КУДиР устроены так же, как наш образец. Новые КУДиР буду делать по нему."}</p><p class="hint">Если хотите свой образец, очистите один КУДиР от операций и перетащите его сюда.</p>`;
    N.innerHTML=`<a id="obTplOwn" style="cursor:pointer;color:var(--muted)">Сделать образец вручную</a><button class="main" id="obTplOk">Понятно</button>`;
    $("obTplOk").onclick=obStartTour; $("obTplOwn").onclick=()=>{t.phase="no";obTemplateRender()};
  } else if(t.phase==="ask"){
    B.innerHTML=`<h2>Понял, как устроены ваши КУДиР</h2><p>Вы оформляете КУДиР немного по-своему. Когда вы заведёте нового клиента, Книговод сделает ему КУДиР <b>по вашему образцу</b>, чтобы всё выглядело привычно.</p><p>Образец я возьму из «${(t.cand||"").replace(/</g,"&lt;")}». Туда попадёт только оформление (колонки, шапка, итоги), без операций и без чьих-либо личных данных.</p>${badTxt}<p class="hint" id="obTplMsg">${t.error||""}</p>`;
    N.innerHTML=`<span><a id="obTplEx" style="cursor:pointer;color:var(--muted)">Посмотреть наш стандартный пример</a><br><a id="obTplSkip" style="cursor:pointer;color:var(--muted)">Лучше использовать стандартный</a></span><button class="main" id="obTplMake">Хорошо, делать по-моему</button>`;
    $("obTplSkip").onclick=async()=>{ await jpost("/template/reset",{}); obStartTour(); };
    $("obTplEx").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"example"})});
    $("obTplMake").onclick=()=>obTplMake({file:t.cand});
  } else if(t.phase==="done"){
    B.innerHTML=`<h2>Готово</h2><p>Будущие книги будут выполняться по этому шаблону!</p>`;
    N.innerHTML=`<span></span><button class="main" id="obTplOk">Круто!</button>`; $("obTplOk").onclick=obStartTour;
  } else {
    B.innerHTML=`<h2>Сделаем образец вручную</h2><p>${t.error?"Автоматически не получилось: "+t.error.replace(/</g,"&lt;"):"Образец можно подготовить самому."}</p><p><b>Способ 1 (надёжнее).</b> Откройте любой свой КУДиР в Excel, удалите все строки с операциями (шапку, итоги и формулы оставьте) и сохраните как новый файл. Потом перетащите этот файл сюда.</p><div id="obDrop" style="margin-top:8px"><b>Перетащить очищенный КУДиР сюда</b> или нажать<input type="file" id="obTplFile" accept=".xlsx" style="display:none"></div><p class="hint" id="obTplMsg"></p><p style="margin-top:12px"><b>Способ 2.</b> Если очистить вручную сложно, можно попросить ИИ-помощника. <b>Внимание:</b> тогда ваш файл уйдёт стороннему сервису. Книговод сам этого не делает, это ваше решение и ваша ответственность за данные клиента. Вот готовый текст запроса:</p><textarea id="obAI" readonly style="width:100%;height:90px;font-size:12px">${AI_TEXT}</textarea>`;
    N.innerHTML=`<a id="obTplSkip" style="cursor:pointer;color:var(--muted)">Оставить стандартный</a><span></span>`;
    $("obTplSkip").onclick=async()=>{ await jpost("/template/reset",{}); obStartTour(); }; const d=$("obDrop"); d.style.cssText="border:2px dashed var(--line);border-radius:12px;padding:16px;text-align:center;cursor:pointer;color:var(--muted)";
    d.onclick=()=>$("obTplFile").click();
    const up=async f=>{ if(!f) return; $("obTplMsg").textContent="Проверяю файл…"; const r=await api("/template/upload",{method:"POST",body:f}); const j=await r.json();
      if(!j.ok){ t.error=j.error; obTemplateRender(); return; } await jpost("/template/accept",{}); t.phase="done"; obTemplateRender(); };
    $("obTplFile").onchange=e=>up(e.target.files[0]);
    for(const ev of ["dragenter","dragover"]) d.addEventListener(ev,e=>{e.preventDefault()});
    d.addEventListener("drop",e=>{e.preventDefault(); up(e.dataTransfer.files[0])});
  }
}
async function obTplMake(req){ $("obTplMsg").textContent="Делаю образец и проверяю его…"; $("obTplMake")&&($("obTplMake").disabled=true);
  const j=await jpost("/template/make",req); if(!j.ok){ obTpl.error=j.error; obTpl.phase="no"; obTemplateRender(); return; }
  await jpost("/template/accept",{}); obTpl.error=""; obTpl.phase="done"; obTemplateRender(); }
function askConfirm(title,text,yes,no){ return new Promise(res=>{
  $("ob").style.display="flex"; $("obTip").style.display="none"; $("obDots").innerHTML="";
  $("obBody").innerHTML=`<h2>${title}</h2><p style="white-space:pre-line;max-height:50vh;overflow:auto">${text.replace(/</g,"&lt;")}</p>`;
  $("obNav").innerHTML=`<button class="sec" id="askNo">${no}</button><button class="main" id="askYes">${yes}</button>`;
  $("askYes").onclick=()=>{$("ob").style.display="none";res(true)}; $("askNo").onclick=()=>{$("ob").style.display="none";res(false)}; }); }
function obStartTour(){ if(obChoice==="own") obTour(); else obBookStep(); }
function obBookStep(){
  $("ob").style.display="flex"; $("obTip").style.display="none"; obDots(4,3);
  $("obBody").innerHTML=`<h2>Из чего состоит книга</h2>
  <ul style="margin:8px 0 10px 18px;padding:0;line-height:1.55">
   <li><b>Титульный лист</b>: данные налогоплательщика, заполняете сами.</li>
   <li><b>1 и 2 полугодие</b>: сама книга, одна операция в одной строке. Что стоит проверить, подсвечено, причина справа.</li>
   <li><b>Разбивка</b>: расходы и доходы по категориям. По желанию, включается в «Дополнительных параметрах».</li>
   <li><b>ЕНС</b>: для тех, у кого есть работники, учёт оплаченных страховых взносов.</li></ul>
  <p>Откройте шаблон с примерами операций и посмотрите, как выглядит готовая книга.</p>`;
  $("obNav").innerHTML=`<button class="main" id="obEx" style="flex:none;min-width:0">Открыть шаблон с примерами</button><button class="sec" id="obBookNext">Дальше</button>`;
  $("obEx").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"example"})});
  $("obBookNext").onclick=obTour; }
function obTour(){ $("ob").style.display="none"; obTip=0; obTipShow(); }
function obTipShow(){
  document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl"));
  const [sel,txt]=OB_TIPS[obTip]; if(sel==="#moreBtn") $("opts").classList.add("open"); else $("opts").classList.remove("open"); if(sel==="#learnItem"||sel==="#sidebar") document.body.classList.remove("sb-closed"); const el=document.querySelector(sel); if(el){el.classList.add("hl"); el.scrollIntoView({block:"center",behavior:"smooth"});}
  $("obTip").style.bottom=sel==="#moreBtn"?"auto":"24px"; $("obTip").style.top=sel==="#moreBtn"?"20px":"auto";
  $("obTip").style.display="block"; $("obTipBody").innerHTML=`<b>${obTip+1} из ${OB_TIPS.length}.</b> ${txt}`;
  const last=obTip===OB_TIPS.length-1;
  $("obTipNav").innerHTML=`<a id="obTipSkip" style="cursor:pointer;color:var(--muted)">Закрыть</a><span>${obTip?'<button class="sec" id="obTipBack">Назад</button> ':''}<button class="main" id="obTipNext">${last?"Готово":"Дальше"}</button></span>`;
  $("obTipSkip").onclick=obFinish; if(obTip) $("obTipBack").onclick=()=>{obTip--;obTipShow()};
  $("obTipNext").onclick=()=>{ if(last) obEnd(); else {obTip++;obTipShow()} };
}
function obEnd(){ $("obTip").style.display="none"; document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl")); $("opts").classList.remove("open"); window.scrollTo(0,0);
  $("ob").style.display="flex"; $("obDots").innerHTML=""; $("obBody").innerHTML=`<h2>Всё готово. Приятной работы!</h2><p>Выберите клиента, перетащите его выписку и нажмите «Заполнить книгу».</p><p class="hint">Обучение всегда можно пройти ещё раз: меню слева, «Обучение».</p>`;
  $("obNav").innerHTML=`<span></span><button class="main" id="obEndBtn">Начать работу</button>`; $("obEndBtn").onclick=async()=>{ $("ob").style.display="none"; await obFinish(); }; }
async function obFinish(){ $("obTip").style.display="none"; document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl")); window.scrollTo(0,0); try{await jpost("/settings",{onboarded:true})}catch(e){} }
$("vatView").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"template_nds"})});
$("tplLink").onclick=()=>$("tplMenu").classList.toggle("open");
$("learnLink").onclick=()=>learnWindow();
$("sbToggle").onclick=()=>{ const c=document.body.classList.toggle("sb-closed"); try{localStorage.setItem("sbClosed",c?"1":"")}catch(e){} };
try{ if(localStorage.getItem("sbClosed")) document.body.classList.add("sb-closed"); }catch(e){}
$("moreBtn").onclick=()=>$("opts").classList.toggle("open");
$("chkMsg").dataset.t=""; new MutationObserver(()=>{ clearTimeout(window.__tm); if($("chkMsg").textContent) window.__tm=setTimeout(()=>{$("chkMsg").textContent=""},7000); }).observe($("chkMsg"),{childList:true,characterData:true,subtree:true});
document.querySelectorAll("#tplMenu .tm").forEach(b=>b.onclick=async()=>{ $("tplMenu").classList.remove("open"); $("chkMsg").textContent="Сохраняю шаблон…";
  try{ const j=await jpost("/template/download",{kind:b.dataset.k}); $("chkMsg").textContent=j.ok?"Шаблон сохранён в «Загрузки»: "+j.name:"Не получилось сохранить шаблон."; }catch(e){ $("chkMsg").textContent="Не получилось сохранить шаблон."; } });
$("tour").onclick=()=>{obChoice="";obStep=0;obFiles=[];obOnlyFolder=false;obShow()};
(async()=>{ try{ const st=await (await api("/settings")).json(); if(st.dev){$("devLinks").style.display="contents"};
  if(st.write_mode==="inplace") document.querySelector("input[name=wm][value=inplace]").checked=true;
  const fi=st.folder_info||{}; obFolder=fi.chosen?fi.path:fi.default;
  if(!st.onboarded){ obOnlyFolder=false; obStep=0; obShow(); }
  else if(fi.chosen&&!fi.ok){ obOnlyFolder=true; obStep=1; obFolderMsg="Прежняя папка недоступна (возможно, не подключён диск). Выберите, где хранить файлы."; obShow(); } }catch(e){} })();
$("chgFolder").onclick=async()=>{ const st=await (await api("/settings")).json(); const fi=st.folder_info||{}; obFolder=fi.path; obOnlyFolder=true; obStep=1; obFolderMsg="Файлы из прежней папки переедут в новую."; obShow(); };
let verClicks=0; $("ver").onclick=async()=>{ if(++verClicks>=5){ verClicks=0; const on=$("devLinks").style.display==="none"; $("devLinks").style.display=on?"contents":"none"; try{await jpost("/settings",{dev:on})}catch(e){} } };
window.addEventListener("pagehide",()=>{navigator.sendBeacon("/bye?t="+TOKEN)});
setInterval(()=>api("/ping").catch(()=>{}),4000); api("/ping").catch(()=>{}); loadLib();
</script></body></html>"""


class Handler(http.server.BaseHTTPRequestHandler):
    server_version = "KudirLocal"
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):          # тишина в консоли
        pass

    # --- защита: только с этого компьютера и только со своим кодом ---
    def _ok(self):
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost")

    def _authed(self):
        q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        return self._ok() and (self.headers.get("X-Token") == TOKEN or q.get("t", [""])[0] == TOKEN)

    def _send(self, code, body=b"", ctype="application/json; charset=utf-8"):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_body(self):
        """Тело запроса читается один раз и запоминается: даже если обработчик его не читал, соединение не «ломается» для следующего запроса."""
        if getattr(self, "_body", None) is None:
            n = int(self.headers.get("Content-Length") or 0)
            if n > 400 * 1024 * 1024:
                raise ValueError("файл слишком большой")
            self._body = self.rfile.read(n) if n else b""
        return self._body

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path == "/" and self._ok():
            html = PAGE.replace("__TOKEN__", TOKEN).replace("__OUT__", str(LIB_DIR).replace("\\", "\\\\"))
            return self._send(200, html, "text/html; charset=utf-8")
        if not self._authed():
            return self._send(403, {"error": "forbidden"})
        if path == "/ping":
            STATE["last_ping"], STATE["seen"], STATE["bye_at"] = time.time(), True, None
            return self._send(200, {"ok": True})
        if path == "/settings":
            return self._send(200, dict(load_settings(), folder_info=folder_state()))
        if path == "/update/status":
            if not UPD["info"] and time.time() - UPD["checked"] > 300:     # не ждём 4 часа: проверяем, если давно не спрашивали
                UPD["checked"] = time.time()
                UPD["info"] = updater.check()
            i = UPD["info"]
            return self._send(200, {"current": updater.VERSION, "available": bool(i), "version": (i or {}).get("version"), "notes": (i or {}).get("notes", "")})
        if path == "/library":
            return self._send(200, {"files": library()})
        if path == "/job":
            jid = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query).get("id", [""])[0]
            return self._send(200, JOBS.get(jid, {"state": "done", "result": {"ok": False, "log": "Задача не найдена — повторите."}}))
        self._send(404, {"error": "not found"})

    def do_POST(self):
        self._body = None
        if not self._authed():
            self.close_connection = True
            return self._send(403, {"error": "forbidden"})
        path = urllib.parse.urlparse(self.path).path
        try:
            self._read_body()
            if path == "/bye":                     # вкладку закрыли или обновили: подождём пару секунд, вдруг она вернётся
                STATE["bye_at"] = time.time() + 12
                return self._send(200, {"ok": True})
            if path == "/upload/stmt":
                name = urllib.parse.unquote(self.headers.get("X-Filename", "выписка.pdf"))
                sid = re.sub(r"\W", "", self.headers.get("X-Id", "s0"))
                d = WORK / sid
                d.mkdir(exist_ok=True)
                (d / (safe_name(Path(name).stem, "выписка", 80) + (Path(name).suffix.lower() or ".pdf"))).write_bytes(self._read_body())
                return self._send(200, {"ok": True})
            if path == "/remove":
                sid = re.sub(r"\W", "", json.loads(self._read_body() or b"{}").get("id", ""))
                if sid:
                    shutil.rmtree(WORK / sid, ignore_errors=True)
                return self._send(200, {"ok": True})
            if path == "/library/add":
                name = safe_name(Path(urllib.parse.unquote(self.headers.get("X-Filename", "КУДиР.xlsx"))).stem, "КУДиР", 80) + ".xlsx"
                data = self._read_body()
                if data[:2] != b"PK":
                    return self._send(200, {"ok": False, "error": "Это не файл Excel (.xlsx)."})
                target = unique_path(LIB_DIR / name)
                name = target.name
                try:
                    target.write_bytes(data)
                except PermissionError:
                    return self._send(200, {"ok": False, "error": f"Не могу сохранить файл «{name}»: он, скорее всего, открыт в Excel. Закройте его и повторите."})
                return self._send(200, {"ok": True, "name": name})
            if path == "/versions/scan":
                self._read_body()
                return self._send(200, {"groups": old_versions()})
            if path == "/versions/clean":
                self._read_body()
                n, bad = 0, []
                for g in old_versions():                            # удаляем только то, что программа сама признала старыми версиями
                    for name in g["remove"]:
                        try:
                            (LIB_DIR / name).unlink()
                            n += 1
                        except OSError:
                            bad.append(name)
                return self._send(200, {"ok": not bad, "deleted": n, "failed": bad})
            if path == "/run":
                return self._send(200, self._start(json.loads(self._read_body() or b"{}")))
            if path == "/open":
                what = json.loads(self._read_body() or b"{}").get("what")
                target = STATE.get("last_file")
                if what == "data":
                    open_path(LIB_DIR)
                elif what == "service":
                    open_path(DATA)
                elif what == "template":
                    open_path(DATA / "kudir_template.xlsx")
                elif what == "template_nds":
                    src = DATA / "kudir_template_nds.xlsx"
                    if not src.exists():
                        src = core.DATA_BUNDLED / "kudir_template_nds.xlsx"
                    dst = WORK / "Шаблон КУДиР с НДС.xlsx"
                    shutil.copy(src, dst)
                    open_path(dst)
                elif what == "example":
                    ex = WORK / "Пример КУДиР.xlsx"
                    err = core.make_example(ex)
                    if err:
                        shutil.copy(core.DATA_BUNDLED / "kudir_template.xlsx", ex)
                    open_path(ex)
                elif what == "log":
                    open_path(LOG_FILE if LOG_FILE.exists() else DATA)
                elif what == "dir" and target and Path(target).exists():
                    reveal_path(target)
                else:
                    open_path(target if what == "file" and target else LIB_DIR)
                return self._send(200, {"ok": True})
            if path == "/settings":
                return self._send(200, save_settings(json.loads(self._read_body() or b"{}")))
            if path == "/template/check":
                only = [Path(n).name for n in (json.loads(self._read_body() or b"{}").get("files") or [])]
                names = [n for n in (only if only else library()) if (LIB_DIR / n).exists()]
                with RUN_LOCK:
                    res = core.compare_with_standard([str(LIB_DIR / n) for n in names])
                diff = [r for r in res if r["status"] == "differs"]
                groups = {}
                for r in diff:
                    groups.setdefault(r["sigkey"], []).append(r["file"])
                cand = None
                if groups:
                    best = max(groups.values(), key=len)
                    cand = max(best, key=lambda n: (LIB_DIR / n).stat().st_mtime)
                for r in res:
                    r.pop("sigkey", None)
                return self._send(200, {"results": res, "candidate": cand, "custom": (DATA / "template.custom").exists()})
            if path in ("/template/upload", "/template/make"):
                if path == "/template/upload":
                    data = self._read_body()
                    if data[:2] != b"PK":
                        return self._send(200, {"ok": False, "error": "Это не файл Excel (.xlsx)."})
                    src = WORK / "tpl_upload.xlsx"
                    src.write_bytes(data)
                else:
                    name = Path(json.loads(self._read_body() or b"{}").get("file", "")).name
                    src = LIB_DIR / name
                    if not src.exists():
                        return self._send(200, {"ok": False, "error": "Не нашла этот КУДиР в списке."})
                dst = WORK / "tpl_new.xlsx"
                with RUN_LOCK:
                    err = core.make_template(str(src), str(dst))
                    prev = None
                    if not err:
                        err, prev = core.template_selftest(dst)
                if err:
                    dst.unlink(missing_ok=True)
                    return self._send(200, {"ok": False, "error": err})
                return self._send(200, {"ok": True, "preview": prev})
            if path == "/template/accept":
                self._read_body()
                dst = WORK / "tpl_new.xlsx"
                if not dst.exists():
                    return self._send(200, {"ok": False, "error": "Шаблон не готов."})
                std = DATA / "kudir_template_standard.xlsx"
                if not (DATA / "template.custom").exists() and (DATA / "kudir_template.xlsx").exists() and not std.exists():
                    shutil.copy(DATA / "kudir_template.xlsx", std)
                shutil.copy(dst, DATA / "kudir_template.xlsx")
                (DATA / "template.custom").write_text("1", encoding="utf-8")
                return self._send(200, {"ok": True})
            if path == "/template/download":
                kind = json.loads(self._read_body() or b"{}").get("kind")
                try:
                    dst = download_template("nds" if kind == "nds" else "std")
                except Exception as e:  # noqa: BLE001
                    return self._send(200, {"ok": False, "error": str(e)})
                return self._send(200, {"ok": True, "name": dst.name})
            if path == "/template/reset":
                self._read_body()
                if (DATA / "template.custom").exists() and (DATA / "kudir_template.xlsx").exists():
                    shutil.copy(DATA / "kudir_template.xlsx", DATA / "kudir_template_custom_backup.xlsx")   # свой образец не стираем, а прячем про запас
                shutil.copy(core.DATA_BUNDLED / "kudir_template.xlsx", DATA / "kudir_template.xlsx")
                (DATA / "template.custom").unlink(missing_ok=True)
                return self._send(200, {"ok": True})
            if path == "/identity/check":
                req = json.loads(self._read_body() or b"{}")
                files = []
                for sid in [re.sub(r"\W", "", x) for x in req.get("stmts", [])]:
                    files += sorted(p for p in (WORK / sid).glob("*") if p.is_file() and p.suffix.lower() in (".pdf", ".xlsx", ".xlsm") and not (p.suffix.lower() == ".pdf" and is_spravka(p)))
                kud = req.get("kudir") or ""
                kpath = LIB_DIR / Path(kud).name if kud and kud != "__new__" else None
                if kpath is not None and not kpath.exists():
                    kpath = None
                farmer = safe_name(req.get("newName"), "", 60) if kud == "__new__" else ""
                try:
                    problem = core.identity_problem([str(f) for f in files], str(kpath) if kpath else None, farmer)
                except Exception:  # noqa: BLE001
                    problem = None                       # проверка не должна мешать работе
                return self._send(200, {"problem": problem})
            if path == "/folder/pick":
                self._read_body()
                return self._send(200, {"path": pick_folder()})
            if path == "/folder/set":
                req = json.loads(self._read_body() or b"{}")
                raw = (req.get("path") or "").strip()
                if not raw:
                    return self._send(200, {"ok": False, "error": "Папка не выбрана."})
                target = Path(raw)
                if req.get("base"):                      # человек выбрал «где», внутри создаём «Книги»
                    target = target / "Книги"
                old = USER
                try:
                    target.mkdir(parents=True, exist_ok=True)
                    probe = target / ".test"
                    probe.write_text("1")
                    probe.unlink()
                except OSError as e:
                    return self._send(200, {"ok": False, "error": f"В эту папку нельзя записывать ({e.__class__.__name__}). Выберите другую."})
                moved = 0
                try:
                    moved = move_user_files(old, target)
                except OSError as e:
                    return self._send(200, {"ok": False, "error": f"Не получилось перенести файлы: {e}"})
                apply_user_dir(target)
                save_settings({"folder": str(target)})
                return self._send(200, {"ok": True, "path": str(target), "moved": moved})
            if path == "/update/check":
                UPD["checked"] = time.time()
                UPD["info"] = updater.check()
                i = UPD["info"]
                return self._send(200, {"current": updater.VERSION, "available": bool(i), "version": (i or {}).get("version"), "notes": (i or {}).get("notes", "")})
            if path == "/update/install":
                info = UPD["info"]
                if not info:
                    return self._send(200, {"ok": False, "error": "Новых версий нет."})
                with LOCK:
                    if UPD["busy"]:
                        return self._send(200, {"ok": False, "error": "Обновление уже идёт."})
                    UPD["busy"] = True
                err = updater.install(info)
                UPD["busy"] = False
                if err:
                    return self._send(200, {"ok": False, "error": err})
                self._send(200, {"ok": True})
                threading.Thread(target=restart_program, daemon=True).start()
                return
            if path == "/quit":
                self._send(200, {"ok": True})
                if STATE["window"]:
                    threading.Thread(target=lambda: (time.sleep(0.3), os._exit(0)), daemon=True).start()
                else:
                    threading.Thread(target=self.server.shutdown, daemon=True).start()
                return
        except Exception as e:  # noqa: BLE001
            log_error(traceback.format_exc())
            return self._send(200, {"ok": False, "log": f"Ошибка: {e}"})
        self._send(404, {"error": "not found"})

    # --- запуск задачи в фоне, страница опрашивает готовность ---
    def _start(self, req):
        sids = [re.sub(r"\W", "", s) for s in req.get("stmts", [])]
        files = []
        for sid in sids:
            files += sorted(p for p in (WORK / sid).glob("*") if p.is_file())
        if req.get("mode") == "learn_all":
            only = [Path(n).name for n in (req.get("only") or [])]
            libs = [LIB_DIR / n for n in (only if only else library()) if (LIB_DIR / n).exists()]
            if not libs:
                return {"ok": False, "log": "В папке с книгами пока нет файлов. Нажми «Ваши книги» вверху и положи туда готовые КУДиР."}
            args = ["--learn-names"] + [str(x) for x in libs]
            jid = secrets.token_hex(6)
            JOBS[jid] = {"state": "running"}

            def work_all():
                with RUN_LOCK:
                    code, log = run_core(args)
                JOBS[jid] = {"state": "done", "result": {"ok": code == 0, "log": f"Обработано КУДиР: {len(libs)}\n\n" + log, "file": None}}

            threading.Thread(target=work_all, daemon=True).start()
            return {"job": jid}
        kud = req.get("kudir") or ""
        if req.get("mode") == "learn_draft":
            drafts = [f for f in files if f.suffix.lower() in (".xlsx", ".xlsm")]
            if not drafts:
                return {"ok": False, "log": "Добавьте в окно выписок исправленный черновик (файл Excel) и выберите клиента."}
            if kud == "__new__":
                farmer = safe_name(req.get("newName"), "", 60)
            else:
                farmer = kud[:-5] if kud.lower().endswith(".xlsx") else kud
            if not farmer:
                return {"ok": False, "log": "Выберите клиента в списке (или впишите имя для нового): правки запоминаются отдельно для каждого."}
            args = ["--farmer", farmer, "--learn-draft"] + [str(f) for f in drafts]
            jid = secrets.token_hex(6)
            JOBS[jid] = {"state": "running"}

            def work_d():
                with RUN_LOCK:
                    code, log = run_core(args)
                JOBS[jid] = {"state": "done", "result": {"ok": code == 0, "log": log, "file": None}}

            threading.Thread(target=work_d, daemon=True).start()
            return {"job": jid}
        if not files and req.get("mode") != "learn":
            return {"ok": False, "log": "Сначала добавьте выписку."}
        new = kud == "__new__"
        farmer = safe_name(req.get("newName"), "", 60) if new else (kud[:-5] if kud.lower().endswith(".xlsx") else kud)
        farmer = strip_date(farmer) if farmer else farmer          # дата в имени файла не должна менять «ключ» клиента (его правки и правила)
        wmode = req.get("wm") if req.get("wm") in ("copy", "inplace") else load_settings().get("write_mode", "copy")
        if new and not farmer:
            return {"ok": False, "log": "Впишите имя клиента для нового файла."}
        if not new and kud:
            kud_path = LIB_DIR / Path(kud).name
            if not kud_path.exists():
                return {"ok": False, "log": "Не нашёл КУДиР этого клиента в списке. Обновите страницу."}
        elif not new:
            return {"ok": False, "log": "Выберите клиента в списке (или «Новый файл»)."}
        else:
            kud_path = None
        sprav = [f for f in files if f.suffix.lower() == ".pdf" and is_spravka(f)] if req.get("mode") != "learn" else []
        files = [f for f in files if f not in sprav]
        if sprav and not (kud_path):
            return {"ok": False, "log": "Справку ЕНС можно внести только в готовый КУДиР клиента: выберите его в списке (в новый файл справку не вношу — непонятно, что уже внесено)."}
        args = [str(f) for f in files] + ["--farmer", farmer]
        if req.get("mode") == "learn":
            if not kud_path:
                return {"ok": False, "log": "Для обучения выберите КУДиР из списка."}
            args += ["--learn-names", str(kud_path)]
            if files:
                args += ["--learn", str(kud_path), "--only-learn"]
            out = None
        else:
            final = None
            if kud_path and wmode == "inplace":
                out = LIB_DIR / f"~{secrets.token_hex(5)}.xlsx"                # пишем во временный файл, потом заменяем книгу целиком
            elif kud_path:
                out = unique_path(LIB_DIR / dated_name(kud_path.stem))         # прежнее имя + дата; исходная книга не меняется
            else:
                nm = safe_name(farmer, "клиент", 60)
                out = unique_path(LIB_DIR / (f"{nm}.xlsx" if wmode == "inplace" else dated_name(nm)))
            args += ["-o", str(out)]
            if req.get("razb"):
                args.append("--razbivka")
            elif not sprav:                                          # со справкой ЕНС «Разбивку» по-прежнему дописываем (там таблица платежей ЕНС)
                args.append("--no-razbivka")
            if kud_path:
                args += ["--kudir", str(kud_path)]
            elif req.get("vat"):                                     # новый КУДиР для плательщика НДС: шаблон с колонками НДС
                nds = DATA / "kudir_template_nds.xlsx"
                if not nds.exists():
                    nds = core.DATA_BUNDLED / "kudir_template_nds.xlsx"
                if nds.exists():
                    args += ["--template", str(nds)]
            if sprav:
                args += ["--spravka"] + [str(f) for f in sprav]      # последним: забирает все файлы до конца
        jid = secrets.token_hex(6)
        JOBS[jid] = {"state": "running"}

        def work():
            with RUN_LOCK:
                code, log = run_core(args)
            ok = out.exists() if out is not None else code == 0
            res = out
            if out is not None and out.exists() and out.name.startswith("~"):
                try:
                    os.replace(out, kud_path)                       # книга заменяется целиком только после того, как всё получилось
                    res = kud_path
                except OSError:
                    res = unique_path(LIB_DIR / dated_name(kud_path.stem))
                    os.replace(out, res)
                    log += (f"\n\nНе смог записать в «{kud_path.name}»: файл, скорее всего, открыт в Excel. "
                            f"Результат сохранён рядом: «{res.name}». Закройте книгу и при желании замените её этим файлом.")
            elif out is not None and not out.exists() and out.name.startswith("~"):
                pass
            if res is not None and Path(res).exists():
                STATE["last_file"] = res
            JOBS[jid] = {"state": "done", "result": {"ok": ok, "log": log, "file": str(res) if res is not None and Path(res).exists() else None,
                                                     "name": Path(res).name if res is not None else None}}

        threading.Thread(target=work, daemon=True).start()
        return {"job": jid}


class Server(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True


def update_loop():
    """Раз в несколько часов спрашиваем только «какая версия последняя». Ничего с компьютера не отправляется."""
    while True:
        UPD["checked"] = time.time()
        info = updater.check()
        if info:
            UPD["info"] = info
        time.sleep(4 * 3600)


def restart_program():
    time.sleep(1.5)
    args = [sys.executable] + (sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv)
    try:
        subprocess.Popen(args, close_fds=True)
    finally:
        os._exit(0)


def watchdog(server):
    """Если вкладку закрыли — завершаем программу. Пока идёт расчёт, не закрываемся никогда."""
    while True:
        time.sleep(2)
        if any(j.get("state") == "running" for j in JOBS.values()):
            STATE["last_ping"] = time.time()
            continue
        if STATE["window"]:                  # в окне программа закрывается вместе с окном
            continue
        if STATE["bye_at"] and time.time() > STATE["bye_at"]:
            server.shutdown()
            return
        idle = time.time() - STATE["last_ping"]
        if (STATE["seen"] and idle > 600) or (not STATE["seen"] and idle > 180):
            server.shutdown()
            return


def main():
    for stream in ("stdout", "stderr"):           # в собранной Windows-программе без консоли потоков вывода нет — подставляем пустой
        if getattr(sys, stream) is None:
            setattr(sys, stream, open(os.devnull, "w", encoding="utf-8"))
    server = Server(("127.0.0.1", 0), Handler)
    url = f"http://127.0.0.1:{server.server_address[1]}/"
    threading.Thread(target=watchdog, args=(server,), daemon=True).start()
    threading.Thread(target=update_loop, daemon=True).start()
    want_window = "--no-browser" not in sys.argv and "--browser" not in sys.argv
    webview = None
    if want_window:
        try:
            import webview  # noqa: F811
        except Exception:       # noqa: BLE001
            webview = None
    try:
        if webview is not None:
            threading.Thread(target=server.serve_forever, daemon=True).start()
            STATE["window"] = True
            try:
                webview.create_window("Книговод", url, width=1020, height=860, min_size=(760, 600))
                webview.start()                  # возвращается, когда окно закрыли
                server.shutdown()
                return
            except Exception:   # noqa: BLE001  # окно не открылось — работаем через браузер
                log_error(traceback.format_exc())
                STATE["window"] = False
                webbrowser.open(url)
                while True:
                    time.sleep(1)
        if "--no-browser" not in sys.argv:
            webbrowser.open(url)
        print(f"Программа открыта: {url}\nПока эта вкладка открыта — программа работает. Чтобы закрыть: кнопка внизу страницы.", flush=True)
        server.serve_forever()
    finally:
        shutil.rmtree(WORK, ignore_errors=True)


if __name__ == "__main__":
    main()
