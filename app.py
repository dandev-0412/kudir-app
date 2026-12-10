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
USER = core.USER_DIR                        # видимая пользователю папка «Книговод» (человек сам выбирает, где она лежит)
OUT_DIR = USER / "Готовые черновики"
LIB_DIR = USER / "КУДиР фермеров"          # сюда складываются КУДиР фермеров — они появляются в выпадающем списке
ARCHIVE = LIB_DIR / "_архив"
LOG_FILE = DATA / "журнал.txt"
SETTINGS_FILE = DATA / "settings.json"


def load_settings():
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:       # noqa: BLE001
        return {}


def save_settings(upd):
    st = load_settings()
    st.update({k: v for k, v in upd.items() if k in ("onboarded", "dev", "folder")})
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
for d in (OUT_DIR, LIB_DIR):
    d.mkdir(parents=True, exist_ok=True)


def default_folder():
    """Предлагаемое место для файлов: «Документы\\Книговод» (с учётом OneDrive и русских названий)."""
    h = Path.home()
    for c in (h / "OneDrive" / "Documents", h / "OneDrive" / "Документы", h / "Documents", h / "Документы"):
        if c.is_dir():
            return c / "Книговод"
    return h / "Книговод"


def apply_user_dir(path):
    """Переключает программу на выбранную папку: КУДиР фермеров и готовые черновики лежат там."""
    global USER, OUT_DIR, LIB_DIR, ARCHIVE
    USER = Path(path)
    OUT_DIR = USER / "Готовые черновики"
    LIB_DIR = USER / "КУДиР фермеров"
    ARCHIVE = LIB_DIR / "_архив"
    for d in (OUT_DIR, LIB_DIR):
        d.mkdir(parents=True, exist_ok=True)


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
    """Переносит файлы фермеров и черновики в новую папку, ничего не затирая."""
    old, new = Path(old), Path(new)
    if old.resolve() == new.resolve() or not old.is_dir():
        return 0
    n = 0
    for name in ("КУДиР фермеров", "Готовые черновики"):
        src = old / name
        if not src.is_dir():
            continue
        for f in [x for x in src.rglob("*") if x.is_file()]:
            dst = new / name / f.relative_to(src)
            if dst.exists():
                continue
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(f), str(dst))
            n += 1
    return n


def pick_folder():
    """Системное окно выбора папки (не зависит от того, в окне программа или в браузере). Возвращает путь или None."""
    try:
        if sys.platform == "darwin":
            r = subprocess.run(["osascript", "-e", 'POSIX path of (choose folder with prompt "Где хранить файлы Книговода?")'],
                               capture_output=True, text=True, timeout=600)
            return r.stdout.strip() or None
        if sys.platform.startswith("win"):
            ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8; Add-Type -AssemblyName System.Windows.Forms; "
                  "$d=New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description='Где хранить файлы Книговода?'; "
                  "if($d.ShowDialog() -eq 'OK'){$d.SelectedPath}")
            r = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", ps], capture_output=True, timeout=600)
            return r.stdout.decode("utf-8", "ignore").strip() or None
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
    return sorted(p.name for p in LIB_DIR.glob("*.xlsx") if not p.name.startswith(("~", ".")))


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
main{max-width:780px;margin:0 auto;padding:28px 16px 60px}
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
#status{margin-top:16px;display:none}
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
.hint{color:var(--muted);font-size:14px;margin:8px 0 0}
#newBox{display:none;margin-top:10px}

#ob{position:fixed;inset:0;background:rgba(10,20,15,.72);z-index:1000;display:none;align-items:center;justify-content:center;padding:20px}
#ob .box{background:var(--card);color:var(--ink);border-radius:16px;max-width:560px;width:100%;padding:26px 28px;box-shadow:0 20px 60px rgba(0,0,0,.4)}
#ob h2{margin:0 0 10px;font-size:22px}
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
</style></head><body><main>
<h1>Книговод</h1>
<p class="sub">Всё работает на этом компьютере. Файлы никуда не отправляются.</p>
<div id="upd" class="card" style="display:none;border-color:var(--acc)"><b id="updTitle"></b><div id="updNotes" style="color:var(--muted);white-space:pre-wrap;margin:6px 0 10px"></div><button id="updBtn" class="main">Обновить</button> <span id="updMsg" style="color:var(--muted)"></span></div>

<div class="card" id="kudirCard"><h2><span class="num">1</span>КУДиР фермера</h2>
 <div class="row"><select id="kudir"></select>
  <button class="sec" id="addLib" title="Положить готовый КУДиР в список">Добавить КУДиР в список…</button>
  <button class="sec" id="openLib" title="Открыть папку: положи туда файлы КУДиР — они появятся в списке">Открыть папку с КУДиР</button>
  <input type="file" id="libFile" accept=".xlsx,.xlsm" style="display:none"></div>
 <div id="newBox"><input type="text" id="newName" placeholder="Имя фермера, например: Иванов А.С." autocomplete="off"></div>
 <p class="hint" id="kudHint">Выберите фермера: новые строки допишутся в его КУДиР, всё прежнее останется на месте. Если фермера ещё нет — «Новый файл».</p></div>

<div class="card" id="stmtCard"><h2><span class="num">2</span>Выписки банков и справка ЕНС</h2>
 <label class="drop" id="drop"><input type="file" id="pick" multiple accept=".pdf,application/pdf,.xlsx">
  <div><b>Выбрать файлы или перетащить сюда</b><br><span>Можно несколько сразу, из разных банков: строки соберутся вместе и отсортируются по дате.<br>Справку налоговой о принадлежности сумм ЕНП (КНД 1120502) тоже сюда — программа сама поймёт, что это справка, и внесёт строки «зачтено с ЕНС»</span></div></label>
 <div class="files" id="files"></div></div>

<div class="btns">
 <button class="main" id="go" disabled>Сделать черновик</button>
 <button class="sec" id="learnDraft" title="Принесите черновик, который вы исправили руками: Книговод посмотрит, что вы поменяли, и будет так же писать в следующих черновиках">Обучиться на исправленном черновике</button>
 <button class="sec" id="learnAll" title="Запомнить организации из всех КУДиР в папке «КУДиР фермеров»">Обучиться на всех КУДиР из папки</button>
 <button class="sec" id="learn" disabled title="Запомнить организации из выбранного КУДиР (с выпиской за тот же период — ещё и их ИНН)">Обучиться на этом КУДиР</button>
</div>
<p class="hint">«Обучиться» — запомнить организации из выбранного КУДиР: потом в выписках Книговод узнает их по названию и запишет так же. Если добавить ещё и выписку за тот же период, она заодно запомнит ИНН организаций. Черновик при этом не делается.</p>

<div class="spin" id="spin"><i></i><span id="spinText">Читаю выписки…</span></div>
<div id="status" class="card">
 <div id="badge"></div>
 <div class="btns" id="resBtns" style="display:none">
  <button class="main" id="openFile" style="min-width:200px">Открыть результат</button>
  <button class="sec" id="openDir">Показать в папке</button>
  <button class="sec" id="promote" title="Старый файл сохранится в папке _архив">Сделать основным КУДиР этого фермера</button></div>
 <pre id="log"></pre></div>

<div class="foot"><span id="where"></span><span id="ver" style="color:var(--muted)"></span><span><a id="chk">Проверить обновления</a> · <a id="openData">Папка «Книговод»</a> · <a id="chgFolder">Сменить папку</a> · <a id="tplLink">Шаблон КУДиР</a> · <a id="tour">Знакомство</a><span id="devLinks" style="display:none"> · <a id="openLog">Журнал</a> · <a id="openSvc">Служебная папка</a></span> · <a id="quit">Закрыть программу</a></span></div>
<div id="chkMsg" class="hint" style="text-align:right"></div>
</main>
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
  add("","— выберите фермера —"); j.files.forEach(f=>add(f,f.replace(/\.xlsx$/i,""))); add(NEW,"➕ Новый файл (по шаблону)");
  if([...sel.options].some(o=>o.value===cur)) sel.value=cur; refresh();}
function refresh(){
  const k=$("kudir").value; $("newBox").style.display=k===NEW?"block":"none";
  const ready=stmts.length>0 && (k && (k!==NEW || $("newName").value.trim()));
  $("go").disabled=!ready; $("go").textContent=k&&k!==NEW?"Дописать в КУДиР":"Сделать черновик";
  $("learn").disabled=!(k&&k!==NEW);
  $("files").innerHTML=""; stmts.forEach(s=>{const d=document.createElement("div");d.className="file";
    d.innerHTML=`<span></span><small>${s.size}</small><button class="x" title="Убрать">×</button>`;d.querySelector("span").textContent=s.name;
    d.querySelector("button").onclick=()=>{stmts=stmts.filter(x=>x!==s);api("/remove",{method:"POST",body:JSON.stringify({id:s.id})});refresh()};$("files").appendChild(d)});}
$("kudir").onchange=refresh; $("newName").oninput=refresh;
async function addStmt(f){
  const id="s"+Math.random().toString(36).slice(2,10)+(++uid); const r=await api("/upload/stmt",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name),"X-Id":id},body:f});
  if(r.ok){stmts.push({id,name:f.name,size:(f.size/1024/1024).toFixed(1)+" МБ"});refresh()}}
async function addMany(list){for(const f of list) await addStmt(f)}
$("pick").addEventListener("change",async e=>{await addMany([...e.target.files]);e.target.value=""});
for(const ev of ["dragenter","dragover"]) $("drop").addEventListener(ev,e=>{e.preventDefault();$("drop").classList.add("over")});
for(const ev of ["dragleave","drop"]) $("drop").addEventListener(ev,e=>{e.preventDefault();$("drop").classList.remove("over")});
$("drop").addEventListener("drop",e=>addMany([...e.dataTransfer.files]));
$("addLib").onclick=()=>$("libFile").click();
$("libFile").onchange=async e=>{const f=e.target.files[0]; if(!f)return;
  const r=await api("/library/add",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name)},body:f}); const j=await r.json();
  e.target.value=""; await loadLib(j.name); if(!j.ok) alert(j.error||"Не получилось добавить файл");};
function showResult(j){
  $("status").style.display="block"; $("log").textContent=j.log||"";
  const warn=/⚠|ИТОГИ НЕ СОВПАЛИ/.test(j.log||"");
  $("badge").innerHTML=!j.ok?'<span class="badge bad">Не получилось</span>':(warn?'<span class="badge warn">Готово, но есть предупреждения</span>':'<span class="badge ok">Готово</span>');
  $("resBtns").style.display=j.file?"flex":"none"; $("promote").style.display=j.file?"":"none";
  $("status").scrollIntoView({behavior:"smooth",block:"nearest"});}
async function run(mode){
  $("go").disabled=$("learn").disabled=$("learnAll").disabled=$("learnDraft").disabled=true; $("status").style.display="none"; $("spin").style.display="flex";
  $("spinText").textContent=(mode==="learn"||mode==="learn_all"||mode==="learn_draft")?"Учусь…":"Читаю выписки, это может занять до пары минут…";
  const body={mode,kudir:$("kudir").value,newName:$("newName").value.trim(),stmts:stmts.map(s=>s.id)}; lastFarmer=body;
  try{
    const j=await jpost("/run",body); if(!j.job){showResult(j);}
    else{ for(;;){ await new Promise(r=>setTimeout(r,1000)); let st; try{st=await (await api("/job?id="+j.job)).json()}catch(e){continue}
        if(st.state==="done"){showResult(st.result);break} } }
  }catch(e){showResult({ok:false,log:"Ошибка связи с программой: "+e.message+"\nПопробуйте ещё раз. Если повторится — откройте программу заново."})}
  $("spin").style.display="none"; $("learnAll").disabled=false; $("learnDraft").disabled=false; refresh();}
$("go").onclick=()=>run("draft"); $("learn").onclick=()=>run("learn"); $("learnDraft").onclick=()=>run("learn_draft"); $("learnAll").onclick=()=>run("learn_all");
$("openFile").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"file"})});
$("openLib").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"lib"})});
window.addEventListener("focus",()=>loadLib());
$("openDir").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"dir"})});
$("promote").onclick=async()=>{ if(!confirm("Сделать этот файл основным КУДиР фермера? Прежний сохранится в папке «_архив».")) return;
  const j=await jpost("/promote",{kudir:lastFarmer.kudir,newName:lastFarmer.newName}); alert(j.ok?"Готово: файл в списке фермеров.":(j.error||"Не получилось")); if(j.ok) loadLib(j.name);};
$("openData").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"data"})});
$("openSvc").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"service"})});
$("openLog").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"log"})});
$("chk").onclick=async()=>{$("chkMsg").textContent="Проверяю…";try{const j=await jpost("/update/check",{});
  if(j.available){$("chkMsg").textContent="Есть новая версия "+j.version+" — кнопка «Обновить» вверху.";$("upd").style.display="block";$("updTitle").textContent="Вышла новая версия "+j.version+" (у вас "+j.current+")";$("updNotes").textContent=j.notes||"";window.scrollTo(0,0);}
  else $("chkMsg").textContent="У вас последняя версия ("+j.current+").";}catch(e){$("chkMsg").textContent="Не удалось проверить: нет интернета?";}};
$("quit").onclick=async()=>{await api("/quit",{method:"POST"});document.body.innerHTML="<main><h1>Программа закрыта</h1><p class='sub'>Эту вкладку можно закрыть.</p></main>"};
$("where").textContent="Готовые файлы: __OUT__";
async function updCheck(){try{const j=await (await api("/update/status")).json(); $("ver").textContent=" · версия "+j.current;
  if(j.available){$("upd").style.display="block";$("updTitle").textContent="Вышла новая версия "+j.version+" (у вас "+j.current+")";$("updNotes").textContent=j.notes||"";}}catch(e){}}
$("updBtn").onclick=async()=>{$("updBtn").disabled=true;$("updMsg").textContent="Обновляю, программа сама перезапустится…";
  try{const j=await jpost("/update/install",{}); if(!j.ok){$("updMsg").textContent=j.error||"Не получилось";$("updBtn").disabled=false;}
  else{$("updMsg").textContent="Готово, перезапускаюсь…"; setTimeout(()=>{document.body.innerHTML="<main><h1>Обновлено</h1><p class='sub'>Программа перезапускается. Если окно не появилось за 10 секунд — откройте программу снова.</p></main>"},800);}}catch(e){}};
updCheck(); setTimeout(updCheck,8000); setInterval(updCheck,600000); window.addEventListener("focus",updCheck);

// ---------- знакомство (показывается один раз) ----------
const OB_TIPS=[
 ["#kudirCard","Здесь выбирается фермер. Выберите его КУДиР, и новые строки допишутся в него, а всё прежнее останется на месте. Нет КУДиР — выберите «Новый файл», и Книговод заведёт его по шаблону."],
 ["#stmtCard","Сюда перетаскиваются выписки банков (PDF или Excel) и справка ЕНС. Можно сразу несколько, из разных банков."],
 ["#go","Эта кнопка делает черновик. Подсвеченные ячейки — места, которые стоит проверить: причина написана справа от таблицы."],
 ["#learnDraft","Исправили черновик руками? Перетащите его обратно в окно выписок и нажмите эту кнопку: Книговод посмотрит, что вы поменяли, и дальше будет писать так же."],
 ["#chk","Внизу: проверка обновлений, папка с вашими файлами и это знакомство (его можно пройти ещё раз). Всё готово — приятной работы!"]];
let obAdded=[], obStep=0, obFiles=[], obTip=0, obFolder="", obOnlyFolder=false, obFolderMsg="";
function obDots(n,on){ $("obDots").innerHTML=Array.from({length:n},(_,i)=>`<i class="${i<=on?"on":""}"></i>`).join("") }
function obShow(){ $("ob").style.display="flex"; $("obTip").style.display="none"; document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl")); obRender(); }
function obRender(){
  if(obStep===3){ obTemplateRender(); return; }
  const B=$("obBody"),N=$("obNav"); obDots(obOnlyFolder?1:4,obOnlyFolder?0:obStep);
  if(obStep===0){
    B.innerHTML=`<h2>Добро пожаловать в Книговод</h2><p>Книговод берёт выписки ваших банков и сам заполняет по ним КУДиР: раскладывает платежи по строкам, подбирает формулировки, как это делает бухгалтер, и подсвечивает то, что стоит проверить.</p><p><b>Всё работает только на этом компьютере.</b> Ваши файлы никуда не отправляются.</p><p>Сначала — короткое обучение: Книговод посмотрит на ваши готовые КУДиР и поймёт, как вы их заполняете.</p>`;
    N.innerHTML=`<span></span><button class="main" id="obNext">Дальше</button>`; $("obNext").onclick=()=>{obStep=1;obRender()};
  } else if(obStep===1){
    B.innerHTML=`<h2>Где хранить ваши файлы?</h2><p>Здесь Книговод будет хранить ваши КУДиР по фермерам и готовые черновики. Можно оставить предложенное место или выбрать своё, например папку, которая копируется в облако или на диск бухгалтерии.</p><div id="obPath" style="background:var(--bg);border:1px solid var(--line);border-radius:10px;padding:10px 12px;word-break:break-all;margin-top:10px"></div><p class="hint" id="obFolderMsg">${obFolderMsg}</p>`;
    $("obPath").textContent=obFolder;
    N.innerHTML=`<button class="sec" id="obChange">Выбрать другую…</button><button class="main" id="obFolderOk">${obOnlyFolder?"Готово":"Дальше"}</button>`;
    $("obChange").onclick=async()=>{ const j=await (await api("/folder/pick",{method:"POST"})).json(); if(j.path){ obFolder=j.path.replace(/[\\/]+$/,"")+(/[\\]/.test(j.path)?"\\":"/")+"Книговод"; obFolderMsg=""; obRender(); } };
    $("obFolderOk").onclick=async()=>{ $("obFolderOk").disabled=true; const j=await jpost("/folder/set",{path:obFolder});
      if(!j.ok){ obFolderMsg=j.error||"Не получилось."; obRender(); return; }
      obFolder=j.path; loadLib(); if(obOnlyFolder){ $("ob").style.display="none"; $("where").textContent="Готовые файлы: "+j.path+"/Готовые черновики"; } else {obStep=2;obRender();} };
  } else {
    B.innerHTML=`<h2>Научим Книговод вашему стилю</h2><p>Перетащите сюда <b>все ваши готовые КУДиР</b> (Excel), за любые годы и по любым фермерам. Чем больше, тем точнее Книговод запомнит организации и формулировки.</p><div id="obDrop"><b>Перетащить файлы сюда</b> или нажать, чтобы выбрать<input type="file" id="obPick" multiple accept=".xlsx,.xlsm" style="display:none"></div><div id="obFiles"></div><p class="hint" id="obMsg"></p>`;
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
  $("obGo").disabled=true; $("obMsg").textContent="Загружаю файлы…";
  let done=0; obAdded=[];
  for(const f of obFiles){ try{ const r=await api("/library/add",{method:"POST",headers:{"X-Filename":encodeURIComponent(f.name)},body:f}); const j=await r.json(); if(j.ok){ done++; obAdded.push(j.name); } }catch(e){} }
  $("obMsg").textContent="Учусь на ваших КУДиР, это может занять минуту…";
  try{
    const j=await jpost("/run",{mode:"learn_all",stmts:[],only:obAdded});
    for(;;){ await new Promise(r=>setTimeout(r,1000)); const st=await (await api("/job?id="+j.job)).json();
      if(st.state==="done"){ const m=(st.result.log||"").match(/Всего названий в памяти программы: (\d+)/);
        $("obMsg").innerHTML=`<b>Готово.</b> Изучено КУДиР: ${done}`+(m?`, запомнено организаций: ${m[1]}`:"")+". Они же появились в списке фермеров."; break; } }
  }catch(e){ $("obMsg").textContent="Не получилось доучиться — это можно сделать позже кнопкой «Обучиться на всех КУДиР из папки»."; }
  loadLib(); $("obNav").innerHTML=`<span></span><button class="main" id="obAfter">Дальше</button>`; $("obAfter").onclick=()=>{ $("obAfter").disabled=true; obTemplateStart(false); };
}
let obTpl={};
async function obTemplateStart(manual){
  obStep=3; let j;
  try{ j=await jpost("/template/check",{files:manual?[]:obAdded}); }catch(e){ if(!manual) obStartTour(); return; }
  const bad=(j.results||[]).filter(r=>r.status==="bad"), diff=(j.results||[]).filter(r=>r.status==="differs");
  obTpl={cand:j.candidate,bad,diff,total:(j.results||[]).length,custom:j.custom,phase:"ask",preview:null,error:""};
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
  if(t.phase==="info"){
    B.innerHTML=`<h2>Шаблон КУДиР</h2><p>${t.bad.length?"Эти файлы не похожи на КУДиР для ЕСХН, поэтому образец по ним не сделать: "+bads+". Книговод пока работает только с формой КУДиР для ЕСХН.":"Понял: ваши КУДиР устроены так же, как наш образец. Новые КУДиР буду делать по нему."}</p><p class="hint">Если хотите свой образец, очистите один КУДиР от операций и перетащите его сюда.</p>`;
    N.innerHTML=`<a id="obTplOwn" style="cursor:pointer;color:var(--muted)">Сделать образец вручную</a><button class="main" id="obTplOk">Понятно</button>`;
    $("obTplOk").onclick=obStartTour; $("obTplOwn").onclick=()=>{t.phase="no";obTemplateRender()};
  } else if(t.phase==="ask"){
    B.innerHTML=`<h2>Понял, как устроены ваши КУДиР</h2><p>Вы оформляете КУДиР немного по-своему. Когда вы заведёте нового фермера, Книговод сделает ему КУДиР <b>по вашему образцу</b>, чтобы всё выглядело привычно.</p><p>Образец я возьму из «${(t.cand||"").replace(/</g,"&lt;")}». Туда попадёт только оформление (колонки, шапка, итоги), без операций и без чьих-либо личных данных.</p>${badTxt}<p class="hint" id="obTplMsg">${t.error||""}</p>`;
    N.innerHTML=`<span><a id="obTplEx" style="cursor:pointer;color:var(--muted)">Посмотреть наш стандартный пример</a><br><a id="obTplSkip" style="cursor:pointer;color:var(--muted)">Лучше использовать стандартный</a></span><button class="main" id="obTplMake">Хорошо, делать по-моему</button>`;
    $("obTplSkip").onclick=async()=>{ await jpost("/template/reset",{}); obStartTour(); };
    $("obTplEx").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"example"})});
    $("obTplMake").onclick=()=>obTplMake({file:t.cand});
  } else if(t.phase==="done"){
    B.innerHTML=`<h2>Готово</h2><p>Теперь новые КУДиР Книговод будет делать по вашему образцу. Я проверил образец: внёс тестовую строку и прочитал её обратно, всё записалось в нужные колонки.</p><p class="hint">Хотите посмотреть, как выглядит образец, откройте его в Excel. Изменить его позже можно ссылкой «Шаблон КУДиР» внизу.</p>`;
    N.innerHTML=`<a id="obTplView" style="cursor:pointer;color:var(--muted)">Открыть образец в Excel</a><button class="main" id="obTplOk">Дальше</button>`;
    $("obTplView").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"template"})}); $("obTplOk").onclick=obStartTour;
  } else {
    B.innerHTML=`<h2>Сделаем образец вручную</h2><p>${t.error?"Автоматически не получилось: "+t.error.replace(/</g,"&lt;"):"Образец можно подготовить самому."}</p><p><b>Способ 1 (надёжнее).</b> Откройте любой свой КУДиР в Excel, удалите все строки с операциями (шапку, итоги и формулы оставьте) и сохраните как новый файл. Потом перетащите этот файл сюда.</p><div id="obDrop" style="margin-top:8px"><b>Перетащить очищенный КУДиР сюда</b> или нажать<input type="file" id="obTplFile" accept=".xlsx" style="display:none"></div><p class="hint" id="obTplMsg"></p><p style="margin-top:12px"><b>Способ 2.</b> Если очистить вручную сложно, можно попросить ИИ-помощника. <b>Внимание:</b> тогда ваш файл уйдёт стороннему сервису. Книговод сам этого не делает, это ваше решение и ваша ответственность за данные фермера. Вот готовый текст запроса:</p><textarea id="obAI" readonly style="width:100%;height:90px;font-size:12px">${AI_TEXT}</textarea>`;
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
function obStartTour(){ $("ob").style.display="none"; obTip=0; obTipShow(); }
function obTipShow(){
  document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl"));
  const [sel,txt]=OB_TIPS[obTip]; const el=document.querySelector(sel); if(el){el.classList.add("hl"); el.scrollIntoView({block:"center",behavior:"smooth"});}
  $("obTip").style.display="block"; $("obTipBody").innerHTML=`<b>${obTip+1} из ${OB_TIPS.length}.</b> ${txt}`;
  const last=obTip===OB_TIPS.length-1;
  $("obTipNav").innerHTML=`<a id="obTipSkip" style="cursor:pointer;color:var(--muted)">Закрыть</a><span>${obTip?'<button class="sec" id="obTipBack">Назад</button> ':''}<button class="main" id="obTipNext">${last?"Готово":"Дальше"}</button></span>`;
  $("obTipSkip").onclick=obFinish; if(obTip) $("obTipBack").onclick=()=>{obTip--;obTipShow()};
  $("obTipNext").onclick=()=>{ if(last) obFinish(); else {obTip++;obTipShow()} };
}
async function obFinish(){ $("obTip").style.display="none"; document.querySelectorAll(".hl").forEach(e=>e.classList.remove("hl")); window.scrollTo(0,0); try{await jpost("/settings",{onboarded:true})}catch(e){} }
$("tplLink").onclick=async()=>{ obOnlyFolder=false; $("chkMsg").textContent="Проверяю…"; await obTemplateStart(true); $("chkMsg").textContent=""; };
$("tour").onclick=()=>{obStep=0;obFiles=[];obOnlyFolder=false;obShow()};
(async()=>{ try{ const st=await (await api("/settings")).json(); if(st.dev){$("devLinks").style.display="inline"};
  const fi=st.folder_info||{}; obFolder=fi.chosen?fi.path:fi.default;
  if(!st.onboarded){ obOnlyFolder=false; obStep=0; obShow(); }
  else if(fi.chosen&&!fi.ok){ obOnlyFolder=true; obStep=1; obFolderMsg="Прежняя папка недоступна (возможно, не подключён диск). Выберите, где хранить файлы."; obShow(); } }catch(e){} })();
$("chgFolder").onclick=async()=>{ const st=await (await api("/settings")).json(); const fi=st.folder_info||{}; obFolder=fi.path; obOnlyFolder=true; obStep=1; obFolderMsg="Файлы из прежней папки переедут в новую."; obShow(); };
let verClicks=0; $("ver").onclick=async()=>{ if(++verClicks>=5){ verClicks=0; const on=$("devLinks").style.display==="none"; $("devLinks").style.display=on?"inline":"none"; try{await jpost("/settings",{dev:on})}catch(e){} } };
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
            html = PAGE.replace("__TOKEN__", TOKEN).replace("__OUT__", str(OUT_DIR).replace("\\", "\\\\"))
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
                target = LIB_DIR / name
                if target.exists():
                    ARCHIVE.mkdir(exist_ok=True)
                    shutil.copy(target, ARCHIVE / f"{target.stem}_{datetime.datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
                try:
                    target.write_bytes(data)
                except PermissionError:
                    return self._send(200, {"ok": False, "error": f"Не могу заменить файл «{name}»: он, скорее всего, открыт в Excel. Закройте его и повторите."})
                return self._send(200, {"ok": True, "name": name})
            if path == "/run":
                return self._send(200, self._start(json.loads(self._read_body() or b"{}")))
            if path == "/promote":
                req = json.loads(self._read_body() or b"{}")
                src = STATE.get("last_file")
                if not src or not Path(src).exists():
                    return self._send(200, {"ok": False, "error": "Нет готового файла."})
                name = safe_name(req.get("newName"), "КУДиР", 80) + ".xlsx" if req.get("kudir") in ("", "__new__") else req.get("kudir")
                target = LIB_DIR / (safe_name(name[:-5] if name.lower().endswith(".xlsx") else name, "КУДиР", 80) + ".xlsx")
                if target.exists():
                    ARCHIVE.mkdir(exist_ok=True)
                    shutil.copy(target, ARCHIVE / f"{target.stem}_{datetime.datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
                try:
                    shutil.copy(src, target)
                except PermissionError:
                    return self._send(200, {"ok": False, "error": f"Не могу заменить файл «{target.name}»: он, скорее всего, открыт в Excel. Закройте его и повторите."})
                return self._send(200, {"ok": True, "name": target.name})
            if path == "/open":
                what = json.loads(self._read_body() or b"{}").get("what")
                target = STATE.get("last_file")
                if what == "data":
                    open_path(USER)
                elif what == "service":
                    open_path(DATA)
                elif what == "template":
                    open_path(DATA / "kudir_template.xlsx")
                elif what == "example":
                    ex = WORK / "Пример КУДиР.xlsx"
                    shutil.copy(core.DATA_BUNDLED / "kudir_template.xlsx", ex)
                    open_path(ex)
                elif what == "log":
                    open_path(LOG_FILE if LOG_FILE.exists() else DATA)
                else:
                    open_path(LIB_DIR if what == "lib" else (target if what == "file" and target else OUT_DIR))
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
            if path == "/template/reset":
                self._read_body()
                shutil.copy(core.DATA_BUNDLED / "kudir_template.xlsx", DATA / "kudir_template.xlsx")
                (DATA / "template.custom").unlink(missing_ok=True)
                return self._send(200, {"ok": True})
            if path == "/folder/pick":
                self._read_body()
                return self._send(200, {"path": pick_folder()})
            if path == "/folder/set":
                req = json.loads(self._read_body() or b"{}")
                raw = (req.get("path") or "").strip()
                if not raw:
                    return self._send(200, {"ok": False, "error": "Папка не выбрана."})
                target = Path(raw)
                if req.get("base"):                      # человек выбрал «где», внутри создаём «Книговод»
                    target = target / "Книговод"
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
                return {"ok": False, "log": "В папке «КУДиР фермеров» пока нет файлов. Нажми «Открыть папку с КУДиР» и положи туда готовые КУДиР."}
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
                return {"ok": False, "log": "Добавьте в окно выписок исправленный черновик (файл Excel) и выберите фермера."}
            if kud == "__new__":
                farmer = safe_name(req.get("newName"), "", 60)
            else:
                farmer = kud[:-5] if kud.lower().endswith(".xlsx") else kud
            if not farmer:
                return {"ok": False, "log": "Выберите фермера в списке (или впишите имя для нового): правки запоминаются отдельно для каждого."}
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
        if new and not farmer:
            return {"ok": False, "log": "Впишите имя фермера для нового файла."}
        if not new and kud:
            kud_path = LIB_DIR / Path(kud).name
            if not kud_path.exists():
                return {"ok": False, "log": "Не нашёл КУДиР этого фермера в списке. Обновите страницу."}
        elif not new:
            return {"ok": False, "log": "Выберите фермера в списке (или «Новый файл»)."}
        else:
            kud_path = None
        sprav = [f for f in files if f.suffix.lower() == ".pdf" and is_spravka(f)] if req.get("mode") != "learn" else []
        files = [f for f in files if f not in sprav]
        if sprav and not (kud_path):
            return {"ok": False, "log": "Справку ЕНС можно внести только в готовый КУДиР фермера: выберите его в списке (в новый файл справку не вношу — непонятно, что уже внесено)."}
        args = [str(f) for f in files] + ["--farmer", farmer]
        if req.get("mode") == "learn":
            if not kud_path:
                return {"ok": False, "log": "Для обучения выберите КУДиР из списка."}
            args += ["--learn-names", str(kud_path)]
            if files:
                args += ["--learn", str(kud_path), "--only-learn"]
            out = None
        else:
            out = OUT_DIR / f"{safe_name(farmer, 'фермер', 40)}_{datetime.datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
            args += ["-o", str(out)]
            if kud_path:
                args += ["--kudir", str(kud_path)]
            if sprav:
                args += ["--spravka"] + [str(f) for f in sprav]      # последним: забирает все файлы до конца
        jid = secrets.token_hex(6)
        JOBS[jid] = {"state": "running"}

        def work():
            with RUN_LOCK:
                code, log = run_core(args)
            ok = out.exists() if out is not None else code == 0
            if out is not None and out.exists():
                STATE["last_file"] = out
            JOBS[jid] = {"state": "done", "result": {"ok": ok, "log": log, "file": str(out) if out is not None and out.exists() else None}}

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
