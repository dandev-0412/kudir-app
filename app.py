#!/usr/bin/env python3
"""Окно программы «Выписки → КУДиР».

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
OUT_DIR = DATA / "Готовые черновики"
LIB_DIR = DATA / "КУДиР фермеров"          # сюда складываются КУДиР фермеров — они появляются в выпадающем списке
ARCHIVE = LIB_DIR / "_архив"
LOG_FILE = DATA / "журнал.txt"
WORK = Path(tempfile.mkdtemp(prefix="kudir_"))
STATE = dict(last_ping=time.time(), seen=False, bye_at=None, last_file=None, window=False)
UPD = dict(info=None, busy=False, error=None, checked=0)
JOBS = {}
LOCK = threading.Lock()
RUN_LOCK = threading.Lock()
for d in (OUT_DIR, LIB_DIR):
    d.mkdir(parents=True, exist_ok=True)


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
<title>Выписки в КУДиР</title>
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
</style></head><body><main>
<h1>Выписки → КУДиР</h1>
<p class="sub">Всё работает на этом компьютере. Файлы никуда не отправляются.</p>
<div id="upd" class="card" style="display:none;border-color:var(--acc)"><b id="updTitle"></b><div id="updNotes" style="color:var(--muted);white-space:pre-wrap;margin:6px 0 10px"></div><button id="updBtn" class="main">Обновить</button> <span id="updMsg" style="color:var(--muted)"></span></div>

<div class="card"><h2><span class="num">1</span>КУДиР фермера</h2>
 <div class="row"><select id="kudir"></select>
  <button class="sec" id="addLib" title="Положить готовый КУДиР в список">Добавить КУДиР в список…</button>
  <button class="sec" id="openLib" title="Открыть папку: положи туда файлы КУДиР — они появятся в списке">Открыть папку с КУДиР</button>
  <input type="file" id="libFile" accept=".xlsx,.xlsm" style="display:none"></div>
 <div id="newBox"><input type="text" id="newName" placeholder="Имя фермера, например: Жукабаев А.С." autocomplete="off"></div>
 <p class="hint" id="kudHint">Выберите фермера: новые строки допишутся в его КУДиР, всё прежнее останется на месте. Если фермера ещё нет — «Новый файл».</p></div>

<div class="card"><h2><span class="num">2</span>Выписки банков и справка ЕНС</h2>
 <label class="drop" id="drop"><input type="file" id="pick" multiple accept=".pdf,application/pdf,.xlsx">
  <div><b>Выбрать файлы или перетащить сюда</b><br><span>Можно несколько сразу, из разных банков: строки соберутся вместе и отсортируются по дате.<br>Справку налоговой о принадлежности сумм ЕНП (КНД 1120502) тоже сюда — программа сама поймёт, что это справка, и внесёт строки «зачтено с ЕНС»</span></div></label>
 <div class="files" id="files"></div></div>

<div class="btns">
 <button class="main" id="go" disabled>Сделать черновик</button>
 <button class="sec" id="learnAll" title="Запомнить организации из всех КУДиР в папке «КУДиР фермеров»">Обучиться на всех КУДиР из папки</button>
 <button class="sec" id="learn" disabled title="Запомнить организации из выбранного КУДиР (с выпиской за тот же период — ещё и их ИНН)">Обучиться на этом КУДиР</button>
</div>
<p class="hint">«Обучиться» — запомнить организации из выбранного КУДиР: потом в выписках программа узнает их по названию и запишет так же. Если добавить ещё и выписку за тот же период, она заодно запомнит ИНН организаций. Черновик при этом не делается.</p>

<div class="spin" id="spin"><i></i><span id="spinText">Читаю выписки…</span></div>
<div id="status" class="card">
 <div id="badge"></div>
 <div class="btns" id="resBtns" style="display:none">
  <button class="main" id="openFile" style="min-width:200px">Открыть результат</button>
  <button class="sec" id="openDir">Показать в папке</button>
  <button class="sec" id="promote" title="Старый файл сохранится в папке _архив">Сделать основным КУДиР этого фермера</button></div>
 <pre id="log"></pre></div>

<div class="foot"><span id="where"></span><span id="ver" style="color:var(--muted)"></span><span><a id="chk">Проверить обновления</a> · <a id="openData">Папка данных</a> · <a id="openLog">Журнал</a> · <a id="quit">Закрыть программу</a></span></div>
<div id="chkMsg" class="hint" style="text-align:right"></div>
</main>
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
  $("go").disabled=$("learn").disabled=$("learnAll").disabled=true; $("status").style.display="none"; $("spin").style.display="flex";
  $("spinText").textContent=(mode==="learn"||mode==="learn_all")?"Учусь на КУДиР…":"Читаю выписки, это может занять до пары минут…";
  const body={mode,kudir:$("kudir").value,newName:$("newName").value.trim(),stmts:stmts.map(s=>s.id)}; lastFarmer=body;
  try{
    const j=await jpost("/run",body); if(!j.job){showResult(j);}
    else{ for(;;){ await new Promise(r=>setTimeout(r,1000)); let st; try{st=await (await api("/job?id="+j.job)).json()}catch(e){continue}
        if(st.state==="done"){showResult(st.result);break} } }
  }catch(e){showResult({ok:false,log:"Ошибка связи с программой: "+e.message+"\nПопробуйте ещё раз. Если повторится — откройте программу заново."})}
  $("spin").style.display="none"; $("learnAll").disabled=false; refresh();}
$("go").onclick=()=>run("draft"); $("learn").onclick=()=>run("learn"); $("learnAll").onclick=()=>run("learn_all");
$("openFile").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"file"})});
$("openLib").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"lib"})});
window.addEventListener("focus",()=>loadLib());
$("openDir").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"dir"})});
$("promote").onclick=async()=>{ if(!confirm("Сделать этот файл основным КУДиР фермера? Прежний сохранится в папке «_архив».")) return;
  const j=await jpost("/promote",{kudir:lastFarmer.kudir,newName:lastFarmer.newName}); alert(j.ok?"Готово: файл в списке фермеров.":(j.error||"Не получилось")); if(j.ok) loadLib(j.name);};
$("openData").onclick=()=>api("/open",{method:"POST",body:JSON.stringify({what:"data"})});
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
        n = int(self.headers.get("Content-Length") or 0)
        if n > 400 * 1024 * 1024:
            raise ValueError("файл слишком большой")
        return self.rfile.read(n) if n else b""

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
        if not self._authed():
            self.close_connection = True
            return self._send(403, {"error": "forbidden"})
        path = urllib.parse.urlparse(self.path).path
        try:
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
                    open_path(DATA)
                elif what == "log":
                    open_path(LOG_FILE if LOG_FILE.exists() else DATA)
                else:
                    open_path(LIB_DIR if what == "lib" else (target if what == "file" and target else OUT_DIR))
                return self._send(200, {"ok": True})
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
            libs = [LIB_DIR / n for n in library()]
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
                webview.create_window("Выписки в КУДиР", url, width=1020, height=860, min_size=(760, 600))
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
