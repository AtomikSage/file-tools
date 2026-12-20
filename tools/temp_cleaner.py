# -*- coding: utf-8 -*-
"""
Temp Cleaner — очистка временных файлов и кэшей Windows.
Сначала считает, сколько освободится, чистит только отмеченные категории.
Веб-интерфейс: http://localhost:5032
Закрыли вкладку — утилита выключается сама (heartbeat, ~15 сек).
"""
import ctypes
import json
import os
import shutil
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PORT = 5032
HEARTBEAT_TIMEOUT_SEC = 15
last_heartbeat = time.time()

state = {"running": False, "log": []}


def hide_console():
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


def is_admin():
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def ensure_admin():
    """Перезапуск с правами администратора (UAC). Если отменили — работаем как есть."""
    if is_admin():
        return
    script = os.path.abspath(__file__)
    rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, f'"{script}"', None, 1)
    if rc > 32:  # запущена повышенная копия — эта завершается
        sys.exit(0)


def categories():
    temp = os.environ.get("TEMP", r"C:\Users\Public")
    local = os.environ.get("LOCALAPPDATA", temp)
    return [
        {"id": "temp_user", "name": "Временные файлы пользователя",
         "path": temp, "desc": "%TEMP% — мусор установщиков и программ"},
        {"id": "temp_win", "name": "Временные файлы Windows",
         "path": r"C:\Windows\Temp", "desc": "C:\\Windows\\Temp — системный мусор (нужны права администратора)"},
        {"id": "prefetch", "name": "Prefetch",
         "path": r"C:\Windows\Prefetch", "desc": "Кэш предзагрузки программ (нужны права администратора)"},
        {"id": "crashdumps", "name": "Дампы крашей",
         "path": os.path.join(local, "CrashDumps"), "desc": "Минидампы упавших программ"},
        {"id": "logs_win", "name": "Старые логи Windows",
         "path": r"C:\Windows\Logs", "desc": "Логи установок и обновлений (нужны права администратора)"},
    ]


def dir_size(path, max_files=20000):
    """Размер папки; заблокированные файлы пропускаем."""
    total, files = 0, 0
    for root, _dirs, names in os.walk(path):
        for fn in names:
            try:
                total += os.path.getsize(os.path.join(root, fn))
                files += 1
            except OSError:
                pass
            if files >= max_files:
                return total, files
    return total, files


def _reason(exc):
    """Человеко-понятная причина отказа."""
    if isinstance(exc, PermissionError):
        return "занят запущенной программой или защищён"
    text = str(exc)
    return text[:80]


def clean_dir(path):
    """Удаляет содержимое папки (не саму папку).
    Возвращает (освобождено, список_пропущенных [(имя, причина)])."""
    freed = 0
    skipped = []
    try:
        entries = list(os.scandir(path))
    except OSError as exc:
        return 0, [(path, _reason(exc))]
    for e in entries:
        try:
            if e.is_file(follow_symlinks=False) or e.is_symlink():
                size = e.stat(follow_symlinks=False).st_size
                os.remove(e.path)
                freed += size
            elif e.is_dir(follow_symlinks=False):
                size = dir_size(e.path)[0]
                dir_errors = []

                def onerror(_fn, p, exc_info):
                    dir_errors.append((os.path.basename(p),
                                       _reason(exc_info[1])))

                shutil.rmtree(e.path, onerror=onerror)
                if not os.path.exists(e.path):
                    freed += size
                else:
                    freed += size // 2  # частично
                    skipped.extend(dir_errors[:5])
                    if len(dir_errors) > 5:
                        skipped.append((f"...и ещё {len(dir_errors) - 5}", ""))
        except OSError as exc:
            skipped.append((e.name, _reason(exc)))
    return freed, skipped


def fmt_size(n):
    n = float(n)
    for unit in ["Б", "КБ", "МБ", "ГБ"]:
        if n < 1024 or unit == "ГБ":
            return f"{n:.1f} {unit}" if unit != "Б" else f"{int(n)} {unit}"
        n /= 1024


def log(msg):
    state["log"].append(msg)
    state["log"] = state["log"][-200:]


HTML = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>Temp Cleaner</title>
<style>
  * { margin:0; padding:0; box-sizing:border-box; font-family:'Segoe UI',system-ui,sans-serif; }
  body { min-height:100vh; background: radial-gradient(1200px 600px at 20% 10%, #1b2a4a 0%, #0d1117 55%); color:#e6edf3; padding:24px; display:flex; justify-content:center; }
  .wrap { width:100%; max-width:760px; }
  .card { background:rgba(22,27,34,.92); border:1px solid #30363d; border-radius:16px; padding:28px; box-shadow:0 20px 60px rgba(0,0,0,.5); backdrop-filter:blur(8px); margin-bottom:16px; overflow:hidden; }
  h1 { font-size:22px; color:#79c0ff; margin-bottom:4px; }
  .sub { color:#8b949e; font-size:13px; margin-bottom:20px; }
  button.go { padding:11px 22px; border:none; border-radius:10px; font-size:14px; font-weight:600; cursor:pointer; color:#fff; background:linear-gradient(135deg,#1f6feb,#388bfd); margin-right:8px; }
  button.go:hover:not(:disabled) { background:linear-gradient(135deg,#388bfd,#58a6ff); }
  button.go:disabled { opacity:.5; cursor:not-allowed; }
  button.danger { padding:11px 18px; background:rgba(248,81,73,.15); border:1px solid rgba(248,81,73,.4); border-radius:10px; color:#f85149; font-size:14px; font-weight:600; cursor:pointer; }
  button.danger:hover:not(:disabled) { background:rgba(248,81,73,.3); }
  .cat { display:flex; align-items:center; gap:12px; padding:12px 6px; border-bottom:1px solid #21262d; }
  .cat:last-child { border-bottom:none; }
  .cat input[type=checkbox] { width:17px; height:17px; accent-color:#f85149; }
  .cat .info { flex:1; }
  .cat .name { font-size:14.5px; color:#e6edf3; }
  .cat .desc { font-size:12px; color:#8b949e; font-family:Consolas,monospace; }
  .cat .size { font-family:Consolas,monospace; font-size:14px; color:#d29922; white-space:nowrap; }
  .summary { margin:14px 0; padding:12px 14px; background:rgba(31,111,235,.1); border:1px solid rgba(56,139,253,.35); border-radius:10px; color:#79c0ff; font-size:14.5px; display:none; }
  .log { background:#010409; border:1px solid #30363d; border-radius:8px; padding:12px; font-family:Consolas,monospace; font-size:12px; color:#7ee787; max-height:160px; overflow:auto; white-space:pre-wrap; margin-top:14px; display:none; }
  .spin { color:#8b949e; font-size:13px; margin-top:10px; }
</style></head><body>
<div class="wrap">
<div class="card">
  <h1>Temp Cleaner</h1>
  <div class="sub">Сначала считаем, сколько освободится — чистим только отмеченное · всё локально (127.0.0.1)</div>
  <button class="go" id="analyze" onclick="analyze()">Посчитать мусор</button>
  <button class="danger" id="clean" onclick="clean()" style="display:none">Очистить отмеченное</button>
  <div class="spin" id="spin"></div>
  <div class="summary" id="summary"></div>
</div>
<div class="card" id="cats" style="display:none"></div>
<div class="card"><div class="log" id="log"></div></div>
</div>
<script>
let CATS = [];
async function analyze(){
  document.getElementById('spin').textContent = 'Считаю размеры...';
  document.getElementById('analyze').disabled = true;
  const r = await (await fetch('/api/analyze', {method:'POST'})).json();
  CATS = r.categories;
  document.getElementById('spin').textContent = '';
  document.getElementById('analyze').disabled = false;
  renderCats();
}
function fmt(n){ if(n>1073741824) return (n/1073741824).toFixed(1)+' ГБ'; if(n>1048576) return (n/1048576).toFixed(1)+' МБ'; if(n>1024) return (n/1024).toFixed(0)+' КБ'; return n+' Б'; }
function renderCats(){
  const box = document.getElementById('cats');
  box.style.display = 'block';
  box.innerHTML = CATS.map(c =>
    `<div class="cat"><input type="checkbox" id="c_${c.id}" ${c.exists && c.size > 0 ? 'checked' : ''} ${!c.exists ? 'disabled' : ''}>` +
    `<div class="info"><div class="name">${c.name}</div><div class="desc">${c.desc}</div></div>` +
    `<div class="size">${c.exists ? fmt(c.size) : 'нет'}</div></div>`).join('');
  const total = CATS.reduce((a,c) => a + (c.exists ? c.size : 0), 0);
  const s = document.getElementById('summary');
  s.style.display = 'block';
  s.textContent = `Всего можно освободить: ${fmt(total)}`;
  document.getElementById('clean').style.display = 'inline-block';
}
async function clean(){
  const ids = CATS.filter(c => document.getElementById('c_' + c.id).checked).map(c => c.id);
  if(!ids.length) return;
  if(!confirm('Очистить выбранные категории? Заблокированные файлы будут пропущены.')) return;
  document.getElementById('clean').disabled = true;
  document.getElementById('spin').textContent = 'Чищу...';
  const r = await (await fetch('/api/clean', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({ids})})).json();
  document.getElementById('clean').disabled = false;
  document.getElementById('spin').textContent = '';
  const logBox = document.getElementById('log');
  logBox.style.display = 'block';
  logBox.textContent = r.log.join('\n');
  const s = document.getElementById('summary');
  s.textContent = `Освобождено: ${fmt(r.freed)}${r.errors ? ' (пропущено заблокированных объектов: ' + r.errors + ')' : ''}`;
  analyze();
}
setInterval(()=>fetch('/api/heartbeat'), 3000);
analyze();
</script></body></html>"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, data, ctype="application/json; charset=utf-8"):
        if isinstance(data, str):
            data = data.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj):
        self._send(json.dumps(obj, ensure_ascii=False))

    def _body(self):
        n = int(self.headers.get("Content-Length", 0) or 0)
        return json.loads(self.rfile.read(n).decode("utf-8")) if n else {}

    def do_GET(self):
        global last_heartbeat
        path = self.path.split("?")[0]
        if path == "/":
            last_heartbeat = time.time()
            self._send(HTML, "text/html; charset=utf-8")
        elif path == "/api/heartbeat":
            last_heartbeat = time.time()
            self._json({"ok": True})
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        path = self.path.split("?")[0]

        if path == "/api/analyze":
            result = []
            for c in categories():
                exists = os.path.isdir(c["path"])
                size = dir_size(c["path"])[0] if exists else 0
                result.append({**c, "exists": exists, "size": size})
            self._json({"categories": result})

        elif path == "/api/clean":
            req = self._body()
            ids = set(req.get("ids", []))
            state["log"] = []
            freed_total, errors_total = 0, 0
            for c in categories():
                if c["id"] not in ids or not os.path.isdir(c["path"]):
                    continue
                log(f"Чищу: {c['name']}...")
                freed, skipped = clean_dir(c["path"])
                freed_total += freed
                errors_total += len(skipped)
                log(f"  ✔ {c['name']}: освобождено {fmt_size(freed)}"
                    + (f", пропущено объектов: {len(skipped)}" if skipped else ""))
                for name, reason in skipped[:10]:
                    log(f"    ⤷ {name}" + (f" ({reason})" if reason else ""))
                if len(skipped) > 10:
                    log(f"    ⤷ ...и ещё {len(skipped) - 10}")
            log(f"Готово. Всего освобождено: {fmt_size(freed_total)}")
            self._json({"freed": freed_total, "errors": errors_total, "log": state["log"]})

        else:
            self.send_response(404)
            self.end_headers()


def main():
    ensure_admin()
    hide_console()
    if not os.environ.get("EMBEDDED"):
        webbrowser.open(f"http://localhost:{PORT}")

    def watchdog():
        while True:
            time.sleep(3)
            if time.time() - last_heartbeat > HEARTBEAT_TIMEOUT_SEC:
                os._exit(0)

    threading.Thread(target=watchdog, daemon=True).start()
    ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()


if __name__ == "__main__":
    main()
