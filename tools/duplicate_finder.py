# -*- coding: utf-8 -*-
"""
Duplicate Finder — поиск дублей файлов по размеру и SHA-256.
Веб-интерфейс: http://localhost:5030
Закрыли вкладку — утилита выключается сама (heartbeat, ~15 сек).
"""
import ctypes
import hashlib
import json
import os
import sys
import threading
import time
import webbrowser
from collections import defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PORT = 5030
HEARTBEAT_TIMEOUT_SEC = 15
last_heartbeat = time.time()

state = {"running": False, "progress": 0, "scanned": 0, "groups": [], "log": [], "error": ""}


def hide_console():
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


def log(msg):
    state["log"].append(msg)
    state["log"] = state["log"][-300:]


def _force_dialog_topmost():
    """Windows не даёт фоновому процессу вывести окно наперёд —
    находим окно диалога и сами делаем его поверх всех."""
    import ctypes
    titles = ("Обзор папок", "Browse For Folder",
              "Выберите папку для сканирования", "Выберите папку с файлами")
    u32 = ctypes.windll.user32
    for _ in range(600):
        for title in titles:
            hwnd = u32.FindWindowW(None, title)
            if hwnd:
                u32.SetWindowPos(hwnd, -1, 0, 0, 0, 0, 0x3)  # HWND_TOPMOST
                u32.SetForegroundWindow(hwnd)
                return
        time.sleep(0.05)


def browse_folder():
    """Нативный диалог выбора папки через tkinter — принудительно поверх окон."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        threading.Thread(target=_force_dialog_topmost, daemon=True).start()
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        root.update()
        path = filedialog.askdirectory(
            parent=root, title="Выберите папку для сканирования")
        root.destroy()
        return path.replace("/", "\\")
    except Exception:
        return ""


def fmt_size(n):
    for unit in ["Б", "КБ", "МБ", "ГБ"]:
        if n < 1024 or unit == "ГБ":
            return f"{n:.1f} {unit}" if unit != "Б" else f"{n} {unit}"
        n /= 1024


def file_hash(path, chunk=1024 * 1024):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while True:
            data = fh.read(chunk)
            if not data:
                break
            h.update(data)
    return h.hexdigest()


def run_scan(folder, min_size_kb):
    state.update(running=True, progress=0, scanned=0, groups=[], log=[], error="")
    if not os.path.isdir(folder):
        state["error"] = "Папка не найдена"
        state["running"] = False
        return
    log(f"Сканирую {folder} ...")

    # проход 1: группируем по размеру
    by_size = defaultdict(list)
    min_size = max(0, min_size_kb) * 1024
    try:
        for root, _dirs, files in os.walk(folder):
            for fn in files:
                full = os.path.join(root, fn)
                try:
                    size = os.path.getsize(full)
                except OSError:
                    continue
                if size >= min_size:
                    by_size[size].append(full)
                state["scanned"] += 1
                if state["scanned"] % 500 == 0:
                    log(f"...просмотрено файлов: {state['scanned']}")
    except OSError as exc:
        state["error"] = str(exc)
        state["running"] = False
        return

    candidates = [(s, paths) for s, paths in by_size.items() if len(paths) > 1]
    total_hash = sum(len(p) for _, p in candidates)
    log(f"Файлов всего: {state['scanned']}. Кандидатов по размеру: {total_hash} — считаю хеши...")

    # проход 2: хеши
    by_hash = defaultdict(list)
    done = 0
    for _size, paths in candidates:
        for path in paths:
            try:
                by_hash[file_hash(path)].append(path)
            except OSError:
                pass
            done += 1
            if total_hash:
                state["progress"] = round(done * 100 / total_hash)

    groups = []
    for h, paths in by_hash.items():
        if len(paths) > 1:
            size = os.path.getsize(paths[0])
            groups.append({"hash": h[:12], "size": size,
                           "wasted": size * (len(paths) - 1),
                           "files": sorted(paths)})
    groups.sort(key=lambda g: -g["wasted"])
    state["groups"] = groups
    wasted = sum(g["wasted"] for g in groups)
    log(f"Готово: групп дублей — {len(groups)}, зря занято — {fmt_size(wasted)}")
    state["progress"] = 100
    state["running"] = False


HTML = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>Duplicate Finder</title>
<style>
  * { margin:0; padding:0; box-sizing:border-box; font-family:'Segoe UI',system-ui,sans-serif; }
  body { min-height:100vh; background: radial-gradient(1200px 600px at 20% 10%, #1b2a4a 0%, #0d1117 55%); color:#e6edf3; padding:24px; display:flex; justify-content:center; }
  .wrap { width:100%; max-width:900px; }
  .card { background:rgba(22,27,34,.92); border:1px solid #30363d; border-radius:16px; padding:28px; box-shadow:0 20px 60px rgba(0,0,0,.5); backdrop-filter:blur(8px); margin-bottom:16px; overflow:hidden; }
  h1 { font-size:22px; color:#79c0ff; margin-bottom:4px; }
  .sub { color:#8b949e; font-size:13px; margin-bottom:20px; }
  label { font-size:12px; color:#8b949e; text-transform:uppercase; letter-spacing:.5px; display:block; margin-bottom:6px; }
  input[type=text], input[type=number] { width:100%; padding:9px 12px; background:#0d1117; border:1px solid #30363d; border-radius:8px; color:#e6edf3; font-size:14px; font-family:Consolas,monospace; margin-bottom:12px; }
  input:focus { outline:none; border-color:#388bfd; }
  .row2 { display:flex; gap:10px; } .row2 > div { flex:3; } .row2 > div.small { flex:1; }
  button.go { padding:11px 22px; border:none; border-radius:10px; font-size:14px; font-weight:600; cursor:pointer; color:#fff; background:linear-gradient(135deg,#1f6feb,#388bfd); margin-right:8px; }
  button.go:hover:not(:disabled) { background:linear-gradient(135deg,#388bfd,#58a6ff); }
  button.go:disabled { opacity:.5; cursor:not-allowed; }
  button.browse { padding:9px 14px; background:#21262d; border:1px solid #30363d; border-radius:8px; color:#c9d1d9; font-size:14px; cursor:pointer; margin-bottom:12px; }
  button.browse:hover { background:#30363d; }
  .folder-row { display:flex; gap:8px; } .folder-row input { flex:1; }
  button.danger { padding:11px 18px; background:rgba(248,81,73,.15); border:1px solid rgba(248,81,73,.4); border-radius:10px; color:#f85149; font-size:14px; font-weight:600; cursor:pointer; }
  button.danger:hover { background:rgba(248,81,73,.3); }
  .bar { height:6px; background:#21262d; border-radius:3px; overflow:hidden; margin:14px 0; display:none; }
  .bar > div { height:100%; background:linear-gradient(90deg,#1f6feb,#58a6ff); width:0%; transition:width .2s; }
  .log { background:#010409; border:1px solid #30363d; border-radius:8px; padding:12px; font-family:Consolas,monospace; font-size:12px; color:#7ee787; max-height:130px; overflow:auto; white-space:pre-wrap; }
  .group { border:1px solid #30363d; border-radius:10px; padding:12px 14px; margin-top:10px; }
  .group h3 { font-size:13.5px; color:#d29922; font-family:Consolas,monospace; margin-bottom:8px; }
  .file { display:flex; align-items:center; gap:8px; padding:5px 0; font-family:Consolas,monospace; font-size:12.5px; border-bottom:1px solid #21262d; }
  .file:last-child { border-bottom:none; }
  .file .path { flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
  .file input[type=checkbox] { width:16px; height:16px; accent-color:#f85149; }
  .keep { color:#3fb950; font-size:11px; }
  .err { color:#f85149; font-size:14px; margin-top:10px; }
  .summary { color:#79c0ff; font-size:14px; margin-top:14px; }
  .empty { color:#8b949e; text-align:center; padding:20px; }
</style></head><body>
<div class="wrap">
<div class="card">
  <h1>Duplicate Finder</h1>
  <div class="sub">Дубли по размеру + SHA-256. Удаляются только отмеченные копии · всё локально (127.0.0.1)</div>
  <div class="row2">
    <div><label>Папка для сканирования</label>
      <div class="folder-row"><input type="text" id="folder" placeholder="C:\Users\...\Downloads">
      <button class="browse" onclick="browse()">📁 Обзор</button></div></div>
    <div class="small"><label>Мин. размер, КБ</label>
      <input type="number" id="minsize" value="1" min="0"></div>
  </div>
  <button class="go" id="go" onclick="start()">Найти дубли</button>
  <button class="danger" id="del" onclick="deleteMarked()" style="display:none">Удалить отмеченные</button>
  <div class="err" id="err"></div>
  <div class="bar" id="bar"><div id="barfill"></div></div>
  <div class="log" id="log">Готов к работе.&#10;</div>
  <div class="summary" id="summary"></div>
</div>
<div class="card" id="out"><div class="empty">Группы дублей появятся здесь</div></div>
</div>
<script>
let timer = null;
async function browse(){
  const r = await (await fetch('/api/browse', {method:'POST'})).json();
  if(r.folder) document.getElementById('folder').value = r.folder;
}
async function start(){
  const folder = document.getElementById('folder').value.trim();
  if(!folder){ document.getElementById('err').textContent = 'Укажите папку'; return; }
  document.getElementById('err').textContent = '';
  document.getElementById('out').innerHTML = '<div class="empty">Сканирую...</div>';
  document.getElementById('del').style.display = 'none';
  await fetch('/api/scan', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({folder, min_size_kb: +document.getElementById('minsize').value || 0})});
  document.getElementById('go').disabled = true;
  document.getElementById('bar').style.display = 'block';
  timer = setInterval(poll, 500);
}
async function poll(){
  const r = await (await fetch('/api/status')).json();
  document.getElementById('barfill').style.width = r.progress + '%';
  document.getElementById('log').textContent = r.log.join('\n');
  document.getElementById('log').scrollTop = 1e9;
  if(r.error){ document.getElementById('err').textContent = r.error; }
  if(!r.running){ clearInterval(timer); document.getElementById('go').disabled = false; render(r.groups); }
}
function esc(s){ return (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;'); }
function fmt(n){ if(n>1073741824) return (n/1073741824).toFixed(1)+' ГБ'; if(n>1048576) return (n/1048576).toFixed(1)+' МБ'; if(n>1024) return (n/1024).toFixed(1)+' КБ'; return n+' Б'; }
function render(groups){
  const box = document.getElementById('out');
  if(!groups.length){ box.innerHTML = '<div class="empty">Дублей не найдено 🎉</div>'; document.getElementById('summary').textContent=''; return; }
  const wasted = groups.reduce((a,g)=>a+g.wasted,0);
  document.getElementById('summary').textContent = `Групп: ${groups.length} · зря занято: ${fmt(wasted)} · отметьте лишние копии для удаления`;
  document.getElementById('del').style.display = 'inline-block';
  box.innerHTML = groups.map((g, gi) =>
    `<div class="group"><h3>#${g.hash} · ${fmt(g.size)} × ${g.files.length} копий</h3>` +
    g.files.map((f, fi) =>
      `<div class="file"><input type="checkbox" class="dup" value="${esc(f)}" ${fi===0?'disabled':''}>` +
      `<span class="path" title="${esc(f)}">${esc(f)}</span>${fi===0?'<span class="keep">оригинал</span>':''}</div>`).join('') +
    '</div>').join('');
}
async function deleteMarked(){
  const files = [...document.querySelectorAll('.dup:checked')].map(c => c.value);
  if(!files.length){ document.getElementById('err').textContent = 'Ничего не отмечено'; return; }
  if(!confirm(`Удалить ${files.length} файл(ов)? Оригиналы останутся.`)) return;
  const r = await (await fetch('/api/delete', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({files})})).json();
  document.getElementById('err').textContent = r.message;
  document.getElementById('err').style.color = r.ok ? '#3fb950' : '#f85149';
  start();
}
setInterval(()=>fetch('/api/heartbeat'), 3000);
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
        elif path == "/api/status":
            self._json(state)
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        path = self.path.split("?")[0]
        req = self._body()

        if path == "/api/scan":
            if state["running"]:
                self._json({"error": "Сканирование уже идёт"})
                return
            folder = req.get("folder", "").strip()
            threading.Thread(target=run_scan,
                             args=(folder, int(req.get("min_size_kb", 0) or 0)),
                             daemon=True).start()
            self._json({"ok": True})

        elif path == "/api/browse":
            self._json({"folder": browse_folder()})

        elif path == "/api/delete":
            files = req.get("files", [])
            deleted, errors = 0, 0
            for f in files[:500]:
                try:
                    if os.path.isfile(f):
                        os.remove(f)
                        deleted += 1
                except OSError:
                    errors += 1
            msg = f"Удалено: {deleted}" + (f", ошибок: {errors}" if errors else "")
            self._json({"ok": errors == 0, "message": msg})

        else:
            self.send_response(404)
            self.end_headers()


def main():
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
