# -*- coding: utf-8 -*-
"""
Batch Renamer — массовое переименование файлов по шаблону с предпросмотром.
Веб-интерфейс: http://localhost:5031
Закрыли вкладку — утилита выключается сама (heartbeat, ~15 сек).
"""
import ctypes
import json
import os
import re
import sys
import threading
import time
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PORT = 5031
HEARTBEAT_TIMEOUT_SEC = 15
last_heartbeat = time.time()


def hide_console():
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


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
            parent=root, title="Выберите папку с файлами")
        root.destroy()
        return path.replace("/", "\\")
    except Exception:
        return ""


def make_preview(folder, pattern, start, replace_from, replace_to, exts, use_date):
    """Список (старое, новое) имен для файлов папки."""
    if not os.path.isdir(folder):
        return None, "Папка не найдена"
    exts = [e.strip().lower().lstrip(".") for e in exts.split(",") if e.strip()]
    rows = []
    try:
        names = sorted(os.listdir(folder))
    except OSError as exc:
        return None, str(exc)
    counter = start
    for fn in names:
        full = os.path.join(folder, fn)
        if not os.path.isfile(full):
            continue
        stem, dot, ext = fn.rpartition(".")
        if not dot:
            stem, ext = fn, ""
        if exts and ext.lower() not in exts:
            continue
        new_stem = stem
        if replace_from:
            new_stem = new_stem.replace(replace_from, replace_to)
        date_str = ""
        if use_date:
            date_str = datetime.fromtimestamp(os.path.getmtime(full)).strftime("%Y-%m-%d")
        new_name = (pattern
                    .replace("{name}", new_stem)
                    .replace("{n}", str(counter))
                    .replace("{n3}", f"{counter:03d}")
                    .replace("{ext}", ext)
                    .replace("{date}", date_str))
        # запрещённые символы Windows
        new_name = re.sub(r'[<>:"/\\|?*]', "_", new_name)
        if ext and "{ext}" not in pattern and not new_name.lower().endswith("." + ext.lower()):
            new_name += "." + ext
        rows.append({"old": fn, "new": new_name, "changed": fn != new_name})
        counter += 1
    return rows, None


HTML = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>Batch Renamer</title>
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
  .row2 { display:flex; gap:10px; } .row2 > div { flex:1; }
  .hint { color:#8b949e; font-size:12.5px; margin:-6px 0 12px; }
  .hint code { color:#79c0ff; background:#0d1117; padding:1px 6px; border-radius:4px; }
  .chk { display:flex; align-items:center; gap:8px; margin-bottom:14px; color:#c9d1d9; font-size:14px; }
  .chk input { width:16px; height:16px; accent-color:#388bfd; }
  button.go { padding:11px 22px; border:none; border-radius:10px; font-size:14px; font-weight:600; cursor:pointer; color:#fff; background:linear-gradient(135deg,#1f6feb,#388bfd); margin-right:8px; }
  button.go:hover { background:linear-gradient(135deg,#388bfd,#58a6ff); }
  button.browse { padding:9px 14px; background:#21262d; border:1px solid #30363d; border-radius:8px; color:#c9d1d9; font-size:14px; cursor:pointer; margin-bottom:12px; }
  button.browse:hover { background:#30363d; }
  .folder-row { display:flex; gap:8px; } .folder-row input { flex:1; }
  button.danger { padding:11px 18px; background:rgba(248,81,73,.15); border:1px solid rgba(248,81,73,.4); border-radius:10px; color:#f85149; font-size:14px; font-weight:600; cursor:pointer; }
  button.danger:hover { background:rgba(248,81,73,.3); }
  .err { color:#f85149; font-size:14px; margin-top:10px; }
  .ok-msg { color:#3fb950; font-size:14px; margin-top:10px; }
  table { width:100%; border-collapse:collapse; font-size:13px; table-layout:fixed; }
  th { text-align:left; color:#8b949e; font-weight:600; font-size:11.5px; text-transform:uppercase; letter-spacing:.5px; padding:8px 6px; border-bottom:1px solid #30363d; }
  td { padding:6px; border-bottom:1px solid #21262d; font-family:Consolas,monospace; font-size:12.5px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
  tr.changed td { color:#3fb950; }
  tr.same td { color:#8b949e; }
  .empty { color:#8b949e; text-align:center; padding:20px; }
</style></head><body>
<div class="wrap">
<div class="card">
  <h1>Batch Renamer</h1>
  <div class="sub">Массовое переименование с предпросмотром · всё локально (127.0.0.1)</div>
  <label>Папка с файлами</label>
  <div class="folder-row"><input type="text" id="folder" placeholder="C:\Users\...\Photos">
  <button class="browse" onclick="browse()">📁 Обзор</button></div>
  <label>Шаблон нового имени</label>
  <input type="text" id="pattern" value="{name}_{n3}">
  <div class="hint">Плейсхолдеры: <code>{name}</code> — старое имя, <code>{n}</code> — номер, <code>{n3}</code> — номер 001, <code>{date}</code> — дата файла, <code>{ext}</code> — расширение</div>
  <div class="row2">
    <div><label>Заменить в имени (что)</label><input type="text" id="rfrom" placeholder="пробел"></div>
    <div><label>На что</label><input type="text" id="rto" placeholder="_"></div>
  </div>
  <div class="row2">
    <div><label>Начать нумерацию с</label><input type="number" id="start" value="1"></div>
    <div><label>Только расширения (через запятую, пусто = все)</label><input type="text" id="exts" placeholder="jpg, png"></div>
  </div>
  <div class="chk"><input type="checkbox" id="usedate"><span>Подставлять дату изменения файла ({date})</span></div>
  <button class="go" onclick="preview()">Предпросмотр</button>
  <button class="danger" id="apply" onclick="apply()" style="display:none">Переименовать</button>
  <div class="err" id="err"></div>
  <div class="ok-msg" id="okmsg"></div>
</div>
<div class="card" id="out"><div class="empty">Предпросмотр появится здесь</div></div>
</div>
<script>
let ROWS = [];
async function browse(){
  const r = await (await fetch('/api/browse', {method:'POST'})).json();
  if(r.folder) document.getElementById('folder').value = r.folder;
}
function params(){
  return { folder: document.getElementById('folder').value.trim(),
           pattern: document.getElementById('pattern').value,
           start: +document.getElementById('start').value || 1,
           replace_from: document.getElementById('rfrom').value,
           replace_to: document.getElementById('rto').value,
           exts: document.getElementById('exts').value,
           use_date: document.getElementById('usedate').checked };
}
async function preview(){
  document.getElementById('err').textContent = '';
  document.getElementById('okmsg').textContent = '';
  const r = await (await fetch('/api/preview', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify(params())})).json();
  if(r.error){ document.getElementById('err').textContent = r.error; return; }
  ROWS = r.rows;
  const box = document.getElementById('out');
  if(!ROWS.length){ box.innerHTML = '<div class="empty">Файлов по фильтру нет</div>'; document.getElementById('apply').style.display='none'; return; }
  const changed = ROWS.filter(x => x.changed).length;
  document.getElementById('apply').style.display = changed ? 'inline-block' : 'none';
  box.innerHTML = `<div style="color:#8b949e;font-size:13px;margin-bottom:10px">Файлов: ${ROWS.length}, переименуется: ${changed}</div>` +
    '<table><tr><th>Старое имя</th><th>Новое имя</th></tr>' +
    ROWS.map(x => `<tr class="${x.changed?'changed':'same'}"><td title="${esc(x.old)}">${esc(x.old)}</td><td title="${esc(x.new)}">${esc(x.new)}</td></tr>`).join('') + '</table>';
}
function esc(s){ return (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;'); }
async function apply(){
  const changed = ROWS.filter(x => x.changed).length;
  if(!confirm(`Переименовать ${changed} файл(ов)?`)) return;
  const r = await (await fetch('/api/apply', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify(params())})).json();
  if(r.error){ document.getElementById('err').textContent = r.error; return; }
  document.getElementById('okmsg').textContent = r.message;
  preview();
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
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        path = self.path.split("?")[0]
        req = self._body()
        args = (req.get("folder", "").strip(), req.get("pattern", "{name}"),
                int(req.get("start", 1) or 1), req.get("replace_from", ""),
                req.get("replace_to", ""), req.get("exts", ""),
                bool(req.get("use_date")))

        if path == "/api/browse":
            self._json({"folder": browse_folder()})

        elif path == "/api/preview":
            rows, err = make_preview(*args)
            if err:
                self._json({"error": err})
            else:
                self._json({"rows": rows[:2000]})

        elif path == "/api/apply":
            folder = args[0]
            rows, err = make_preview(*args)
            if err:
                self._json({"error": err})
                return
            done, errors = 0, []
            # два прохода: сначала во временные имена (защита от коллизий), потом в целевые
            temp_map = []
            for r in rows:
                if not r["changed"]:
                    continue
                src = os.path.join(folder, r["old"])
                tmp = os.path.join(folder, f".__renamer_{done}_{r['new']}")
                try:
                    os.rename(src, tmp)
                    temp_map.append((tmp, os.path.join(folder, r["new"])))
                    done += 1
                except OSError as exc:
                    errors.append(f"{r['old']}: {exc}")
            for tmp, dst in temp_map:
                try:
                    os.rename(tmp, dst)
                except OSError as exc:
                    errors.append(f"{os.path.basename(dst)}: {exc}")
            msg = f"Переименовано: {done}"
            if errors:
                msg += f", ошибок: {len(errors)} ({'; '.join(errors[:3])})"
            self._json({"ok": not errors, "message": msg})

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
