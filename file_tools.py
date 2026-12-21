# -*- coding: utf-8 -*-
"""
File Tools — Файловый центр: дубли, переименование, очистка — всё в одном окне.
Веб-интерфейс: http://localhost:5041
Закрыли вкладку — хаб и все утилиты выключаются сами (heartbeat, ~15 сек).
"""
import ctypes
import json
import os
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

PORT = 5041
HEARTBEAT_TIMEOUT_SEC = 15
last_heartbeat = time.time()

TOOLS = {
    "dup": {"name": "Duplicate Finder", "port": 5030, "script": "duplicate_finder.py"},
    "ren": {"name": "Batch Renamer", "port": 5031, "script": "batch_renamer.py"},
    "cln": {"name": "Temp Cleaner", "port": 5032, "script": "temp_cleaner.py"},
    "pdf": {"name": "PDF ↔ DOCX", "port": 5045, "script": "pdf_docx_converter.py", "urlfile": True},
    "meta": {"name": "Meta Cleaner", "port": 5046, "script": "office_meta_cleaner.py", "urlfile": True},
    "enc": {"name": "Encoding Converter", "port": 5033, "script": "encoding_converter.py"},
    "spl": {"name": "File Splitter", "port": 5034, "script": "file_splitter.py"}
}
procs = {}
procs_lock = threading.Lock()


def hide_console():
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


def port_open(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.3)
        return s.connect_ex(("127.0.0.1", port)) == 0


def ensure_running(key):
    """Запускает утилиту, если её порт ещё не отвечает."""
    tool = TOOLS[key]
    if port_open(tool["port"]):
        return True
    script = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "tools", tool["script"])
    if not os.path.isfile(script):
        raise FileNotFoundError(
            "Папка tools не найдена рядом с лаунчером. Похоже, файл запущен "
            "прямо из архива - распакуйте ZIP целиком и запускайте из папки.")
    env = dict(os.environ, EMBEDDED="1", EMBED_PORT=str(tool["port"]))
    kwargs = {"env": env, "cwd": os.path.dirname(script),
              "creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0)}
    proc = subprocess.Popen([sys.executable, script], **kwargs)
    with procs_lock:
        procs[key] = proc
    for _ in range(40):  # до 20 сек на старт
        time.sleep(0.5)
        if port_open(tool["port"]):
            return True
    return False


def tool_url(key):
    """URL для iframe. Если утилита пишет _url_<port>.txt (со своим токеном) — берём его."""
    tool = TOOLS[key]
    url_file = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "tools", "_url_%d.txt" % tool["port"])
    if tool.get("urlfile") and os.path.exists(url_file):
        try:
            with open(url_file, encoding="utf-8") as fh:
                return fh.read().strip()
        except OSError:
            pass
    return "http://127.0.0.1:%d" % tool["port"]


def kill_children():
    with procs_lock:
        for proc in procs.values():
            try:
                proc.kill()
            except Exception:
                pass


HTML = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>File Tools</title>
<style>
  * { margin:0; padding:0; box-sizing:border-box; font-family:'Segoe UI',system-ui,sans-serif; }
  body { height:100vh; display:flex; background:#0d1117; color:#e6edf3; overflow:hidden; }
  .side { width:240px; flex-shrink:0; background:rgba(22,27,34,.95); border-right:1px solid #30363d; padding:18px 12px; display:flex; flex-direction:column; gap:6px; }
  .logo { font-size:17px; font-weight:700; color:#79c0ff; padding:6px 10px 16px; }
  .item { display:flex; align-items:center; gap:10px; padding:11px 12px; border-radius:10px; cursor:pointer; color:#c9d1d9; font-size:14px; border:1px solid transparent; }
  .item:hover { background:#21262d; }
  .item.active { background:rgba(31,111,235,.15); border-color:#388bfd; color:#79c0ff; }
  .dot { width:8px; height:8px; border-radius:50%; background:#484f58; flex-shrink:0; }
  .dot.on { background:#3fb950; box-shadow:0 0 6px #3fb950; }
  .hint { margin-top:auto; padding:10px; color:#8b949e; font-size:11.5px; line-height:1.5; }
  iframe { flex:1; border:none; background: radial-gradient(1200px 600px at 20% 10%, #1b2a4a 0%, #0d1117 55%); }
</style></head><body>
<div class="side">
  <div class="logo">File Tools</div>
  <div class="item" id="item-dup" onclick="pick('dup', 5030)"><span class="dot"></span>Duplicate Finder</div>
  <div class="item" id="item-ren" onclick="pick('ren', 5031)"><span class="dot"></span>Batch Renamer</div>
  <div class="item" id="item-cln" onclick="pick('cln', 5032)"><span class="dot"></span>Temp Cleaner</div>
  <div class="item" id="item-pdf" onclick="pick('pdf', 5045)"><span class="dot"></span>PDF ↔ DOCX</div>
  <div class="item" id="item-meta" onclick="pick('meta', 5046)"><span class="dot"></span>Meta Cleaner</div>
  <div class="item" id="item-enc" onclick="pick('enc', 5033)"><span class="dot"></span>Encoding Converter</div>
  <div class="item" id="item-spl" onclick="pick('spl', 5034)"><span class="dot"></span>File Splitter</div>
  <div class="hint">Все утилиты — локально (127.0.0.1).<br>Закрыли вкладку — всё выключается само.</div>
</div>
<iframe id="frame"></iframe>
<script>
async function pick(key, port) {
  document.querySelectorAll('.item').forEach(el => el.classList.remove('active'));
  document.getElementById('item-' + key).classList.add('active');
  document.querySelectorAll('.dot').forEach(d => d.className = 'dot');
  const r = await (await fetch('/api/start', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({key})})).json();
  if(r.ok) {
    document.getElementById('frame').src = r.url || ('http://127.0.0.1:' + port);
    document.querySelector('#item-' + key + ' .dot').className = 'dot on';
  } else {
    alert('Не удалось запустить: ' + (r.error || ''));
  }
}
setInterval(() => fetch('/api/heartbeat'), 3000);
pick('dup', 5030);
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
        if path == "/api/start":
            n = int(self.headers.get("Content-Length", 0) or 0)
            req = json.loads(self.rfile.read(n).decode("utf-8")) if n else {}
            key = req.get("key", "")
            if key not in TOOLS:
                self._json({"ok": False, "error": "unknown tool"})
                return
            try:
                ok = ensure_running(key)
                self._json({"ok": ok, "url": tool_url(key) if ok else ""})
            except Exception as exc:
                self._json({"ok": False, "error": str(exc)[:200]})
        else:
            self.send_response(404)
            self.end_headers()


def main():
    hide_console()
    server = None
    port = PORT
    for cand in range(PORT, PORT + 5):
        try:
            server = ThreadingHTTPServer(("127.0.0.1", cand), Handler)
            port = cand
            break
        except OSError:
            continue
    if server is None:
        raise SystemExit(f"Порты {PORT}-{PORT + 4} заняты - закройте лишние копии")
    webbrowser.open(f"http://localhost:{port}")

    def watchdog():
        while True:
            time.sleep(3)
            if time.time() - last_heartbeat > HEARTBEAT_TIMEOUT_SEC:
                kill_children()
                os._exit(0)

    threading.Thread(target=watchdog, daemon=True).start()
    server.serve_forever()


if __name__ == "__main__":
    main()
