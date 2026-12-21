# -*- coding: utf-8 -*-
"""
File Splitter — разрезание больших файлов на части и склейка обратно.
Веб-интерфейс: http://localhost:5034
Закрыли вкладку — утилита выключается сама (heartbeat, ~15 сек).
"""
import argparse
import ctypes
import json
import os
import re
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

DEFAULT_PORT = 5034
PORT = int(os.environ.get("EMBED_PORT", str(DEFAULT_PORT)))
HEARTBEAT_TIMEOUT_SEC = 15
last_heartbeat = time.time()

job = {"running": False, "done": False, "mode": "", "total": 0, "processed": 0,
       "parts": [], "output": "", "error": ""}


def hide_console():
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


def split_file(path, part_mb):
    job.update(running=True, done=False, mode="split", total=os.path.getsize(path),
               processed=0, parts=[], output="", error="")
    part_size = part_mb * 1024 * 1024
    index = 1
    try:
        with open(path, "rb") as src:
            while True:
                chunk = src.read(part_size)
                if not chunk:
                    break
                part_path = f"{path}.part{index:03d}"
                with open(part_path, "wb") as dst:
                    dst.write(chunk)
                job["parts"].append(part_path)
                job["processed"] += len(chunk)
                index += 1
        job["output"] = f"{len(job['parts'])} частей рядом с исходным файлом"
    except OSError as exc:
        job["error"] = str(exc)
    job.update(running=False, done=True)


PART_RX = re.compile(r"^(?P<base>.+)\.part(?P<num>\d{3,})$")


def join_parts(first_part):
    m = PART_RX.match(first_part)
    if not m:
        job.update(running=False, done=True, error="Это не первая часть вида file.part001")
        return
    base = m.group("base")
    out_path = base + ".joined" if os.path.exists(base) else base
    if os.path.splitext(base)[1] == ".joined":
        out_path = base + ".restored"
    job.update(running=True, done=False, mode="join", total=0, processed=0,
               parts=[], output="", error="")
    try:
        index = 1
        parts = []
        while True:
            candidate = f"{base}.part{index:03d}"
            if not os.path.isfile(candidate):
                break
            parts.append(candidate)
            index += 1
        if not parts:
            raise OSError("Рядом не найдено ни одной части")
        job["total"] = sum(os.path.getsize(p) for p in parts)
        with open(out_path, "wb") as dst:
            for part in parts:
                with open(part, "rb") as src:
                    while True:
                        chunk = src.read(4 * 1024 * 1024)
                        if not chunk:
                            break
                        dst.write(chunk)
                        job["processed"] += len(chunk)
                job["parts"].append(part)
        job["output"] = out_path
    except OSError as exc:
        job["error"] = str(exc)
    job.update(running=False, done=True)


HTML = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>File Splitter</title>
<style>
  * { margin:0; padding:0; box-sizing:border-box; font-family:'Segoe UI',system-ui,sans-serif; }
  body { background:#0d1117; color:#e6edf3; padding:24px; }
  .card { max-width:860px; margin:0 auto 16px; background:#161b22; border:1px solid #30363d; border-radius:12px; padding:20px 22px; }
  h1 { font-size:19px; color:#79c0ff; margin-bottom:4px; }
  .sub { color:#8b949e; font-size:13px; margin-bottom:14px; }
  label { display:block; font-size:12.5px; color:#8b949e; margin:12px 0 4px; }
  input[type=text] { width:100%; background:#0d1117; border:1px solid #30363d; border-radius:8px; color:#e6edf3; padding:9px 12px; font-size:13.5px; font-family:Consolas,monospace; outline:none; }
  input[type=text]:focus { border-color:#388bfd; }
  button { background:#21262d; color:#c9d1d9; border:1px solid #30363d; border-radius:8px; padding:9px 16px; font-size:13.5px; cursor:pointer; margin-top:12px; }
  button.go { background:#1f6feb; border-color:#388bfd; color:#fff; font-weight:600; }
  button:hover { filter:brightness(1.15); }
  .err { color:#f85149; font-size:13px; margin-top:10px; }
  .okbox { background:rgba(63,185,80,.12); border:1px solid #238636; color:#3fb950; border-radius:8px; padding:9px 12px; font-size:13px; margin-top:12px; }
  .bar { height:8px; background:#21262d; border-radius:4px; overflow:hidden; margin-top:12px; }
  .bar > div { height:100%; background:#1f6feb; width:0; transition:width .3s; }
  .mono { font-family:Consolas,monospace; }
  .log { max-height:180px; overflow:auto; font-size:12px; margin-top:10px; }
</style></head><body>

<div class="card">
  <h1>Разрезать файл</h1>
  <div class="sub">Части сохранятся рядом с файлом: name.ext.part001, .part002…</div>
  <label>Файл</label>
  <input type="text" id="split-path" placeholder="D:\big\archive.zip">
  <label>Размер части (МБ)</label>
  <input type="text" id="split-mb" value="100">
  <button class="go" onclick="splitStart()">Разрезать</button>
</div>

<div class="card">
  <h1>Склеить части</h1>
  <div class="sub">Укажите первую часть (.part001) — остальные подхватятся по порядку.</div>
  <label>Первая часть</label>
  <input type="text" id="join-path" placeholder="D:\big\archive.zip.part001">
  <button class="go" onclick="joinStart()">Склеить</button>
</div>

<div class="card">
  <h1>Ход операции</h1>
  <div class="bar"><div id="bar"></div></div>
  <div id="status" class="sub"></div>
  <div class="err" id="err"></div>
  <div id="done-box"></div>
  <div class="log mono" id="parts"></div>
</div>

<script>
setInterval(()=>fetch('/api/heartbeat'), 3000);
let timer = null;
async function start(url, body){
  document.getElementById('err').textContent = '';
  document.getElementById('done-box').innerHTML = '';
  document.getElementById('parts').textContent = '';
  const r = await (await fetch(url, {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify(body)})).json();
  if(r.error){ document.getElementById('err').textContent = r.error; return; }
  clearInterval(timer); timer = setInterval(poll, 500); poll();
}
function splitStart(){
  const p = document.getElementById('split-path').value.trim();
  const mb = parseInt(document.getElementById('split-mb').value) || 100;
  if(p) start('/api/split', {path: p, mb});
}
function joinStart(){
  const p = document.getElementById('join-path').value.trim();
  if(p) start('/api/join', {path: p});
}
async function poll(){
  const r = await (await fetch('/api/status')).json();
  const pct = r.total ? Math.min(100, Math.round(r.processed*100/r.total)) : 0;
  document.getElementById('bar').style.width = pct + '%';
  document.getElementById('status').textContent = r.total
    ? `${(r.processed/1048576).toFixed(1)} / ${(r.total/1048576).toFixed(1)} МБ (${pct}%)` : '';
  document.getElementById('err').textContent = r.error || '';
  document.getElementById('parts').textContent = r.parts.join('\n');
  if(r.done){
    clearInterval(timer);
    if(!r.error)
      document.getElementById('done-box').innerHTML =
        `<div class="okbox">✔ Готово: ${r.output}</div>`;
  }
}
</script></body></html>
"""


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        global last_heartbeat
        last_heartbeat = time.time()
        path = self.path.split("?", 1)[0]
        if path == "/":
            self._send(200, HTML, "text/html")
        elif path == "/api/heartbeat":
            self._json({"ok": True})
        elif path == "/api/status":
            self._json(job)
        else:
            self._send(404, "not found", "text/plain")

    def do_POST(self):
        global last_heartbeat
        last_heartbeat = time.time()
        path = self.path.split("?", 1)[0]
        if job["running"]:
            self._json({"error": "Операция уже идёт"})
            return
        req = self._read_json()
        p = str(req.get("path", "")).strip()
        if path == "/api/split":
            if not p or not os.path.isfile(p):
                self._json({"error": "Файл не найден"})
                return
            try:
                mb = max(1, min(int(req.get("mb", 100)), 4096))
            except (TypeError, ValueError):
                mb = 100
            threading.Thread(target=split_file, args=(p, mb), daemon=True).start()
            self._json({"ok": True})
        elif path == "/api/join":
            if not p or not os.path.isfile(p):
                self._json({"error": "Файл не найден"})
                return
            job.update(running=True, done=False, processed=0, parts=[], error="")
            threading.Thread(target=join_parts, args=(p,), daemon=True).start()
            self._json({"ok": True})
        else:
            self._send(404, "not found", "text/plain")

    def _read_json(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > 1_000_000:
            return {}
        try:
            data = json.loads(self.rfile.read(length).decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            return {}
        return data if isinstance(data, dict) else {}

    def _json(self, payload):
        self._send(200, json.dumps(payload, ensure_ascii=False), "application/json")

    def _send(self, status, body, content_type):
        data = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", f"{content_type}; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        try:
            self.wfile.write(data)
        except OSError:
            pass

    def log_message(self, fmt, *args):
        pass


def main():
    parser = argparse.ArgumentParser(description="File Splitter — разрезание и склейка файлов")
    parser.add_argument("--port", type=int, default=PORT)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()
    port = args.port

    hide_console()
    if not os.environ.get("EMBEDDED") and not args.no_browser:
        threading.Timer(0.4, webbrowser.open, args=(f"http://localhost:{port}",)).start()

    def watchdog():
        while True:
            time.sleep(3)
            if time.time() - last_heartbeat > HEARTBEAT_TIMEOUT_SEC:
                os._exit(0)

    threading.Thread(target=watchdog, daemon=True).start()
    print(f"File Splitter — http://localhost:{port}", flush=True)
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()


if __name__ == "__main__":
    main()
