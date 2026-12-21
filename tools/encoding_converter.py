# -*- coding: utf-8 -*-
"""
Encoding Converter — определение и конвертация кодировок текстовых файлов
(UTF-8 / UTF-8 BOM / CP1251 / CP866 / KOI8-R), пакетно по папке.
Веб-интерфейс: http://localhost:5033
Закрыли вкладку — утилита выключается сама (heartbeat, ~15 сек).
"""
import argparse
import ctypes
import json
import os
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

DEFAULT_PORT = 5033
PORT = int(os.environ.get("EMBED_PORT", str(DEFAULT_PORT)))
HEARTBEAT_TIMEOUT_SEC = 15
last_heartbeat = time.time()

CANDIDATES = ("utf-8", "cp1251", "cp866", "koi8-r")
TARGETS = ("utf-8", "utf-8-sig", "cp1251", "cp866")
TEXT_EXTS = {".txt", ".csv", ".md", ".log", ".ini", ".cfg", ".json", ".xml",
             ".py", ".js", ".html", ".css", ".sql", ".srt", ".tsv"}

job = {"running": False, "done": False, "total": 0, "done_count": 0,
       "results": [], "error": ""}


def hide_console():
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


def detect_encoding(data):
    """Определяет кодировку байтов. Возвращает (encoding, confidence)."""
    if not data:
        return "utf-8", "пустой файл"
    if data.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig", "BOM"
    # строгий UTF-8?
    try:
        data.decode("utf-8")
        return "utf-8", "100%"
    except UnicodeDecodeError:
        pass
    # однобайтовые кодировки: выбираем по числу кириллических букв
    best, best_score = "cp1251", -1
    for enc in ("cp1251", "cp866", "koi8-r"):
        try:
            text = data.decode(enc)
        except UnicodeDecodeError:
            continue
        score = sum(1 for ch in text if "а" <= ch.lower() <= "я" or ch in "Ёё")
        if score > best_score:
            best, best_score = enc, score
    return best, "эвристика (кириллица)"


def file_info(path):
    try:
        with open(path, "rb") as fh:
            data = fh.read(65536)
    except OSError as exc:
        return None, str(exc)
    enc, how = detect_encoding(data)
    try:
        preview = data.decode(enc if enc != "utf-8-sig" else "utf-8-sig",
                              errors="replace")[:400]
    except Exception:
        preview = ""
    return {"encoding": enc, "how": how, "size": os.path.getsize(path),
            "preview": preview}, None


def iter_files(root, recursive, exts):
    if os.path.isfile(root):
        yield root
        return
    for dirpath, dirnames, filenames in os.walk(root):
        if not recursive and dirpath != root:
            dirnames[:] = []
            continue
        for name in filenames:
            if not exts or os.path.splitext(name)[1].lower() in exts:
                yield os.path.join(dirpath, name)


def convert_job(root, target, recursive, exts, backup):
    job.update(running=True, done=False, total=0, done_count=0, results=[], error="")
    try:
        files = list(iter_files(root, recursive, exts))
    except OSError as exc:
        job.update(running=False, done=True, error=str(exc))
        return
    job["total"] = len(files)
    for path in files:
        entry = {"file": path, "status": "", "detail": ""}
        try:
            with open(path, "rb") as fh:
                data = fh.read()
            enc, _ = detect_encoding(data)
            if enc == target or (enc == "utf-8" and target == "utf-8") \
                    or (enc == "utf-8-sig" and target == "utf-8-sig"):
                entry.update(status="skip", detail=f"уже {enc}")
            else:
                text = data.decode(enc if enc != "utf-8-sig" else "utf-8-sig")
                if backup:
                    with open(path + ".bak", "wb") as fh:
                        fh.write(data)
                with open(path, "w", encoding=target, newline="") as fh:
                    fh.write(text)
                entry.update(status="ok", detail=f"{enc} → {target}")
        except Exception as exc:
            entry.update(status="error", detail=str(exc)[:150])
        job["results"].append(entry)
        job["done_count"] += 1
    job.update(running=False, done=True)


HTML = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>Encoding Converter</title>
<style>
  * { margin:0; padding:0; box-sizing:border-box; font-family:'Segoe UI',system-ui,sans-serif; }
  body { background:#0d1117; color:#e6edf3; padding:24px; }
  .card { max-width:900px; margin:0 auto 16px; background:#161b22; border:1px solid #30363d; border-radius:12px; padding:20px 22px; }
  h1 { font-size:19px; color:#79c0ff; margin-bottom:4px; }
  .sub { color:#8b949e; font-size:13px; margin-bottom:14px; }
  label { display:block; font-size:12.5px; color:#8b949e; margin:12px 0 4px; }
  input[type=text] { width:100%; background:#0d1117; border:1px solid #30363d; border-radius:8px; color:#e6edf3; padding:9px 12px; font-size:13.5px; font-family:Consolas,monospace; outline:none; }
  input[type=text]:focus { border-color:#388bfd; }
  select { background:#0d1117; border:1px solid #30363d; border-radius:8px; color:#e6edf3; padding:9px 12px; font-size:13.5px; }
  button { background:#21262d; color:#c9d1d9; border:1px solid #30363d; border-radius:8px; padding:9px 16px; font-size:13.5px; cursor:pointer; margin-top:12px; }
  button.go { background:#1f6feb; border-color:#388bfd; color:#fff; font-weight:600; }
  button:hover { filter:brightness(1.15); }
  table { width:100%; border-collapse:collapse; margin-top:12px; font-size:12.5px; }
  th,td { text-align:left; padding:6px 10px; border-bottom:1px solid #21262d; }
  th { color:#8b949e; font-weight:600; font-size:11.5px; }
  .err { color:#f85149; font-size:13px; margin-top:10px; }
  .ok { color:#3fb950; } .skip { color:#8b949e; } .bad { color:#f85149; }
  .mono { font-family:Consolas,monospace; }
  .bar { height:8px; background:#21262d; border-radius:4px; overflow:hidden; margin-top:12px; }
  .bar > div { height:100%; background:#1f6feb; width:0; transition:width .3s; }
  .checks { display:flex; gap:18px; margin-top:8px; font-size:13px; color:#c9d1d9; }
  .preview { background:#0d1117; border:1px solid #30363d; border-radius:8px; padding:10px 12px; font-size:12px; font-family:Consolas,monospace; white-space:pre-wrap; max-height:160px; overflow:auto; margin-top:10px; }
</style></head><body>

<div class="card">
  <h1>Определить кодировку</h1>
  <div class="sub">Укажите путь к файлу — покажу кодировку и первые строки.</div>
  <label>Файл</label>
  <input type="text" id="probe-path" placeholder="C:\docs\file.txt">
  <button onclick="probe()">Определить</button>
  <div class="err" id="probe-err"></div>
  <div id="probe-out"></div>
</div>

<div class="card">
  <h1>Конвертировать</h1>
  <div class="sub">Один файл или вся папка. Авто-определение исходной кодировки для каждого файла.</div>
  <label>Файл или папка</label>
  <input type="text" id="conv-path" placeholder="C:\docs">
  <div class="checks">
    <label style="margin:0"><input type="checkbox" id="conv-rec" checked> включая подпапки</label>
    <label style="margin:0"><input type="checkbox" id="conv-bak" checked> делать .bak копии</label>
  </div>
  <label>Расширения (через запятую, пусто — типовые текстовые)</label>
  <input type="text" id="conv-exts" placeholder=".txt,.csv,.srt">
  <label>Целевая кодировка</label>
  <select id="conv-target">
    <option value="utf-8">UTF-8</option>
    <option value="utf-8-sig">UTF-8 с BOM</option>
    <option value="cp1251">Windows-1251</option>
    <option value="cp866">CP866 (DOS)</option>
  </select><br>
  <button class="go" id="conv-go" onclick="convert()">Конвертировать</button>
  <div class="err" id="conv-err"></div>
  <div class="bar"><div id="bar"></div></div>
  <div id="conv-out"></div>
</div>

<script>
setInterval(()=>fetch('/api/heartbeat'), 3000);
async function probe(){
  const p = document.getElementById('probe-path').value.trim();
  document.getElementById('probe-err').textContent = '';
  document.getElementById('probe-out').innerHTML = '';
  if(!p) return;
  const r = await (await fetch('/api/probe?path=' + encodeURIComponent(p))).json();
  if(r.error){ document.getElementById('probe-err').textContent = r.error; return; }
  document.getElementById('probe-out').innerHTML =
    '<table><tr><th>Кодировка</th><th>Как определена</th><th>Размер</th></tr><tr>' +
    `<td class="mono ok">${r.encoding}</td><td>${r.how}</td><td>${(r.size/1024).toFixed(1)} КБ</td></tr></table>` +
    `<div class="preview">${r.preview.replace(/</g,'&lt;')}</div>`;
}
let timer = null;
async function convert(){
  const body = {
    path: document.getElementById('conv-path').value.trim(),
    target: document.getElementById('conv-target').value,
    recursive: document.getElementById('conv-rec').checked,
    backup: document.getElementById('conv-bak').checked,
    exts: document.getElementById('conv-exts').value.trim(),
  };
  if(!body.path) return;
  document.getElementById('conv-err').textContent = '';
  document.getElementById('conv-out').innerHTML = '';
  const r = await (await fetch('/api/convert', {method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify(body)})).json();
  if(r.error){ document.getElementById('conv-err').textContent = r.error; return; }
  document.getElementById('conv-go').disabled = true;
  clearInterval(timer); timer = setInterval(poll, 500); poll();
}
async function poll(){
  const r = await (await fetch('/api/status')).json();
  const pct = r.total ? Math.round(r.done_count*100/r.total) : 0;
  document.getElementById('bar').style.width = pct + '%';
  let rows = r.results.map(e =>
    `<tr><td class="mono">${e.file}</td>` +
    `<td class="${e.status==='ok'?'ok':(e.status==='skip'?'skip':'bad')}">${e.status==='ok'?'✔':(e.status==='skip'?'—':'✖')}</td>` +
    `<td>${e.detail}</td></tr>`).join('');
  document.getElementById('conv-out').innerHTML =
    (r.total ? `<div class="sub">Обработано ${r.done_count} из ${r.total}</div>` : '') +
    (rows ? '<table><tr><th>Файл</th><th></th><th>Результат</th></tr>' + rows + '</table>' : '') +
    (r.error ? `<div class="err">${r.error}</div>` : '');
  if(r.done){ clearInterval(timer); document.getElementById('conv-go').disabled = false; }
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
        elif path == "/api/probe":
            from urllib.parse import parse_qs
            qs = parse_qs(self.path.split("?", 1)[1] if "?" in self.path else "")
            p = qs.get("path", [""])[0].strip()
            if not p or not os.path.isfile(p):
                self._json({"error": "Файл не найден"})
            else:
                data, err = file_info(p)
                self._json({"error": err} if err else data)
        else:
            self._send(404, "not found", "text/plain")

    def do_POST(self):
        global last_heartbeat
        last_heartbeat = time.time()
        if self.path.split("?", 1)[0] == "/api/convert":
            if job["running"]:
                self._json({"error": "Конвертация уже идёт"})
                return
            req = self._read_json()
            root = str(req.get("path", "")).strip()
            if not root or not os.path.exists(root):
                self._json({"error": "Путь не найден"})
                return
            target = str(req.get("target", "utf-8"))
            if target not in TARGETS:
                self._json({"error": "Неизвестная кодировка"})
                return
            exts_raw = str(req.get("exts", "")).strip()
            if exts_raw:
                exts = {"." + e.strip().lstrip(".").lower()
                        for e in exts_raw.split(",") if e.strip()}
            else:
                exts = TEXT_EXTS
            threading.Thread(target=convert_job,
                             args=(root, target, bool(req.get("recursive", True)),
                                   exts, bool(req.get("backup", True))),
                             daemon=True).start()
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
    parser = argparse.ArgumentParser(description="Encoding Converter — кодировки текстовых файлов")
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
    print(f"Encoding Converter — http://localhost:{port}", flush=True)
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()


if __name__ == "__main__":
    main()
