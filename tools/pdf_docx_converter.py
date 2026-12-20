#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_docx_converter.py — конвертер документов PDF <-> DOCX.

Тот же принцип, что и у очистки метаданных: браузер как интерфейс, локальный
HTTP-сервер (только стандартная библиотека Python). Работает на Windows и
на Linux (в т.ч. ALT Linux).

Движки конвертации (в порядке приоритета):
  * Microsoft Word (Windows, через COM) — используется автоматически на Windows.
  * LibreOffice (headless) — бесплатно, лучшее качество, кросс-платформенно.
    На ALT Linux обычно уже установлен.
  * PDF -> DOCX без Word/LibreOffice: pip install --user pdf2docx
  * DOCX -> PDF без Word/LibreOffice: на Linux невозможен — установите LibreOffice.

Конвертация — единственное место, где нужен внешний движок: собрать/разобрать
PDF средствами одной лишь стандартной библиотеки Python нельзя.

Режимы запуска
--------------
    python3 pdf_docx_converter.py                  # веб-интерфейс в браузере
    python3 pdf_docx_converter.py --check          # показать найденные движки
    python3 pdf_docx_converter.py a.pdf b.docx     # консольная конвертация
    python3 pdf_docx_converter.py a.pdf --outdir D  # результат в папку D
"""

from __future__ import annotations

import ctypes


def _hide_console() -> None:
    """На Windows прячет консольное окно — утилита живёт в браузере."""
    if sys.platform.startswith("win"):
        try:
            ctypes.windll.user32.ShowWindow(ctypes.windll.kernel32.GetConsoleWindow(), 0)
        except Exception:
            pass


import argparse
import time
import json
import os
import shutil
import subprocess
import sys
import threading
import tempfile
import zipfile

APP_NAME = "Конвертер PDF ↔ DOCX"
APP_VERSION = "1.0"

PDF_EXT = ".pdf"
DOCX_EXT = ".docx"
SUPPORTED_EXTS = {PDF_EXT, DOCX_EXT}

# Кириллица при перенаправлении вывода (например, в файл): на Windows кодировка
# потока по умолчанию может не быть UTF-8. При перенаправлении пишем UTF-8,
# интерактивную консоль не трогаем.
for _stream in (sys.stdout, sys.stderr):
    if not getattr(_stream, "isatty", lambda: True)() and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Поиск движков
# ---------------------------------------------------------------------------

def find_libreoffice() -> str:
    """Путь к soffice/libreoffice или пустая строка, если не найден."""
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    if os.name == "nt":
        bases = [os.environ.get("ProgramFiles", r"C:\Program Files"),
                 os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 os.environ.get("LOCALAPPDATA", "")]
        for base in bases:
            if not base:
                continue
            for folder in ("LibreOffice", "LibreOfficePortable"):
                p = os.path.join(base, folder, "program", "soffice.exe")
                if os.path.isfile(p):
                    return p
    return ""


_word_available = None  # кэш проверки доступности Microsoft Word


def find_word() -> bool:
    """Доступен ли Microsoft Word (через COM) — только на Windows."""
    global _word_available
    if _word_available is not None:
        return _word_available
    if os.name != "nt":
        _word_available = False
        return False
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "if ([type]::GetTypeFromProgID('Word.Application')) { exit 0 } else { exit 1 }"],
            capture_output=True, timeout=30)
        _word_available = proc.returncode == 0
    except Exception:
        _word_available = False
    return _word_available


def engine_status() -> dict:
    """Какие движки доступны в этой системе."""
    lo = find_libreoffice()
    word = find_word()
    pdf2docx_ok = False
    try:
        import pdf2docx  # noqa: F401
        pdf2docx_ok = True
    except Exception:
        pass
    return {
        "libreoffice": bool(lo),
        "libreoffice_path": lo,
        "word": word,
        "pdf2docx": pdf2docx_ok,
    }


def print_engine_status() -> None:
    s = engine_status()
    print("Движки конвертации:")
    print("  Microsoft Word: %s"
          % ("найден (Windows)" if s["word"] else "не найден (или не Windows)"))
    if s["libreoffice"]:
        print("  LibreOffice: найден — %s" % s["libreoffice_path"])
    else:
        print("  LibreOffice: не найден")
    print("  pdf2docx  (PDF->DOCX, pip): %s"
          % ("найден" if s["pdf2docx"] else "не установлен"))
    if not (s["word"] or s["libreoffice"]):
        print("\nРекомендуется установить Microsoft Word (Windows) или LibreOffice.")
        print("  Windows:    установите Microsoft Office")
        print("  ALT Linux:  apt-get install LibreOffice")
        print("\nБез них: PDF->DOCX — pip install --user pdf2docx; DOCX->PDF нужен Word или LibreOffice.")


# ---------------------------------------------------------------------------
# Конвертация
# ---------------------------------------------------------------------------

def _lo_convert(lo: str, fmt: str, out_dir: str, src: str, infilter: str = "") -> str:
    """Конвертация через LibreOffice (headless). Возвращает путь к результату.

    infilter — фильтр импорта (например, writer_pdf_import для PDF->DOCX).
    """
    os.makedirs(out_dir, exist_ok=True)
    profile = tempfile.mkdtemp(prefix="omc_lo_")
    uri = "file:///" + os.path.abspath(profile).replace(os.sep, "/")
    cmd = [lo, "--headless", "--norestore", "--nologo",
           "-env:UserInstallation=%s" % uri]
    if infilter:
        cmd += ["--infilter=%s" % infilter]
    cmd += ["--convert-to", fmt, "--outdir", out_dir, os.path.abspath(src)]
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=300)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    if proc.returncode != 0:
        detail = (proc.stderr or proc.stdout or b"").decode("utf-8", "ignore").strip()
        raise RuntimeError("ошибка LibreOffice (код %s): %s"
                           % (proc.returncode, detail[:300] or "нет вывода"))
    stem = os.path.splitext(os.path.basename(src))[0]
    dst = os.path.join(out_dir, stem + "." + fmt)
    if not os.path.isfile(dst):
        for f in os.listdir(out_dir):
            if os.path.splitext(f)[0] == stem:
                return os.path.join(out_dir, f)
        raise RuntimeError("LibreOffice не создал выходной файл в %s" % out_dir)
    return dst


def _word_convert(src: str, dst: str, fmt: int) -> None:
    """Конвертация через Microsoft Word (COM) на Windows. fmt: 16=docx, 17=pdf."""
    script = '''param([string]$src, [string]$dst, [int]$fmt)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
try {
    $doc = $word.Documents.Open($src, $false, $true)
    $doc.SaveAs2($dst, $fmt)
    $doc.Close($false)
    Write-Output 'OK'
}
finally {
    if ($word) { $word.Quit() }
}
'''
    fd, ps1 = tempfile.mkstemp(suffix=".ps1", prefix="omc_word_")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(script)
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", ps1, "-src", os.path.abspath(src),
             "-dst", os.path.abspath(dst), "-fmt", str(fmt)],
            capture_output=True, timeout=600)
    finally:
        try:
            os.remove(ps1)
        except OSError:
            pass
    if proc.returncode != 0:
        detail = (proc.stderr or proc.stdout or b"").decode("utf-8", "ignore").strip()
        raise RuntimeError("ошибка Word (код %s): %s"
                           % (proc.returncode, detail[:400] or "нет вывода"))
    if not os.path.isfile(dst):
        raise RuntimeError("Word не создал выходной файл")


def _pdf_to_docx(src: str, out_dir: str):
    stem = os.path.splitext(os.path.basename(src))[0]
    if find_word():
        dst = os.path.join(out_dir, stem + ".docx")
        try:
            _word_convert(src, dst, 16)
            return dst, "Microsoft Word", ""
        except Exception as exc:  # noqa: BLE001
            return None, "", "Microsoft Word: %s" % exc
    lo = find_libreoffice()
    if lo:
        # PDF по умолчанию открывается LibreOffice как Draw, а у Draw нет
        # экспорта в .docx. Поэтому явно просим импортировать PDF в Writer.
        # ImportTextIntoFrames=false — текстом, а не текстовыми рамками.
        last_exc = None
        for infilter in ("writer_pdf_import:ImportTextIntoFrames=false",
                         "writer_pdf_import"):
            try:
                return _lo_convert(lo, "docx", out_dir, src, infilter=infilter), \
                    "LibreOffice", ""
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
        return None, "", "LibreOffice: %s" % last_exc
    try:
        import pdf2docx  # noqa: F401
    except ImportError:
        return None, "", ("Нет доступного движка. Установите Microsoft Word (Windows), "
                          "LibreOffice, либо выполните: pip install --user pdf2docx")
    try:
        from pdf2docx import Converter
        dst = os.path.join(out_dir, stem + ".docx")
        cv = Converter(src)
        try:
            cv.convert(dst)
        finally:
            cv.close()
        if not os.path.isfile(dst):
            return None, "", "pdf2docx не создал выходной файл"
        return dst, "pdf2docx", ""
    except Exception as exc:  # noqa: BLE001
        return None, "", "pdf2docx: %s: %s" % (type(exc).__name__, exc)


def _docx_to_pdf(src: str, out_dir: str):
    stem = os.path.splitext(os.path.basename(src))[0]
    if find_word():
        dst = os.path.join(out_dir, stem + ".pdf")
        try:
            _word_convert(src, dst, 17)
            return dst, "Microsoft Word", ""
        except Exception as exc:  # noqa: BLE001
            return None, "", "Microsoft Word: %s" % exc
    lo = find_libreoffice()
    if lo:
        try:
            return _lo_convert(lo, "pdf", out_dir, src), "LibreOffice", ""
        except Exception as exc:  # noqa: BLE001
            return None, "", "LibreOffice: %s" % exc
    return None, "", ("Нет доступного движка. Для DOCX->PDF установите "
                      "Microsoft Word (Windows) или LibreOffice.")


def convert_file(src: str, out_dir: str):
    """Конвертирует один файл. Возвращает (путь_к_результату, движок, ошибка)."""
    ext = os.path.splitext(src)[1].lower()
    if ext == PDF_EXT:
        return _pdf_to_docx(src, out_dir)
    if ext == DOCX_EXT:
        return _docx_to_pdf(src, out_dir)
    return None, "", "неподдерживаемый формат: %s (нужны .pdf или .docx)" % ext


# ---------------------------------------------------------------------------
# Консольный режим
# ---------------------------------------------------------------------------

def cli_convert(paths, outdir: str) -> int:
    ok = errs = 0
    for p in paths:
        if not os.path.isfile(p):
            print("[ОШИБКА] %s: не файл или не найден" % p)
            errs += 1
            continue
        dst_dir = outdir or os.path.dirname(os.path.abspath(p))
        dst, engine, error = convert_file(os.path.abspath(p), dst_dir)
        if dst:
            print("[OK] %s -> %s (движок: %s)" % (p, dst, engine))
            ok += 1
        else:
            print("[ОШИБКА] %s: %s" % (p, error))
            errs += 1
    print("\nИтог: успешно %d, ошибок %d" % (ok, errs))
    return 1 if errs else 0


# ---------------------------------------------------------------------------
# Веб-интерфейс (браузер как GUI)
# ---------------------------------------------------------------------------

WEB_HTML = r"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Конвертер PDF ↔ DOCX</title>
<style>
:root{--accent:#388bfd;--bg:#0d1117;--card:rgba(22,27,34,.92);--line:#30363d;--text:#e6edf3;--muted:#8b949e;--ok:#3fb950;--err:#f85149}
*{box-sizing:border-box}
body{margin:0;font-family:'Segoe UI',system-ui,-apple-system,Roboto,Arial,sans-serif;background:radial-gradient(1200px 600px at 20% 10%,#1b2a4a 0%,#0d1117 55%);color:var(--text);line-height:1.45;min-height:100vh}
header{background:linear-gradient(135deg,#0d1117,#161b22);border-bottom:1px solid var(--line);color:#fff;padding:18px 22px}
header h1{margin:0 0 4px;font-size:20px;color:#79c0ff}
header p{margin:0;font-size:13px;color:var(--muted)}
main{max-width:960px;margin:18px auto;padding:0 14px 60px}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px 18px;margin-bottom:14px;box-shadow:0 10px 30px rgba(0,0,0,.45);backdrop-filter:blur(8px)}
.card h2{margin:0 0 10px;font-size:15px;color:#79c0ff}
label.chk{display:flex;align-items:center;gap:8px;font-size:13.5px;padding:3px 0;cursor:pointer;color:var(--text)}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:2px 14px}
.row{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-top:8px}
input[type=text]{flex:1;min-width:240px;padding:9px 10px;border:1px solid var(--line);border-radius:7px;font-size:13.5px;background:#0d1117;color:var(--text)}
input[type=text]:focus{outline:none;border-color:var(--accent)}
input[type=checkbox]{accent-color:#1f6feb;width:15px;height:15px}
button{border:1px solid var(--line);background:#21262d;color:#c9d1d9;border-radius:7px;padding:8px 13px;font-size:13.5px;cursor:pointer;transition:.15s}
button:hover{background:#30363d}
button.primary{background:linear-gradient(135deg,#1f6feb,#388bfd);border:none;color:#fff;font-weight:600}
button.primary:hover{background:linear-gradient(135deg,#388bfd,#58a6ff)}
button:disabled{opacity:.5;cursor:not-allowed}
#dropzone{border:2px dashed var(--line);border-radius:10px;padding:22px;text-align:center;color:var(--muted);font-size:14px;transition:.15s}
#dropzone.over{border-color:var(--accent);background:rgba(31,111,235,.12)}
#file-list{margin-top:10px;font-size:13px}
.file-row{padding:3px 0;border-bottom:1px dotted var(--line)}
.status{font-size:13px;margin-bottom:4px}
.status .dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;vertical-align:middle}
.dot.ok{background:var(--ok)}.dot.no{background:var(--err)}
.hint{color:var(--muted);font-size:12.5px;margin:8px 0 0}
pre#log{background:#010409;border:1px solid var(--line);color:#7ee787;font-family:Consolas,monospace;border-radius:8px;padding:12px;font-size:12.5px;max-height:320px;overflow:auto;white-space:pre-wrap;word-break:break-word}
.footer{display:flex;justify-content:flex-end;margin-top:10px}
a{color:#58a6ff}
</style>
</head>
<body>
<header>
<h1>Конвертер PDF ↔ DOCX</h1>
<p>Переводит PDF в DOCX и DOCX в PDF. Работает локально (127.0.0.1), файлы никуда не отправляются.</p>
</header>
<main>
  <div class="card">
    <h2>Движки конвертации</h2>
    <div id="engine-status">Проверка…</div>
  </div>

  <div class="card">
    <h2>Файлы для конвертации</h2>
    <div id="dropzone">Перетащите сюда файлы PDF или DOCX<br>или
      <button id="btn-pick-files" type="button">выберите файлы</button>
      <button id="btn-pick-folder" type="button">выберите папку</button>
    </div>
    <div id="file-list"></div>
    <div class="row">
      <button id="btn-convert" class="primary" disabled>Конвертировать и скачать</button>
      <button id="btn-reset" disabled>Очистить список</button>
    </div>
    <p class="hint">Направление определяется автоматически: PDF → DOCX, DOCX → PDF. Оригиналы не изменяются — вы получаете копию результата.</p>
  </div>

  <div class="card">
    <h2>Отчёт</h2>
    <pre id="log"></pre>
    <div class="footer"><button id="btn-shutdown">Завершить</button></div>
  </div>
</main>
<input type="file" id="file-input" accept=".pdf,.docx" multiple hidden>
<input type="file" id="folder-input" webkitdirectory hidden>
<script>
const TOKEN = new URLSearchParams(location.search).get('token') || '';
const $ = id => document.getElementById(id);
const logEl = $('log');
function log(s){ logEl.textContent += s + '\n'; logEl.scrollTop = logEl.scrollHeight; }
function fmtSize(n){
  if(n < 1024) return n + ' Б';
  const u = ['КБ','МБ','ГБ'];
  let v = n, i = -1;
  do { v /= 1024; i++; } while(v >= 1024 && i < u.length - 1);
  return v.toFixed(1) + ' ' + u[i];
}
async function api(path, body){
  const r = await fetch(path, {
    method: 'POST',
    headers: {'Content-Type': 'application/json', 'X-OMC-Token': TOKEN},
    body: body === undefined ? undefined : JSON.stringify(body)
  });
  const ct = r.headers.get('content-type') || '';
  let data = {};
  if(ct.indexOf('application/json') !== -1) data = await r.json().catch(()=>({}));
  if(!r.ok) throw new Error(data.error || ('HTTP ' + r.status));
  return data;
}

(async function(){
  try {
    const s = await api('/api/status');
    const box = $('engine-status');
    box.innerHTML = '';
    const line = (ok, text) => {
      const d = document.createElement('div');
      d.className = 'status';
      d.innerHTML = '<span class="dot ' + (ok ? 'ok' : 'no') + '"></span>' + text;
      box.appendChild(d);
    };
    line(s.word, 'Microsoft Word (Windows): ' + (s.word ? 'найден' : 'не найден'));
    line(s.libreoffice, s.libreoffice ? 'LibreOffice: найден — ' + s.libreoffice_path : 'LibreOffice: не найден');
    line(s.pdf2docx, 'pdf2docx (PDF → DOCX, pip): ' + (s.pdf2docx ? 'найден' : 'не установлен'));
    if(!s.word && !s.libreoffice){
      const h = document.createElement('div');
      h.className = 'hint';
      h.textContent = 'Нет движка. Windows: установите Microsoft Office. ALT Linux: apt-get install LibreOffice. Без них PDF→DOCX — pip install --user pdf2docx; DOCX→PDF нужен Word или LibreOffice.';
      box.appendChild(h);
    }
  } catch(e){ $('engine-status').textContent = 'Ошибка: ' + e.message; }
})();

let selected = [];
const SUPPORTED = ['.pdf', '.docx'];
function okExt(name){ const e = name.toLowerCase(); return SUPPORTED.some(x => e.endsWith(x)); }
function direction(name){ return name.toLowerCase().endsWith('.pdf') ? 'PDF → DOCX' : 'DOCX → PDF'; }
function addFiles(list){
  for(const f of list){
    const rel = f.webkitRelativePath || f.name;
    if(okExt(rel)) selected.push({file: f, rel: rel});
  }
  renderList();
}
function renderList(){
  const box = $('file-list');
  box.innerHTML = '';
  let total = 0;
  selected.forEach(s => {
    total += s.file.size;
    const d = document.createElement('div');
    d.className = 'file-row';
    d.textContent = s.rel + '  (' + fmtSize(s.file.size) + ', ' + direction(s.rel) + ')';
    box.appendChild(d);
  });
  $('btn-convert').disabled = selected.length === 0;
  $('btn-reset').disabled = selected.length === 0;
  if(selected.length) log('Выбрано файлов: ' + selected.length + ' (' + fmtSize(total) + ')');
}
$('btn-pick-files').onclick = () => $('file-input').click();
$('file-input').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
$('btn-pick-folder').onclick = () => $('folder-input').click();
$('folder-input').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
$('btn-reset').onclick = async () => {
  selected = []; $('file-list').innerHTML = '';
  try { await api('/api/reset'); } catch(e) {}
  log('Список очищен.');
};
const dz = $('dropzone');
['dragover','dragenter'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('over'); }));
['dragleave','drop'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('over'); }));
dz.addEventListener('drop', async e => {
  e.preventDefault();
  const items = e.dataTransfer.items;
  if(!items) return;
  const out = [];
  for(const item of items){
    const entry = item.webkitGetAsEntry ? item.webkitGetAsEntry() : null;
    if(entry) await collectEntry(entry, '', out);
    else { const f = item.getAsFile ? item.getAsFile() : null; if(f) out.push({file: f, rel: f.name}); }
  }
  out.forEach(o => { if(okExt(o.rel)) selected.push(o); });
  renderList();
});
async function collectEntry(entry, base, out){
  if(entry.isFile){
    out.push({file: await new Promise(res => entry.file(res)), rel: base ? (base + '/' + entry.name) : entry.name});
  } else if(entry.isDirectory){
    const reader = entry.createReader();
    let batch;
    do {
      batch = await new Promise(res => reader.readEntries(res));
      for(const e of batch) await collectEntry(e, base ? (base + '/' + entry.name) : entry.name, out);
    } while(batch.length);
  }
}
async function uploadAll(){
  await api('/api/reset');
  for(let i = 0; i < selected.length; i++){
    const s = selected[i];
    log('Загрузка ' + (i+1) + '/' + selected.length + ': ' + s.rel);
    const r = await fetch('/api/upload', {
      method: 'POST',
      headers: {'X-OMC-Token': TOKEN, 'X-Rel-Path': encodeURIComponent(s.rel)},
      body: s.file
    });
    if(!r.ok){
      const j = await r.json().catch(()=>({}));
      throw new Error(j.error || ('Ошибка загрузки ' + r.status));
    }
  }
}
function downloadBlob(blob, name){
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 8000);
}
$('btn-convert').onclick = async () => {
  if(!selected.length) return;
  try {
    await uploadAll();
    log('Конвертация…');
    const r = await api('/api/convert', {files: selected.map(s => s.rel)});
    r.files.forEach(f => {
      if(f.status === 'ok') log('[OK] ' + f.src + ' → ' + f.out + ' (' + f.engine + ')');
      else log('[ОШИБКА] ' + f.src + ': ' + f.error);
    });
    if(r.downloads.length){
      const resp = await fetch('/api/download', {
        method: 'POST',
        headers: {'Content-Type': 'application/json', 'X-OMC-Token': TOKEN},
        body: JSON.stringify({names: r.downloads})
      });
      if(!resp.ok){
        const j = await resp.json().catch(()=>({}));
        throw new Error(j.error || ('HTTP ' + resp.status));
      }
      const blob = await resp.blob();
      const name = r.downloads.length === 1 ? r.downloads[0] : 'converted.zip';
      downloadBlob(blob, name);
      log('Готово. Скачан файл/архив: ' + name);
    } else {
      log('Нет успешно сконвертированных файлов.');
    }
  } catch(e){ log('Ошибка: ' + e.message); }
};
$('btn-shutdown').onclick = async () => {
  try { await api('/api/shutdown'); } catch(e) {}
  log('Сервер остановлен. Вкладку можно закрыть.');
};
setInterval(() => { try { fetch('/api/heartbeat'); } catch(e) {} }, 3000);
</script>
</body>
</html>
"""


def run_web_gui(args=None) -> int:
    _hide_console()
    import http.server
    import io
    import secrets
    import urllib.parse
    import webbrowser

    token = secrets.token_urlsafe(24)
    upload_dir = tempfile.mkdtemp(prefix="omc_up_")
    results_dir = tempfile.mkdtemp(prefix="omc_res_")

    def _safe_rel(rel: str) -> str:
        rel = (rel or "").replace("\\", "/").lstrip("/")
        parts = [p for p in rel.split("/") if p not in ("", ".", "..")]
        return "/".join(parts)

    class Handler(http.server.BaseHTTPRequestHandler):
        server_version = "PdfDocxConverter/" + APP_VERSION

        def log_message(self, fmt, *args):
            pass

        def _ok(self) -> bool:
            return self.headers.get("X-OMC-Token", "") == self.server.token

        def _send(self, code, body, ctype="application/json; charset=utf-8", extra=()):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            for k, v in extra:
                self.send_header(k, v)
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(body)

        def _json(self, obj, code=200):
            self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

        def _read(self) -> dict:
            n = int(self.headers.get("Content-Length", 0) or 0)
            if n <= 0:
                return {}
            return json.loads(self.rfile.read(n).decode("utf-8"))

        def do_GET(self):
            path = urllib.parse.urlparse(self.path).path
            if path in ("/", "/index.html"):
                self._send(200, WEB_HTML.encode("utf-8"), "text/html; charset=utf-8")
            elif path == "/api/heartbeat":
                state["beat"] = time.time()
                self._json({"ok": True})
            else:
                self._json({"error": "not found"}, 404)

        def do_POST(self):
            if not self._ok():
                self._json({"error": "unauthorized"}, 403)
                return
            route = urllib.parse.urlparse(self.path).path
            try:
                if route == "/api/status":
                    self._json(engine_status())
                elif route == "/api/upload":
                    self._upload()
                elif route == "/api/reset":
                    self._reset(upload_dir)
                    self._json({"ok": True})
                elif route == "/api/convert":
                    self._json(self._convert(self._read()))
                elif route == "/api/download":
                    self._download(self._read())
                elif route == "/api/shutdown":
                    self._json({"ok": True})
                    threading.Thread(target=self.server.shutdown, daemon=True).start()
                else:
                    self._json({"error": "not found"}, 404)
            except Exception as exc:  # noqa: BLE001 — сообщаем в браузер
                self._json({"error": "%s: %s" % (type(exc).__name__, exc)}, 500)

        def _upload(self):
            rel = urllib.parse.unquote(self.headers.get("X-Rel-Path", "") or "")
            safe = _safe_rel(rel)
            if not safe:
                self._json({"error": "недопустимый путь"}, 400)
                return
            n = int(self.headers.get("Content-Length", 0) or 0)
            dest = os.path.join(upload_dir, safe)
            os.makedirs(os.path.dirname(dest) or upload_dir, exist_ok=True)
            with open(dest, "wb") as fh:
                remaining = n
                while remaining > 0:
                    chunk = self.rfile.read(min(remaining, 1 << 16))
                    if not chunk:
                        break
                    fh.write(chunk)
                    remaining -= len(chunk)
            self._json({"ok": True, "rel": os.path.relpath(dest, upload_dir).replace("\\", "/")})

        @staticmethod
        def _reset(root: str):
            for r, dirs, files in os.walk(root):
                for f in files:
                    try:
                        os.remove(os.path.join(r, f))
                    except OSError:
                        pass
                for d in dirs:
                    shutil.rmtree(os.path.join(r, d), ignore_errors=True)

        def _convert(self, req):
            results = []
            downloads = []
            self._reset(results_dir)
            for i, rel in enumerate(req.get("files", [])):
                src = os.path.join(upload_dir, _safe_rel(rel))
                entry = {"src": os.path.basename(rel), "status": "ok",
                         "engine": "", "error": ""}
                if not os.path.isfile(src):
                    entry["status"] = "error"
                    entry["error"] = "файл не найден"
                    results.append(entry)
                    continue
                sub = os.path.join(results_dir, "job_%d" % i)
                os.makedirs(sub, exist_ok=True)
                try:
                    dst, engine, error = convert_file(src, sub)
                except Exception as exc:  # noqa: BLE001
                    dst, engine, error = None, "", "%s: %s" % (type(exc).__name__, exc)
                if dst:
                    final = unique_path(os.path.join(results_dir, os.path.basename(dst)))
                    os.replace(dst, final)
                    key = os.path.basename(final)
                    entry["out"] = key
                    entry["engine"] = engine
                    downloads.append(key)
                else:
                    entry["status"] = "error"
                    entry["error"] = error
                results.append(entry)
            return {"files": results, "downloads": downloads}

        def _download(self, req):
            paths = []
            for n in req.get("names", []):
                p = os.path.join(results_dir, os.path.basename(n))
                if os.path.isfile(p):
                    paths.append(p)
            if not paths:
                self._json({"error": "нет файлов для скачивания"}, 404)
                return
            if len(paths) == 1:
                p = paths[0]
                with open(p, "rb") as fh:
                    data = fh.read()
                ctype = ("application/pdf" if p.lower().endswith(".pdf")
                         else "application/vnd.openxmlformats-officedocument"
                              ".wordprocessingml.document")
                self._send(200, data, ctype,
                           [("Content-Disposition", 'attachment; filename="result"')])
                return
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zf:
                for p in paths:
                    zf.write(p, os.path.basename(p))
            self._send(200, buf.getvalue(), "application/zip",
                       [("Content-Disposition", 'attachment; filename="converted.zip"')])

    def unique_path(path: str) -> str:
        if not os.path.exists(path):
            return path
        stem, ext = os.path.splitext(path)
        i = 1
        while True:
            cand = "%s__%d%s" % (stem, i, ext)
            if not os.path.exists(cand):
                return cand
            i += 1

    server = http.server.ThreadingHTTPServer(
        ("127.0.0.1", int(os.environ.get("EMBED_PORT", "0"))), Handler)
    server.token = token
    server.upload_dir = upload_dir
    server.results_dir = results_dir
    port = server.server_address[1]
    url = "http://127.0.0.1:%d/?token=%s" % (port, token)

    print("Конвертер PDF ↔ DOCX — веб-интерфейс.")
    if os.environ.get("EMBEDDED"):
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               "_url_%s.txt" % os.environ.get("EMBED_PORT", "0")),
                  "w", encoding="utf-8") as fh:
            fh.write(url)
        print("Встроенный режим, адрес: %s" % url)
    else:
        print("Открываю в браузере: %s" % url)
        try:
            opened = webbrowser.open(url)
        except Exception:
            opened = False
        if not opened:
            print("Не удалось открыть браузер автоматически — скопируйте адрес в браузер вручную.")
    print("Для завершения закройте вкладку и нажмите Ctrl+C, либо нажмите «Завершить» в интерфейсе.")
    # heartbeat: пока открыта вкладка, браузер стучится каждые 3 сек;
    # нет стука 15 сек — выключаемся сами
    state = {"beat": time.time()}

    def _watchdog():
        while True:
            time.sleep(3)
            if time.time() - state["beat"] > 15:
                os._exit(0)

    threading.Thread(target=_watchdog, daemon=True).start()


    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        shutil.rmtree(upload_dir, ignore_errors=True)
        shutil.rmtree(results_dir, ignore_errors=True)
    return 0


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------

def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="pdf_docx_converter.py",
        description="Конвертер документов PDF <-> DOCX.",
        epilog="Без аргументов открывается веб-интерфейс в браузере.")
    parser.add_argument("paths", nargs="*", help="файлы PDF/DOCX для конвертации")
    parser.add_argument("--outdir", default="",
                        help="куда класть результат (по умолчанию рядом с исходником)")
    parser.add_argument("--check", action="store_true",
                        help="показать, какие движки найдены, и выйти")
    parser.add_argument("--web", action="store_true",
                        help="открыть веб-интерфейс в браузере (по умолчанию)")
    parser.add_argument("--version", action="version", version="%(prog)s " + APP_VERSION)
    args = parser.parse_args(argv)

    if args.check:
        print_engine_status()
        return 0
    if args.paths:
        return cli_convert(args.paths, args.outdir)
    return run_web_gui()


if __name__ == "__main__":
    sys.exit(main())
