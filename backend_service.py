# -*- coding: utf-8 -*-
"""
Strafdossier Downloader — Agent Desktop (Windows .exe / macOS .app) + Route /mobile intégrée
v5 : interception PDF élargie + log de démarrage (délai 30s) + déblocage macOS (xattr / chmod)
"""

import asyncio
import base64
import csv
import hashlib
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import urllib.request
import webbrowser
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import uvicorn
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from pydantic import BaseModel
from playwright.async_api import async_playwright

CDP_PORT = int(os.environ.get("JOW_CDP_PORT", "9222"))
API_PORT = int(os.environ.get("JOW_API_PORT", "8000"))
CDP_HOSTS = ("localhost", "127.0.0.1", "[::1]")
JUST_HOST = os.environ.get("JOW_HOST", "justonwebconsultonline.just.fgov.be")
START_URL = os.environ.get("JOW_START_URL", "https://justonweb.be/nl/judicial-file")

DATA_DIR = (
    Path(os.environ.get("LOCALAPPDATA") or os.environ.get("XDG_DATA_HOME") or (Path.home() / ".local" / "share"))
    / "StrafdossierDownloader"
)
PROFILE_DIR = DATA_DIR / "ChromeProfile"
DEFAULT_OUTPUT = Path.home() / "Desktop" / "JustOnWeb_PDF"
DOSSIER_URL_RE = re.compile(r"/consult/consultation/(\d+/\d+)")
_RESERVED = {"CON", "PRN", "AUX", "NUL"} | {f"COM{i}" for i in range(1, 10)} | {f"LPT{i}" for i in range(1, 10)}
ICON_TOKENS = {
    "insert_drive_file", "folder", "expand_more", "chevron_right",
    "chevron_left", "expand_less", "collapse", "expand",
}

EMBEDDED_DESKTOP_HTML = '<!doctype html>\n<html lang="fr">\n<head>\n  <meta charset="utf-8" />\n  <meta name="viewport" content="width=device-width, initial-scale=1" />\n  <title>Strafdossier Downloader — Windows, macOS & Smartphone</title>\n  <style>\n    body { font-family: system-ui, -apple-system, sans-serif; margin: 16px; background: #f5f7fa; color: #1f2937; max-width: 960px; margin-inline: auto; }\n    .card { background: #fff; border-radius: 12px; padding: 16px; margin-bottom: 14px; box-shadow: 0 1px 4px rgba(0,0,0,.08); }\n    button, .btn-link { display: inline-block; padding: 10px 14px; border: 0; border-radius: 8px; cursor: pointer; font-weight: 600; margin-right: 8px; margin-top: 6px; text-decoration: none; font-size: 14px; }\n    .primary { background: #1d4ed8; color: #fff; }\n    .success { background: #15803d; color: #fff; }\n    .danger { background: #dc2626; color: #fff; }\n    .secondary { background: #e5e7eb; color: #111827; }\n    input[type="text"] { width: 100%; padding: 8px 10px; border: 1px solid #cbd5e1; border-radius: 8px; box-sizing: border-box; margin-top: 6px; }\n    pre { background: #0f172a; color: #e2e8f0; padding: 12px; border-radius: 8px; max-height: 220px; overflow: auto; font-size: 12px; }\n    .doc-item { font-size: 13px; padding: 5px 0; border-bottom: 1px solid #f1f5f9; }\n    .badge { display: inline-block; padding: 4px 10px; border-radius: 999px; font-size: 12px; background: #e0e7ff; color: #1e40af; margin-top: 6px; }\n  </style>\n</head>\n<body>\n  <div class="card">\n    <h2>1. Connexion & Contrôle (PC & Smartphone)</h2>\n    <div id="statusText">Vérification...</div>\n    <div id="mobileUrl" class="badge">URL Smartphone (/mobile) : chargement...</div><br/>\n    <button class="secondary" onclick="api(\'/chrome/launch\', \'POST\')">Ouvrir Chrome (PC)</button>\n    <button class="primary" onclick="analyze()">Analyser le dossier</button>\n    <button class="danger" onclick="api(\'/stop\', \'POST\')">Stop</button>\n    <a class="btn-link secondary" href="/mobile" target="_blank">Aperçu interface Mobile</a>\n  </div>\n\n  <div class="card">\n    <h2>2. Sélection & Téléchargement</h2>\n    <label>Dossier de destination sur le PC :</label>\n    <input type="text" id="outDir" value="" placeholder="Par défaut : ~/Desktop/JustOnWeb_PDF" />\n    <div>\n      <button class="primary" onclick="startDownload()">Télécharger les PDF</button>\n      <a class="btn-link success" href="/download-zip">Télécharger le .ZIP (Mobile / PC)</a>\n      <a class="btn-link secondary" href="/report">Rapport CSV</a>\n    </div>\n    <div style="margin-top:10px;">\n      <button class="secondary" onclick="toggleAll(true)">Tout cocher</button>\n      <button class="secondary" onclick="toggleAll(false)">Tout décocher</button>\n    </div>\n    <div id="docList" style="margin-top:12px; max-height:280px; overflow:auto;"></div>\n  </div>\n\n  <div class="card">\n    <h3>Journal en direct</h3>\n    <pre id="logBox"></pre>\n  </div>\n\n  <script>\n    const API = location.origin.startsWith("http") ? location.origin : "http://127.0.0.1:8000";\n    let analyzedDocs = [];\n\n    function log(msg) {\n      const box = document.getElementById("logBox");\n      box.textContent += `[${new Date().toLocaleTimeString()}] ${msg}\n`;\n      box.scrollTop = box.scrollHeight;\n    }\n\n    async function api(path, method = "GET", body = null) {\n      try {\n        const res = await fetch(API + path, {\n          method,\n          headers: { "Content-Type": "application/json" },\n          body: body ? JSON.stringify(body) : null\n        });\n        const data = await res.json();\n        if (!res.ok) throw new Error(data.detail || "Erreur API");\n        return data;\n      } catch (err) {\n        log("Erreur : " + err.message);\n        throw err;\n      }\n    }\n\n    async function refreshStatus() {\n      try {\n        const s = await api("/status");\n        document.getElementById("statusText").textContent =\n          `Chrome debug : ${s.chrome ? "OK" : "Non"} | JustConsult : ${s.justconsult ? "OK" : "Non"} | Dossier ouvert : ${s.dossier_open ? s.dossier_key : "Non"}`;\n        document.getElementById("mobileUrl").textContent = `Ouvrir sur Smartphone : ${s.mobile_url}`;\n      } catch (e) {\n        document.getElementById("statusText").textContent = "Agent hors ligne (" + e.message + ")";\n      }\n    }\n\n    async function analyze() {\n      log("Analyse de l\'arborescence JustConsult...");\n      const data = await api("/analyze", "POST");\n      analyzedDocs = data.documents || [];\n      renderDocs();\n      log(`Analyse terminée : ${analyzedDocs.length} documents détectés.`);\n    }\n\n    function renderDocs() {\n      const container = document.getElementById("docList");\n      container.innerHTML = "";\n      analyzedDocs.forEach((d, i) => {\n        const div = document.createElement("div");\n        div.className = "doc-item";\n        div.innerHTML = `<label><input type="checkbox" class="doc-chk" data-idx="${i}" checked /> [${d.folders.join(" > ")}] <b>${d.name}</b></label>`;\n        container.appendChild(div);\n      });\n    }\n\n    function toggleAll(val) {\n      document.querySelectorAll(".doc-chk").forEach(el => el.checked = val);\n    }\n\n    async function startDownload() {\n      const indices = Array.from(document.querySelectorAll(".doc-chk:checked")).map(el => Number(el.dataset.idx));\n      const docs = indices.map(i => analyzedDocs[i]).filter(Boolean);\n      if (!docs.length) {\n        log("Aucun document sélectionné. Cliquez d\'abord sur \'Analyser le dossier\'.");\n        return;\n      }\n      const outDir = document.getElementById("outDir").value.trim();\n      log(`Téléchargement de ${docs.length} document(s)...`);\n      const res = await api("/download", "POST", { documents: docs, output_dir: outDir || undefined });\n      log(`Terminé : ${res.success} téléchargés, ${res.skipped} existants, ${res.failed} échecs. Bouton .ZIP prêt.`);\n    }\n\n    const es = new EventSource(API + "/events");\n    es.onmessage = (ev) => {\n      const m = JSON.parse(ev.data);\n      log(`${m.event}: ${JSON.stringify(m.payload)}`);\n    };\n\n    refreshStatus();\n    setInterval(refreshStatus, 3000);\n  </script>\n</body>\n</html>\n'
EMBEDDED_MOBILE_HTML = '<!doctype html>\n<html lang="fr">\n<head>\n  <meta charset="utf-8" />\n  <meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />\n  <meta name="theme-color" content="#0f172a" />\n  <meta name="apple-mobile-web-app-capable" content="yes" />\n  <meta name="mobile-web-app-capable" content="yes" />\n  <title>Strafdossier Mobile</title>\n  <style>\n    * { box-sizing: border-box; }\n    body {\n      font-family: system-ui, -apple-system, sans-serif;\n      margin: 0;\n      padding: 14px;\n      background: #0f172a;\n      color: #f8fafc;\n    }\n    .app-header {\n      display: flex;\n      justify-content: space-between;\n      align-items: center;\n      margin-bottom: 14px;\n    }\n    .app-header h1 { font-size: 18px; margin: 0; }\n    .pill {\n      font-size: 12px;\n      padding: 4px 10px;\n      border-radius: 999px;\n      background: #1e293b;\n      color: #93c5fd;\n    }\n    .card {\n      background: #1e293b;\n      border-radius: 14px;\n      padding: 14px;\n      margin-bottom: 12px;\n      border: 1px solid #334155;\n    }\n    .card h2 { font-size: 15px; margin: 0 0 8px 0; color: #e2e8f0; }\n    label.field-label { font-size: 12px; color: #cbd5e1; display: block; margin-top: 8px; }\n    input[type="text"] {\n      width: 100%;\n      padding: 11px 12px;\n      margin-top: 4px;\n      border-radius: 10px;\n      border: 1px solid #475569;\n      background: #0f172a;\n      color: #f8fafc;\n      font-size: 14px;\n    }\n    .grid-btns {\n      display: grid;\n      grid-template-columns: 1fr 1fr;\n      gap: 8px;\n      margin-top: 10px;\n    }\n    button, a.action-link {\n      display: flex;\n      align-items: center;\n      justify-content: center;\n      width: 100%;\n      padding: 13px 12px;\n      border: 0;\n      border-radius: 11px;\n      font-size: 14px;\n      font-weight: 700;\n      text-decoration: none;\n      cursor: pointer;\n    }\n    .btn-primary { background: #2563eb; color: #fff; }\n    .btn-success { background: #16a34a; color: #fff; }\n    .btn-danger { background: #dc2626; color: #fff; }\n    .btn-neutral { background: #334155; color: #f1f5f9; }\n    .full { grid-column: 1 / -1; }\n    .status-line { font-size: 13px; color: #cbd5e1; line-height: 1.5; }\n    .doc-list {\n      margin-top: 10px;\n      max-height: 240px;\n      overflow-y: auto;\n      background: #0f172a;\n      border-radius: 10px;\n      padding: 8px 10px;\n    }\n    .doc-row {\n      padding: 7px 2px;\n      border-bottom: 1px solid #1e293b;\n      font-size: 13px;\n    }\n    .doc-row:last-child { border-bottom: none; }\n    .doc-folder { color: #94a3b8; font-size: 11px; display: block; }\n    pre.log {\n      background: #020617;\n      color: #a7f3d0;\n      padding: 10px;\n      border-radius: 10px;\n      font-size: 12px;\n      max-height: 170px;\n      overflow-y: auto;\n      margin: 0;\n      white-space: pre-wrap;\n      word-break: break-word;\n    }\n  </style>\n</head>\n<body>\n  <div class="app-header">\n    <h1>Strafdossier Mobile</h1>\n    <span id="connBadge" class="pill">Connexion...</span>\n  </div>\n\n  <div class="card">\n    <h2>1. Hôte PC / Mac (Agent actif)</h2>\n    <label class="field-label" for="hostInput">Adresse de l\'agent (ex. http://192.168.192.92:8000)</label>\n    <input type="text" id="hostInput" />\n    <div id="statusText" class="status-line" style="margin-top:8px;">Vérification du statut...</div>\n    <div class="grid-btns">\n      <button class="btn-neutral" onclick="api(\'/chrome/launch\', \'POST\')">Ouvrir Chrome</button>\n      <button class="btn-danger" onclick="api(\'/stop\', \'POST\')">Stop</button>\n      <button class="btn-primary full" onclick="analyze()">Analyser le dossier</button>\n    </div>\n  </div>\n\n  <div class="card">\n    <h2>2. Dossiers & Téléchargement</h2>\n    <label class="field-label" for="outInput">Dossier cible sur le PC/Mac</label>\n    <input type="text" id="outInput" placeholder="Par défaut : ~/Desktop/JustOnWeb_PDF" />\n\n    <div class="grid-btns">\n      <button class="btn-neutral" onclick="setAllChecks(true)">Tout cocher</button>\n      <button class="btn-neutral" onclick="setAllChecks(false)">Tout décocher</button>\n      <button class="btn-primary full" onclick="startDownload()">Télécharger les PDF</button>\n      <a id="zipLink" class="btn-success" href="#" onclick="return goDownload(\'/download-zip\')">Récupérer .ZIP</a>\n      <a id="csvLink" class="btn-neutral" href="#" onclick="return goDownload(\'/report\')">Rapport CSV</a>\n    </div>\n\n    <div id="docList" class="doc-list">Aucun document analysé pour l\'instant.</div>\n  </div>\n\n  <div class="card">\n    <h2>3. Suivi en direct</h2>\n    <pre id="logBox" class="log"></pre>\n  </div>\n\n  <script>\n    const STORAGE_HOST_KEY = "strafdossier_mobile_host";\n    const hostInput = document.getElementById("hostInput");\n    const defaultHost = location.origin.startsWith("http") ? location.origin : "http://192.168.192.92:8000";\n    hostInput.value = localStorage.getItem(STORAGE_HOST_KEY) || defaultHost;\n\n    let docs = [];\n    let es = null;\n\n    function getBaseUrl() {\n      const val = hostInput.value.trim().replace(/\\/+$/, "");\n      localStorage.setItem(STORAGE_HOST_KEY, val);\n      return val;\n    }\n\n    function log(msg) {\n      const box = document.getElementById("logBox");\n      box.textContent += `[${new Date().toLocaleTimeString()}] ${msg}\n`;\n      box.scrollTop = box.scrollHeight;\n    }\n\n    async function api(path, method = "GET", body = null) {\n      const base = getBaseUrl();\n      try {\n        const res = await fetch(base + path, {\n          method,\n          headers: { "Content-Type": "application/json" },\n          body: body ? JSON.stringify(body) : null\n        });\n        const data = await res.json();\n        if (!res.ok) throw new Error(data.detail || "Erreur serveur");\n        return data;\n      } catch (err) {\n        log("Erreur : " + err.message);\n        throw err;\n      }\n    }\n\n    function goDownload(path) {\n      window.open(getBaseUrl() + path, "_blank");\n      return false;\n    }\n\n    async function refreshStatus() {\n      const badge = document.getElementById("connBadge");\n      const stEl = document.getElementById("statusText");\n      try {\n        const s = await api("/status");\n        badge.textContent = "Connecté";\n        badge.style.color = "#86efac";\n        stEl.textContent =\n          `Chrome debug : ${s.chrome ? "OK" : "Non"} · JustConsult : ${s.justconsult ? "OK" : "Non"} · Dossier : ${s.dossier_open ? s.dossier_key : "Non"}`;\n      } catch (e) {\n        badge.textContent = "Hors ligne";\n        badge.style.color = "#fca5a5";\n        stEl.textContent = "Agent inaccessible. Vérifiez que l\'application tourne sur le PC/Mac et que l\'IP est bonne.";\n      }\n    }\n\n    function renderDocs() {\n      const box = document.getElementById("docList");\n      if (!docs.length) {\n        box.textContent = "Aucun document trouvé.";\n        return;\n      }\n      box.innerHTML = "";\n      docs.forEach((d, idx) => {\n        const row = document.createElement("div");\n        row.className = "doc-row";\n        row.innerHTML = `\n          <label>\n            <input type="checkbox" class="chk" data-idx="${idx}" checked />\n            <span class="doc-folder">${(d.folders || []).join(" > ")}</span>\n            <strong>${d.name}</strong>\n          </label>`;\n        box.appendChild(row);\n      });\n    }\n\n    function setAllChecks(checked) {\n      document.querySelectorAll(".chk").forEach(el => { el.checked = checked; });\n    }\n\n    async function analyze() {\n      log("Analyse de l\'arborescence en cours...");\n      const res = await api("/analyze", "POST");\n      docs = res.documents || [];\n      renderDocs();\n      log(`Analyse terminée : ${docs.length} document(s).`);\n    }\n\n    async function startDownload() {\n      const selected = Array.from(document.querySelectorAll(".chk:checked"))\n        .map(el => docs[Number(el.dataset.idx)])\n        .filter(Boolean);\n      if (!selected.length) {\n        log("Aucun document sélectionné. Cliquez d\'abord sur \'Analyser le dossier\'.");\n        return;\n      }\n      const outDir = document.getElementById("outInput").value.trim();\n      log(`Téléchargement de ${selected.length} document(s)...`);\n      const res = await api("/download", "POST", {\n        documents: selected,\n        output_dir: outDir || undefined\n      });\n      log(`Terminé : ${res.success} téléchargés, ${res.skipped} existants, ${res.failed} échecs.`);\n    }\n\n    function connectEvents() {\n      if (es) es.close();\n      es = new EventSource(getBaseUrl() + "/events");\n      es.onmessage = (ev) => {\n        try {\n          const m = JSON.parse(ev.data);\n          log(`${m.event}: ${JSON.stringify(m.payload)}`);\n        } catch (_) {}\n      };\n    }\n\n    hostInput.addEventListener("change", () => {\n      refreshStatus();\n      connectEvents();\n    });\n\n    refreshStatus();\n    connectEvents();\n    setInterval(refreshStatus, 4000);\n  </script>\n</body>\n</html>\n'


def resource_path(rel_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / rel_path


def get_lan_ip() -> str:
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def clean_name(name: str, max_len: int = 150) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(name)).rstrip(" .") or "_"
    if len(cleaned) > max_len:
        digest = hashlib.md5(cleaned.encode("utf-8")).hexdigest()[:6]
        cleaned = cleaned[: max_len - 7].rstrip(" .") + "~" + digest
    if cleaned.split(".")[0].upper() in _RESERVED:
        cleaned = "_" + cleaned
    return cleaned


def valid_pdf_file(path: Path) -> bool:
    try:
        if not path.exists() or path.stat().st_size <= 0:
            return False
        with open(path, "rb") as fh:
            return fh.read(4) == b"%PDF"
    except OSError:
        return False


def find_chrome() -> Optional[str]:
    candidates: List[str] = []
    if os.name == "nt":
        for env in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            base = os.environ.get(env)
            if base:
                candidates.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    elif sys.platform == "darwin":
        candidates.append("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
    else:
        for cmd in ("google-chrome", "google-chrome-stable", "chromium"):
            found = shutil.which(cmd)
            if found:
                candidates.append(found)
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def list_cdp_targets(timeout: float = 1.0) -> Optional[List[Dict[str, Any]]]:
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    for host in CDP_HOSTS:
        url = f"http://{host}:{CDP_PORT}/json/list"
        try:
            with opener.open(url, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8", "replace"))
                return [t for t in data if t.get("type") == "page"]
        except Exception:
            continue
    return None


def extract_pdf_bytes_from_cdp_body(body: Dict[str, Any]) -> Optional[bytes]:
    raw = body.get("body", "")
    if not raw:
        return None
    if body.get("base64Encoded"):
        try:
            data = base64.b64decode(raw)
            if data.startswith(b"%PDF"):
                return data
        except Exception:
            return None
        return None

    data = raw.encode("latin-1", "replace")
    if data.startswith(b"%PDF"):
        return data

    stripped = raw.strip()
    if stripped.startswith("{") and stripped.endswith("}"):
        try:
            parsed = json.loads(stripped)
            for key in ("content", "data", "file", "pdf", "base64", "body"):
                val = parsed.get(key) if isinstance(parsed, dict) else None
                if isinstance(val, str) and len(val) > 100:
                    stripped = val.strip()
                    break
        except Exception:
            pass

    if stripped.startswith("data:application/pdf;base64,"):
        stripped = stripped.split(",", 1)[1].strip()

    clean_b64 = re.sub(r"\s+", "", stripped)
    if len(clean_b64) > 100 and re.fullmatch(r"[A-Za-z0-9+/=]+", clean_b64):
        try:
            decoded = base64.b64decode(clean_b64, validate=True)
            if decoded.startswith(b"%PDF"):
                return decoded
        except Exception:
            return None
    return None


JS_HELPERS = r"""
const clean = s => (s || '').replace(/\s+/g, ' ').trim();
const NODE_SELECTOR = 'mat-nested-tree-node, mat-tree-node, li.mat-tree-node';
function ownParts(el) {
  let text = '';
  const icons = [];
  (function rec(n) {
    for (let c = n.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3) text += c.nodeValue;
      else if (c.nodeType === 1) {
        if (c.matches(NODE_SELECTOR)) continue;
        if (c.localName === 'mat-icon') {
          const t = clean(c.textContent);
          if (t) icons.push(t);
          continue;
        }
        rec(c);
      }
    }
  })(el);
  return {text: clean(text), icons};
}
"""

JS_SCAN_CLOSED = JS_HELPERS + r"""
() => {
  const controls = Array.from(document.querySelectorAll('[aria-expanded="false"]'));
  const out = [];
  const seen = new Set();
  for (const control of controls) {
    const node = control.closest('mat-tree-node, li.mat-tree-node, mat-nested-tree-node') || control;
    const p = ownParts(node);
    if (p.icons.includes('insert_drive_file')) continue;
    const label = p.text || clean(node.innerText || '');
    if (!label) continue;
    const rect = node.getBoundingClientRect();
    const aria = node.getAttribute('aria-level') || control.getAttribute('aria-level');
    const key = `${label}|${aria || ''}|${Math.round(rect.left)}`;
    if (seen.has(key)) continue;
    seen.add(key);
    out.push({label, ariaLevel: aria ? parseInt(aria, 10) : null, left: Math.round(rect.left)});
  }
  return out;
}
"""

JS_CLICK_FOLDER = JS_HELPERS + r"""
({wanted}) => {
  const controls = Array.from(document.querySelectorAll('[aria-expanded="false"]'));
  for (const control of controls) {
    const node = control.closest('mat-tree-node, li.mat-tree-node, mat-nested-tree-node') || control;
    const p = ownParts(node);
    if (p.icons.includes('insert_drive_file')) continue;
    const label = p.text || clean(node.innerText || '');
    if (label === wanted.label) {
      node.scrollIntoView({block: 'center', inline: 'nearest'});
      const chevron = Array.from(node.querySelectorAll('mat-icon')).find(x => clean(x.textContent) === 'chevron_right');
      const target = (chevron && (chevron.closest('button') || chevron.parentElement)) || node.querySelector('button') || control;
      target.click();
      return {ok: true};
    }
  }
  return {ok: false};
}
"""

JS_TREE = JS_HELPERS + r"""
() => {
  const elements = Array.from(document.querySelectorAll(NODE_SELECTOR));
  const set = new Set(elements);
  const rows = [];
  for (const el of elements) {
    const p = ownParts(el);
    const isDoc = p.icons.includes('insert_drive_file');
    if (!isDoc || !p.text) continue;
    const folders = [];
    let cur = el.parentElement;
    while (cur) {
      if (set.has(cur) && !ownParts(cur).icons.includes('insert_drive_file')) {
        const fname = ownParts(cur).text;
        if (fname && folders[folders.length - 1] !== fname) folders.push(fname);
      }
      cur = cur.parentElement;
    }
    folders.reverse();
    rows.push({name: p.text, folders});
  }
  return rows;
}
"""

JS_CLICK_DOC = JS_HELPERS + r"""
({wanted, folders}) => {
  const wn = clean(wanted);
  const wf = folders.map(clean);
  const items = Array.from(document.querySelectorAll(NODE_SELECTOR)).filter(el => !el.querySelector(NODE_SELECTOR));
  for (const li of items) {
    const p = ownParts(li);
    if (p.text !== wn || !p.icons.includes('insert_drive_file')) continue;
    const anc = [];
    let cur = li.parentElement;
    while (cur) {
      if (cur.matches && cur.matches(NODE_SELECTOR) && !ownParts(cur).icons.includes('insert_drive_file')) {
        const fname = ownParts(cur).text;
        if (fname) anc.push(fname);
      }
      cur = cur.parentElement;
    }
    anc.reverse();
    if (anc.length === wf.length && anc.every((v, i) => v === wf[i])) {
      li.scrollIntoView({block: 'center', inline: 'center'});
      const txtEl = Array.from(li.querySelectorAll('span, div, p, a, button')).find(e => clean(e.textContent) === wn) || li;
      txtEl.click();
      return {ok: true};
    }
  }
  return {ok: false};
}
"""


class JobManager:
    def __init__(self) -> None:
        self.cancel_event = asyncio.Event()
        self.subscribers: List[asyncio.Queue] = []
        self.documents: List[Dict[str, Any]] = []
        self.last_report: Optional[str] = None
        self.last_dossier_dir: Optional[str] = None
        self.running = False

    async def emit(self, event_type: str, payload: Any) -> None:
        msg = json.dumps({"event": event_type, "payload": payload, "ts": datetime.now().isoformat()})
        for q in list(self.subscribers):
            await q.put(msg)

    def status(self) -> Dict[str, Any]:
        targets = list_cdp_targets()
        chrome_ok = targets is not None
        just_pages = [t for t in (targets or []) if JUST_HOST in (t.get("url") or "")]
        dossier_key = ""
        for t in just_pages:
            m = DOSSIER_URL_RE.search(t.get("url") or "")
            if m:
                dossier_key = m.group(1)
                break
        lan_base = f"http://{get_lan_ip()}:{API_PORT}"
        return {
            "chrome": chrome_ok,
            "justconsult": bool(just_pages),
            "dossier_open": bool(dossier_key),
            "dossier_key": dossier_key,
            "running": self.running,
            "analyzed_count": len(self.documents),
            "lan_url": lan_base,
            "mobile_url": f"{lan_base}/mobile",
            "has_zip": bool(self.last_dossier_dir and os.path.isdir(self.last_dossier_dir)),
        }

    async def launch_chrome(self) -> None:
        exe = find_chrome()
        if not exe:
            raise HTTPException(status_code=400, detail="Google Chrome introuvable sur cette machine.")
        PROFILE_DIR.mkdir(parents=True, exist_ok=True)
        args = [
            exe,
            f"--remote-debugging-port={CDP_PORT}",
            f"--user-data-dir={PROFILE_DIR}",
            "--no-first-run",
            "--no-default-browser-check",
            START_URL,
        ]
        subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    async def _get_just_page(self, pw):
        targets = list_cdp_targets()
        if not targets:
            raise HTTPException(status_code=409, detail="Chrome en mode debug non détecté.")
        browser = await pw.chromium.connect_over_cdp(f"http://127.0.0.1:{CDP_PORT}")
        for ctx in browser.contexts:
            for page in ctx.pages:
                if JUST_HOST in (page.url or ""):
                    return browser, page
        raise HTTPException(status_code=409, detail="Onglet JustConsult introuvable.")

    async def analyze(self) -> List[Dict[str, Any]]:
        if self.running:
            raise HTTPException(status_code=409, detail="Une opération est déjà en cours.")
        self.running = True
        self.cancel_event.clear()
        try:
            async with async_playwright() as pw:
                browser, page = await self._get_just_page(pw)
                opened = 0
                while not self.cancel_event.is_set():
                    closed = await page.evaluate(JS_SCAN_CLOSED)
                    if not closed:
                        break
                    res = await page.evaluate(JS_CLICK_FOLDER, {"wanted": closed[0]})
                    if not res.get("ok"):
                        break
                    opened += 1
                    await asyncio.sleep(0.25)
                    await self.emit("progress", {"phase": "expand", "opened": opened, "remaining": len(closed) - 1})

                raw_docs = await page.evaluate(JS_TREE)
                seen = set()
                docs: List[Dict[str, Any]] = []
                for row in raw_docs:
                    name = re.sub(r"\s+", " ", row.get("name", "")).strip()
                    if not name or name in ICON_TOKENS:
                        continue
                    folders = [re.sub(r"\s+", " ", f).strip() for f in row.get("folders", [])]
                    key = tuple(folders) + (name,)
                    if key not in seen:
                        seen.add(key)
                        docs.append({"name": name, "folders": folders})
                self.documents = docs
                await browser.close()
                await self.emit("analyzed", {"count": len(docs), "documents": docs})
                return docs
        finally:
            self.running = False

    async def download(self, selected_docs: List[Dict[str, Any]], output_dir: str) -> Dict[str, Any]:
        if not selected_docs:
            raise HTTPException(status_code=400, detail="Aucun document sélectionné. Cliquez d'abord sur 'Analyser le dossier'.")
        if self.running:
            raise HTTPException(status_code=409, detail="Une opération est déjà en cours.")
        self.running = True
        self.cancel_event.clear()
        out_root = Path(output_dir or str(DEFAULT_OUTPUT)).expanduser()
        out_root.mkdir(parents=True, exist_ok=True)
        rows: List[List[Any]] = []
        success = skipped = failed = 0

        try:
            async with async_playwright() as pw:
                browser, page = await self._get_just_page(pw)
                cdp = await page.context.new_cdp_session(page)
                await cdp.send("Network.enable")

                responses_200: Dict[str, Dict[str, Any]] = {}
                finished_ids: set[str] = set()
                ignored_types = {"Stylesheet", "Script", "Image", "Font", "Media", "Manifest"}
                browser_downloads: List[Any] = []

                def on_resp(params: Dict[str, Any]) -> None:
                    r = params.get("response", {})
                    if r.get("status") != 200:
                        return
                    if params.get("type") in ignored_types:
                        return
                    responses_200[params["requestId"]] = {
                        "url": str(r.get("url", "")),
                        "mime": str(r.get("mimeType", "")),
                    }

                def on_fin(params: Dict[str, Any]) -> None:
                    req_id = params.get("requestId")
                    if req_id:
                        finished_ids.add(req_id)

                def on_dl(dl: Any) -> None:
                    browser_downloads.append(dl)

                cdp.on("Network.responseReceived", on_resp)
                cdp.on("Network.loadingFinished", on_fin)
                page.on("download", on_dl)

                try:
                    for idx, doc in enumerate(selected_docs, 1):
                        if self.cancel_event.is_set():
                            break

                        folders = doc.get("folders") or []
                        doc_name = doc.get("name") or f"document_{idx}"
                        target = out_root.joinpath(*(clean_name(f) for f in folders), f"{clean_name(doc_name)}.pdf")

                        if valid_pdf_file(target):
                            skipped += 1
                            rows.append([idx, " > ".join(folders), doc_name, "Overgeslagen", target.stat().st_size, ""])
                            await self.emit("doc_done", {"index": idx, "total": len(selected_docs), "status": "skipped", "name": doc_name})
                            continue

                        responses_200.clear()
                        finished_ids.clear()
                        browser_downloads.clear()

                        clicked = await page.evaluate(JS_CLICK_DOC, {"wanted": doc_name, "folders": folders})
                        if not clicked.get("ok"):
                            failed += 1
                            rows.append([idx, " > ".join(folders), doc_name, "Mislukt", 0, "Document niet gevonden in boom"])
                            await self.emit("doc_done", {"index": idx, "total": len(selected_docs), "status": "failed", "name": doc_name, "reason": "Clic impossible dans l'arbre"})
                            continue

                        pdf_bytes: Optional[bytes] = None
                        last_err = "Geen PDF-response binnen 30s"
                        deadline = time.time() + 30

                        while time.time() < deadline and not self.cancel_event.is_set():
                            if browser_downloads:
                                dl = browser_downloads.pop(0)
                                tmp_dl = target.with_suffix(".dl.tmp")
                                target.parent.mkdir(parents=True, exist_ok=True)
                                await dl.save_as(str(tmp_dl))
                                if valid_pdf_file(tmp_dl):
                                    pdf_bytes = tmp_dl.read_bytes()
                                tmp_dl.unlink(missing_ok=True)
                                if pdf_bytes:
                                    break

                            for req_id in list(finished_ids):
                                if req_id not in responses_200:
                                    continue
                                try:
                                    body = await cdp.send("Network.getResponseBody", {"requestId": req_id})
                                    extracted = extract_pdf_bytes_from_cdp_body(body)
                                    if extracted:
                                        pdf_bytes = extracted
                                        break
                                except Exception as exc:
                                    last_err = f"CDP body: {exc}"
                                    responses_200.pop(req_id, None)

                            if pdf_bytes:
                                break
                            await asyncio.sleep(0.2)

                        if pdf_bytes:
                            target.parent.mkdir(parents=True, exist_ok=True)
                            tmp = target.with_suffix(".pdf.part")
                            tmp.write_bytes(pdf_bytes)
                            os.replace(tmp, target)
                            success += 1
                            rows.append([idx, " > ".join(folders), doc_name, "Gedownload", len(pdf_bytes), ""])
                            await self.emit("doc_done", {"index": idx, "total": len(selected_docs), "status": "ok", "name": doc_name})
                        else:
                            failed += 1
                            rows.append([idx, " > ".join(folders), doc_name, "Mislukt", 0, last_err])
                            await self.emit("doc_done", {"index": idx, "total": len(selected_docs), "status": "failed", "name": doc_name, "reason": last_err})
                finally:
                    try:
                        page.remove_listener("download", on_dl)
                    except Exception:
                        pass
                    await cdp.detach()
                    await browser.close()
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(status_code=500, detail=f"Erreur téléchargement PDF : {exc}") from exc
        finally:
            self.running = False

        roots = {d["folders"][0] for d in selected_docs if d.get("folders")}
        dossier_dir = out_root / clean_name(next(iter(roots))) if len(roots) == 1 else out_root
        dossier_dir.mkdir(parents=True, exist_ok=True)
        self.last_dossier_dir = str(dossier_dir)

        report_path = dossier_dir / f"_rapport_{datetime.now():%Y%m%d_%H%M%S}.csv"
        with open(report_path, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["Nr", "Map", "Document", "Status", "Grootte (bytes)", "Opmerking"])
            w.writerows(rows)
        self.last_report = str(report_path)

        summary = {
            "success": success,
            "skipped": skipped,
            "failed": failed,
            "report": self.last_report,
            "dossier_dir": self.last_dossier_dir,
        }
        await self.emit("download_done", summary)
        return summary

    def build_zip_stream(self) -> io.BytesIO:
        if not self.last_dossier_dir or not os.path.isdir(self.last_dossier_dir):
            raise HTTPException(status_code=404, detail="Aucun dossier téléchargé disponible pour le ZIP.")
        base_dir = Path(self.last_dossier_dir)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for file_path in base_dir.rglob("*"):
                if file_path.is_file():
                    zf.write(file_path, arcname=file_path.relative_to(base_dir.parent))
        buf.seek(0)
        return buf


class DownloadRequest(BaseModel):
    documents: List[Dict[str, Any]]
    output_dir: str = str(DEFAULT_OUTPUT)


app = FastAPI(title="Strafdossier Downloader API")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])
manager = JobManager()


@app.get("/", response_class=HTMLResponse)
async def serve_ui():
    html_file = resource_path("index.html")
    if html_file.exists():
        return HTMLResponse(html_file.read_text(encoding="utf-8"))
    return HTMLResponse(EMBEDDED_DESKTOP_HTML)


@app.get("/mobile", response_class=HTMLResponse)
async def serve_mobile_ui():
    mobile_file = resource_path("mobile_app.html")
    if mobile_file.exists():
        return HTMLResponse(mobile_file.read_text(encoding="utf-8"))
    return HTMLResponse(EMBEDDED_MOBILE_HTML)


@app.get("/status")
async def get_status():
    return manager.status()


@app.post("/chrome/launch")
async def launch_chrome():
    await manager.launch_chrome()
    return {"ok": True}


@app.post("/analyze")
async def run_analyze():
    docs = await manager.analyze()
    return {"count": len(docs), "documents": docs}


@app.post("/download")
async def run_download(req: DownloadRequest):
    return await manager.download(req.documents, req.output_dir)


@app.post("/stop")
async def stop_job():
    manager.cancel_event.set()
    return {"ok": True}


@app.get("/report")
async def download_report():
    if not manager.last_report or not os.path.exists(manager.last_report):
        raise HTTPException(status_code=404, detail="Aucun rapport CSV disponible.")
    return FileResponse(manager.last_report, filename=os.path.basename(manager.last_report))


@app.get("/download-zip")
async def download_zip():
    buf = manager.build_zip_stream()
    folder_name = os.path.basename(manager.last_dossier_dir or "JustOnWeb_Dossier")
    filename = f"{clean_name(folder_name)}_{datetime.now():%Y%m%d_%H%M}.zip"
    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/events")
async def sse_events():
    q: asyncio.Queue = asyncio.Queue()
    manager.subscribers.append(q)

    async def gen():
        try:
            while True:
                msg = await q.get()
                yield f"data: {msg}\n\n"
        finally:
            manager.subscribers.remove(q)

    return StreamingResponse(gen(), media_type="text/event-stream")


def get_startup_log_path() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / "strafdossier_startup.log"
    return Path(__file__).resolve().parent / "strafdossier_startup.log"


def write_startup_log(msg: str) -> None:
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n"
    for target in (get_startup_log_path(), DATA_DIR / "strafdossier_startup.log"):
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            with open(target, "a", encoding="utf-8") as fh:
                fh.write(line)
        except Exception:
            pass


def is_port_in_use(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.4)
        return s.connect_ex(("127.0.0.1", port)) == 0


def open_browser_when_ready():
    url = f"http://127.0.0.1:{API_PORT}"
    deadline = time.time() + 30.0
    ready = False
    while time.time() < deadline:
        try:
            opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            with opener.open(f"{url}/status", timeout=0.6) as resp:
                if resp.status == 200:
                    ready = True
                    break
        except Exception:
            time.sleep(0.3)
    write_startup_log(f"Serveur prêt={ready} | LAN_IP={get_lan_ip()} | Ouverture navigateur sur {url}")
    try:
        opened = webbrowser.open(url)
        write_startup_log(f"webbrowser.open({url}) -> {opened}")
        if not opened and os.name == "nt":
            os.startfile(url)
            write_startup_log(f"Fallback os.startfile({url}) exécuté")
    except Exception as exc:
        write_startup_log(f"Erreur ouverture navigateur : {exc}")


if __name__ == "__main__":
    write_startup_log("=== Démarrage StrafdossierDownloader ===")
    write_startup_log(f"Exécutable={sys.executable} | Frozen={getattr(sys, 'frozen', False)} | LAN_IP={get_lan_ip()} | Port={API_PORT}")
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    if is_port_in_use(API_PORT):
        write_startup_log(f"Port {API_PORT} déjà occupé : ouverture directe du navigateur sur http://127.0.0.1:{API_PORT}")
        try:
            webbrowser.open(f"http://127.0.0.1:{API_PORT}")
        except Exception as exc:
            write_startup_log(f"Erreur ouverture navigateur (port déjà actif) : {exc}")
        sys.exit(0)
    threading.Thread(target=open_browser_when_ready, daemon=True).start()
    try:
        uvicorn.run(app, host="0.0.0.0", port=API_PORT, log_config=None, access_log=False)
    except Exception as exc:
        write_startup_log(f"CRASH uvicorn.run : {exc}")
        raise
