#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import gc
import re
import sys
import time
import json
import uuid
import hmac
import ssl
import atexit
import random
import socket
import http.client
import shutil
import zipfile
import tempfile
import webbrowser
import html as _html
import hashlib
import traceback
import threading
import subprocess
import urllib.error
import urllib.parse
import urllib.request
from collections import deque
from pathlib import Path
from email.parser import BytesParser
from email.policy import default as email_default
from datetime import datetime, timedelta, timezone
from http.server import HTTPServer, BaseHTTPRequestHandler
from socketserver import ThreadingMixIn

# Force UTF-8 stdio on Windows so emojis/Malay characters never trigger cp1252 UnicodeEncodeError
for _stdio_name in ("stdout", "stderr"):
    _stdio_stream = getattr(sys, _stdio_name, None)
    if _stdio_stream is not None and hasattr(_stdio_stream, "reconfigure"):
        try:
            _stdio_stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

# Built-in Windows "caffeinate" keep-awake (screen can turn off & rest; system & Wi-Fi stay awake)
_WIN_ES_CONTINUOUS = 0x80000000
_WIN_ES_SYSTEM_REQUIRED = 0x00000001
_win_keep_awake_warned = [False]

def _win_keep_awake_refresh(enable=True):
    """Prevent Windows sleep while allowing display power-off (no ES_DISPLAY_REQUIRED)."""
    if sys.platform != "win32":
        return False
    try:
        import ctypes
        flags = (_WIN_ES_CONTINUOUS | _WIN_ES_SYSTEM_REQUIRED) if enable else _WIN_ES_CONTINUOUS
        res = ctypes.windll.kernel32.SetThreadExecutionState(flags)
        return bool(res)
    except Exception as e:
        if not _win_keep_awake_warned[0]:
            _win_keep_awake_warned[0] = True
            print(f"[KeepAwake] Windows SetThreadExecutionState warning: {e}", flush=True)
        return False

def _start_windows_keep_awake_daemon():
    if sys.platform != "win32":
        return
    _win_keep_awake_refresh(True)
    atexit.register(_win_keep_awake_refresh, False)
    def _ka_loop():
        while True:
            time.sleep(30.0)
            _win_keep_awake_refresh(True)
    threading.Thread(target=_ka_loop, daemon=True).start()

# Force Playwright browsers into a writable user cache directory BEFORE importing playwright
# so frozen PyInstaller .app/.exe builds (and macOS AppTranslocation) never default to
# PLAYWRIGHT_BROWSERS_PATH="0" (read-only .app/Contents/Resources/playwright/driver/package/.local-browsers).
if sys.platform == "darwin":
    PLAYWRIGHT_BROWSERS_DIR = os.path.expanduser("~/Library/Caches/ms-playwright")
elif sys.platform.startswith("win"):
    PLAYWRIGHT_BROWSERS_DIR = os.path.join(
        os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
        "ms-playwright",
    )
else:
    PLAYWRIGHT_BROWSERS_DIR = os.path.expanduser("~/.cache/ms-playwright")
os.environ["PLAYWRIGHT_BROWSERS_PATH"] = PLAYWRIGHT_BROWSERS_DIR
try:
    os.makedirs(PLAYWRIGHT_BROWSERS_DIR, exist_ok=True)
except Exception:
    pass

import pandas as pd
from playwright.sync_api import sync_playwright

PORT = 8768
_IS_FROZEN = bool(getattr(sys, "frozen", False))
BUNDLE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
BASE_DIR = (os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ETrust_Suite", "ETrust_Enricher_S2") if sys.platform.startswith("win") else os.path.expanduser("~/ETrust_Suite/ETrust_Enricher_S2")) if _IS_FROZEN else os.path.dirname(os.path.abspath(__file__))
if not _IS_FROZEN and sys.platform.startswith("win"):
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def _resolve_desktop_dir():
    home = os.path.expanduser("~")
    if sys.platform.startswith("win"):
        od = os.path.join(home, "OneDrive", "Desktop")
        if os.path.isdir(od):
            return od
    desk = os.path.join(home, "Desktop")
    if os.path.isdir(desk):
        return desk
    od = os.path.join(home, "OneDrive", "Desktop")
    if os.path.isdir(od):
        return od
    return desk

DESKTOP_DIR = _resolve_desktop_dir()
EXTRACTED_EXCEL_DIR = os.path.join(DESKTOP_DIR, "ETrust_Extracted_Excel")
EXCEL_DIR = os.path.join(BASE_DIR, "Excel_Files")
VAULT_DIR = os.path.join(BASE_DIR, "Vault")
VAULT_INDEX_FILE = os.path.join(VAULT_DIR, "vault_index.json")
UNLOCKED_EXPORTS_DIR = os.path.join(BASE_DIR, "Unlocked_Exports")
_vault_lock = threading.RLock()
S1_EXCEL_DIR = os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Extractor_S1", "Excel_Files")) if (_IS_FROZEN or os.path.isdir(os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Extractor_S1", "Excel_Files")))) else os.path.expanduser("~/Desktop/ETrust_Data/Excel_Files")
if not _IS_FROZEN and sys.platform.startswith("win"):
    _win_sib_s1 = os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Data", "Excel_Files"))
    if os.path.isdir(_win_sib_s1) or not os.path.isdir(S1_EXCEL_DIR):
        S1_EXCEL_DIR = _win_sib_s1
LICENSE_FILE = os.path.join(BASE_DIR, "license.txt")
ADMIN_HISTORY_FILE = os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/key_history.json")
if not _IS_FROZEN and sys.platform.startswith("win"):
    _win_sib_hist = os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Admin_Key_Gen", "key_history.json"))
    if os.path.isfile(_win_sib_hist) or not os.path.isfile(ADMIN_HISTORY_FILE):
        ADMIN_HISTORY_FILE = _win_sib_hist
COUNTER_FILE = os.path.join(BASE_DIR, "session_counter.json")
ENRICHMENT_LEDGER_FILE = os.path.join(BASE_DIR, "enrichment_state.json")
S1_ROWS_CACHE_FILE = os.path.join(BASE_DIR, "s1_rows_cache.json")
VERSION_FILE = os.path.join(BASE_DIR, "version.json")
BACKUPS_DIR = os.path.join(BASE_DIR, "BACKUPS")

def _is_s2_output_filename(fn):
    if not fn or not fn.lower().endswith(".xlsx"):
        return False
    if fn.startswith("~$") or fn.startswith("S2_running_") or fn == "Master_Enriched.xlsx":
        return False
    if fn.startswith("S1_") or fn.startswith("Batch"):
        return False
    return True

def _unify_s2_excel_exports_once():
    """Copy existing historical S2 .xlsx exports into Desktop/ETrust_Extracted_Excel without deleting originals."""
    import shutil
    try:
        os.makedirs(EXTRACTED_EXCEL_DIR, exist_ok=True)
    except Exception:
        return
    for src_dir, only_s2_prefixed in ((EXCEL_DIR, False), (DESKTOP_DIR, True)):
        if not os.path.isdir(src_dir):
            continue
        if os.path.realpath(src_dir) == os.path.realpath(EXTRACTED_EXCEL_DIR):
            continue
        try:
            for fn in os.listdir(src_dir):
                if not _is_s2_output_filename(fn):
                    continue
                if only_s2_prefixed and not fn.startswith("S2_"):
                    continue
                src_fp = os.path.join(src_dir, fn)
                dst_fp = os.path.join(EXTRACTED_EXCEL_DIR, fn)
                if os.path.isfile(src_fp) and not os.path.exists(dst_fp):
                    try:
                        shutil.copy2(src_fp, dst_fp)
                    except Exception:
                        pass
        except Exception:
            pass

def _find_s2_excel_path(filename):
    safe_fn = os.path.basename(str(filename or "").strip())
    if not safe_fn:
        return ""
    for d in (EXTRACTED_EXCEL_DIR, EXCEL_DIR):
        cand = os.path.join(d, safe_fn)
        if os.path.isfile(cand):
            return cand
    return ""

def _list_s2_output_files():
    seen = {}
    for d in (EXTRACTED_EXCEL_DIR, EXCEL_DIR):
        if not os.path.isdir(d):
            continue
        try:
            for fn in os.listdir(d):
                if not _is_s2_output_filename(fn):
                    continue
                fp = os.path.join(d, fn)
                if not os.path.isfile(fp):
                    continue
                mt = os.path.getmtime(fp)
                if fn not in seen or mt > seen[fn][0]:
                    seen[fn] = (mt, fn, fp)
        except Exception:
            pass
    return sorted(seen.values(), key=lambda x: x[0], reverse=True)

def _resource_path(filename):
    for d in (BUNDLE_DIR, BASE_DIR):
        cand = os.path.join(d, filename)
        if os.path.exists(cand):
            return cand
    return os.path.join(BASE_DIR, filename)

DEFAULT_RELAY_SECRET = "ETRUST_RELAY_2026_SHARED_KEY"

def _seed_frozen_defaults():
    os.makedirs(BASE_DIR, exist_ok=True)
    os.makedirs(EXCEL_DIR, exist_ok=True)
    os.makedirs(VAULT_DIR, exist_ok=True)
    if DEVICE_ID in OWNER_WHITELIST:
        os.makedirs(EXTRACTED_EXCEL_DIR, exist_ok=True)
        _unify_s2_excel_exports_once()
    if not _IS_FROZEN:
        return
    b_tel = os.path.join(BUNDLE_DIR, "telemetry_config.json")
    u_tel = os.path.join(BASE_DIR, "telemetry_config.json")
    if os.path.isfile(b_tel):
        try:
            with open(b_tel, "r", encoding="utf-8") as bf:
                b_cfg = json.load(bf)
            if not isinstance(b_cfg, dict):
                b_cfg = {}
            if not os.path.isfile(u_tel):
                shutil.copy2(b_tel, u_tel)
            else:
                with open(u_tel, "r", encoding="utf-8") as uf:
                    u_cfg = json.load(uf)
                if not isinstance(u_cfg, dict):
                    u_cfg = {}
                merged = dict(u_cfg)
                changed = False
                for k in ("cloud_webhook_url", "relay_secret", "bot_token", "chat_id", "bot_username", "local_fleet_url"):
                    bv = b_cfg.get(k)
                    uv = merged.get(k)
                    if bv and (not uv or (k in ("cloud_webhook_url", "relay_secret", "bot_token", "chat_id") and uv != bv)):
                        merged[k] = bv
                        changed = True
                if isinstance(b_cfg.get("device_names"), dict) and b_cfg["device_names"]:
                    dn = dict(merged.get("device_names") or {})
                    for dk, dv in b_cfg["device_names"].items():
                        if dk and dv and dn.get(dk) != dv:
                            dn[dk] = dv
                            changed = True
                    merged["device_names"] = dn
                if b_cfg.get("bot_token") and b_cfg.get("chat_id") and not merged.get("telegram_enabled"):
                    merged["telegram_enabled"] = True
                    changed = True
                if "enabled" not in merged:
                    merged["enabled"] = True
                    changed = True
                if changed:
                    with open(u_tel, "w", encoding="utf-8") as uf:
                        json.dump(merged, uf, indent=2, ensure_ascii=False)
                        uf.write("\n")
        except Exception:
            pass
    b_ver = os.path.join(BUNDLE_DIR, "version.json")
    if os.path.isfile(b_ver):
        try:
            with open(b_ver, "r", encoding="utf-8") as f:
                bv = json.load(f)
            need_copy = not os.path.isfile(VERSION_FILE)
            if not need_copy:
                with open(VERSION_FILE, "r", encoding="utf-8") as f:
                    uv = json.load(f)
                def _sv(v):
                    return tuple(int(re.sub(r"[^0-9]", "", p) or 0) for p in str(v or "0.0.0").split(".")[:3])
                if _sv(bv.get("version")) > _sv(uv.get("version")):
                    need_copy = True
            if need_copy:
                shutil.copy2(b_ver, VERSION_FILE)
        except Exception:
            pass

chromium_setup_lock = threading.Lock()
chromium_setup_state = {
    "ready": False,
    "installing": False,
    "percent": 0,
    "message": "Checking browser engine...",
    "error": "",
}

MASTER_OWNER_ID = ""
OWNER_WHITELIST = set()
APP_CODE = "S2"
MASTER_SECRET = b"ETRUST_SUITE_V1_OFFLINE_HMAC_SECRET_2026_EC32F10E"
S2_APP_SALT = b"APP_SALT::ETRUST_ENRICHER_S2::PORT_8768"

os.makedirs(EXCEL_DIR, exist_ok=True)

state = {
    "is_running": False,
    "is_paused": False,
    "stop_requested": False,
    "status_mode": "",
    "status_alert": "",
    "last_skip_message": "",
    "logs": ["[System] Ready. Upload an Excel sheet to begin."],
    "progress": {"current": 0, "total": 0, "saved": 0, "enriched": 0, "percent": 0, "eta": "Waiting to start...", "eta_seconds": None, "eta_finish_time": "", "eta_label": ""},
    "uploaded_filename": None,
    "display_filename": None,
    "current_output_file": None,
    "current_df": None,
    "queued_df": None,
    "queued_label": "",
    "queued_filenames": [],
    "latest_df": None,
    "latest_output_file": None
}
state_lock = threading.Lock()
ledger_lock = threading.RLock()
_s1_cache_lock = threading.Lock()
_s1_rows_cache = {}
_s1_cache_ready = [False]
_s1_cache_dirty = [False]
_s1_cache_flush_scheduled = [False]
_enrichment_ledger_cache = [None]
_enrichment_ledger_mtime = [None]
_enriched_keys_cache = [set()]
_telemetry_lock = threading.Lock()
_last_live_emit = [0.0]
_last_cmd_poll = [0.0]
_pending_recent_ids = []
STALL_WATCHDOG_SEC = 120.0
MAX_CONSECUTIVE_SKIPS = 10
SKIP_LIMIT_ALERT_MSG = "Auto-stopped after 10 consecutive skips — check for blocking pop-up"


def add_log(msg):
    timestamp = datetime.now().strftime("%H:%M:%S")
    entry = f"[{timestamp}] {msg}"
    print(entry, flush=True)
    with state_lock:
        state["logs"].append(entry)
        if len(state["logs"]) > 500:
            state["logs"] = state["logs"][-500:]

def _load_telemetry_config():
    candidates = [
        os.path.join(BASE_DIR, "telemetry_config.json"),
        os.path.join(BUNDLE_DIR, "telemetry_config.json"),
        os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Admin_Key_Gen", "telemetry_config.json")),
        os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/telemetry_config.json"),
    ]
    merged = {
        "enabled": True,
        "telegram_enabled": False,
        "local_fleet_url": "http://127.0.0.1:8777/api/telemetry",
        "cloud_webhook_url": "",
        "relay_secret": DEFAULT_RELAY_SECRET,
        "bot_token": "",
        "chat_id": "",
        "device_names": {},
    }
    found = False
    for path in reversed(candidates):
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                if isinstance(cfg, dict):
                    found = True
                    for k, v in cfg.items():
                        if k == "device_names" and isinstance(v, dict):
                            merged["device_names"].update(v)
                        elif v not in (None, ""):
                            merged[k] = v
                        elif k in ("enabled", "telegram_enabled") and k in cfg:
                            if not merged.get(k):
                                merged[k] = bool(v)
            except Exception:
                pass
    if merged.get("bot_token") and merged.get("chat_id") and not found:
        merged["telegram_enabled"] = True
    if not merged.get("relay_secret"):
        merged["relay_secret"] = DEFAULT_RELAY_SECRET
    return merged

DEFAULT_UPDATE_MANIFEST_URL = "https://raw.githubusercontent.com/AriefCarlos/etrust-suite-releases/main/manifest.json"

def _load_version_info():
    info = {"version": "1.0.0", "update_manifest_url": DEFAULT_UPDATE_MANIFEST_URL}
    for cand in (os.path.join(BUNDLE_DIR, "version.json"), VERSION_FILE):
        if cand and os.path.exists(cand):
            try:
                with open(cand, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    if data.get("version"):
                        info["version"] = str(data["version"]).strip()
                    mu = str(data.get("update_manifest_url") or "").strip()
                    if mu:
                        info["update_manifest_url"] = mu
            except Exception:
                pass
    if not info.get("update_manifest_url"):
        info["update_manifest_url"] = DEFAULT_UPDATE_MANIFEST_URL
    return info

def _parse_semver(ver_str):
    parts = []
    for tok in str(ver_str or "0").lstrip("vV").split("."):
        digits = "".join(ch for ch in tok if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts[:3])

_chromium_install_exec_lock = threading.Lock()

def _has_system_chrome():
    """Fast check whether Google Chrome is already installed on this Mac or Windows laptop."""
    if sys.platform == "darwin":
        cands = [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            os.path.expanduser("~/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
        ]
    elif sys.platform.startswith("win"):
        cands = []
        for env_k in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_k, "")
            if base:
                cands.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    else:
        cands = ["/usr/bin/google-chrome", "/usr/bin/google-chrome-stable"]
    return any(os.path.isfile(c) for c in cands)

def _has_system_edge():
    """Fast check whether Microsoft Edge is installed on Windows."""
    if not sys.platform.startswith("win"):
        return False
    cands = []
    for env_k in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        base = os.environ.get(env_k, "")
        if base:
            cands.append(os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"))
    return any(os.path.isfile(c) for c in cands)

def _is_playwright_chromium_installed():
    """Fast check (<5ms) whether Playwright Chromium is already installed in writable user cache."""
    roots = [PLAYWRIGHT_BROWSERS_DIR]
    env_p = (os.environ.get("PLAYWRIGHT_BROWSERS_PATH") or "").strip()
    if env_p and env_p != "0" and env_p not in roots:
        roots.insert(0, env_p)
    for r in roots:
        if not r or not os.path.isdir(r):
            continue
        try:
            for entry in os.listdir(r):
                if not entry.startswith("chromium-"):
                    continue
                sub = os.path.join(r, entry)
                if not os.path.isdir(sub):
                    continue
                for rel in (
                    os.path.join("chrome-mac", "Chromium.app", "Contents", "MacOS", "Chromium"),
                    os.path.join("chrome-mac-arm64", "Google Chrome for Testing.app", "Contents", "MacOS", "Google Chrome for Testing"),
                    os.path.join("chrome-mac-x64", "Google Chrome for Testing.app", "Contents", "MacOS", "Google Chrome for Testing"),
                    os.path.join("chrome-win", "chrome.exe"),
                    os.path.join("chrome-win64", "chrome.exe"),
                    os.path.join("chrome-linux", "chrome"),
                ):
                    if os.path.isfile(os.path.join(sub, rel)):
                        return True
        except Exception:
            pass
    return False

def _install_playwright_chromium_worker():
    """Zero-Terminal automatic Playwright Chromium downloader using Playwright's bundled Node driver."""
    with chromium_setup_lock:
        if chromium_setup_state["installing"]:
            return
        if _has_system_chrome():
            chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser ready (Google Chrome)", "error": ""})
            return
        if _has_system_edge():
            chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser ready (Microsoft Edge)", "error": ""})
            return
        if _is_playwright_chromium_installed():
            chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser engine ready", "error": ""})
            return
        chromium_setup_state.update({
            "ready": False,
            "installing": True,
            "percent": 5,
            "message": "First-time setup: Downloading browser engine (~150 MB)...",
            "error": "",
        })
    try:
        with _chromium_install_exec_lock:
            os.environ["PLAYWRIGHT_BROWSERS_PATH"] = PLAYWRIGHT_BROWSERS_DIR
            os.makedirs(PLAYWRIGHT_BROWSERS_DIR, exist_ok=True)
            from playwright._impl._driver import compute_driver_executable, get_driver_env
            driver_exec, driver_cli = compute_driver_executable()
            cmd = [str(driver_exec), str(driver_cli), "install", "chromium"]
            env = get_driver_env()
            env["PLAYWRIGHT_BROWSERS_PATH"] = PLAYWRIGHT_BROWSERS_DIR
            kw = {
                "stdout": subprocess.PIPE,
                "stderr": subprocess.STDOUT,
                "text": True,
                "bufsize": 1,
                "env": env,
            }
            if sys.platform.startswith("win"):
                kw["creationflags"] = 0x08000000
            proc = subprocess.Popen(cmd, **kw)
            last_line = ""
            if proc.stdout:
                for raw_ln in proc.stdout:
                    ln = (raw_ln or "").strip()
                    if not ln:
                        continue
                    last_line = ln
                    m_pct = re.search(r"(\d{1,3})%", ln)
                    with chromium_setup_lock:
                        if m_pct:
                            p_val = max(5, min(99, int(m_pct.group(1))))
                            chromium_setup_state["percent"] = p_val
                            chromium_setup_state["message"] = f"First-time setup: Downloading browser engine ({p_val}%)..."
                        elif "downloading" in ln.lower():
                            chromium_setup_state["message"] = "First-time setup: Downloading Chromium browser engine..."
            rc = proc.wait()
        if rc == 0 or _is_playwright_chromium_installed():
            with chromium_setup_lock:
                chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser engine ready!", "error": ""})
            add_log("✅ First-time setup complete: Browser engine installed automatically.")
        else:
            err_msg = last_line or f"Installer exited with code {rc}"
            with chromium_setup_lock:
                chromium_setup_state.update({"ready": False, "installing": False, "percent": 0, "message": "Browser setup needs retry", "error": err_msg[:220]})
    except Exception as e:
        with chromium_setup_lock:
            chromium_setup_state.update({"ready": False, "installing": False, "percent": 0, "message": "Browser setup needs retry", "error": str(e)[:220]})

def _ensure_playwright_chromium_async():
    if _has_system_chrome():
        with chromium_setup_lock:
            chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser ready (Google Chrome)", "error": ""})
        return
    if _has_system_edge():
        with chromium_setup_lock:
            chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser ready (Microsoft Edge)", "error": ""})
        return
    if _is_playwright_chromium_installed():
        with chromium_setup_lock:
            chromium_setup_state.update({"ready": True, "installing": False, "percent": 100, "message": "Browser engine ready", "error": ""})
        return
    threading.Thread(target=_install_playwright_chromium_worker, daemon=True).start()

def _launch_browser_with_fallback(p, headless=False, slow_mo=50, args=None):
    """Launch browser in priority order:
    1. Already-installed Google Chrome (channel='chrome')
    2. Windows Microsoft Edge (channel='msedge')
    3. Playwright Chromium in PLAYWRIGHT_BROWSERS_DIR (auto-download via bundled driver if missing)
    """
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = PLAYWRIGHT_BROWSERS_DIR
    try:
        os.makedirs(PLAYWRIGHT_BROWSERS_DIR, exist_ok=True)
    except Exception:
        pass
    launch_args = list(args or [])
    errors = []

    # 1. First choice: Existing Google Chrome on Mac/Windows
    try:
        browser = p.chromium.launch(
            channel="chrome",
            headless=headless,
            slow_mo=slow_mo,
            args=launch_args,
        )
        add_log("🌐 Launched browser using installed Google Chrome.")
        return browser
    except Exception as e_chrome:
        errors.append(f"chrome: {e_chrome}")
        if sys.platform == "darwin":
            user_chrome = os.path.expanduser("~/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
            if os.path.isfile(user_chrome):
                try:
                    browser = p.chromium.launch(
                        executable_path=user_chrome,
                        headless=headless,
                        slow_mo=slow_mo,
                        args=launch_args,
                    )
                    add_log("🌐 Launched browser using installed Google Chrome (~/Applications).")
                    return browser
                except Exception as e_uc:
                    errors.append(f"user_chrome: {e_uc}")

    # 2. Second choice (Windows only): Installed Microsoft Edge
    if sys.platform.startswith("win"):
        try:
            browser = p.chromium.launch(
                channel="msedge",
                headless=headless,
                slow_mo=slow_mo,
                args=launch_args,
            )
            add_log("🌐 Launched browser using installed Microsoft Edge.")
            return browser
        except Exception as e_edge:
            errors.append(f"msedge: {e_edge}")

    # 3. Third choice: Playwright Chromium in writable PLAYWRIGHT_BROWSERS_DIR
    try:
        browser = p.chromium.launch(
            headless=headless,
            slow_mo=slow_mo,
            args=launch_args,
        )
        add_log("🌐 Launched browser using Playwright Chromium.")
        return browser
    except Exception as e_pw:
        errors.append(f"chromium: {e_pw}")

    # Auto-install Chromium via Playwright's bundled driver into writable PLAYWRIGHT_BROWSERS_DIR
    add_log("⏳ First-time browser setup: downloading Chromium (~1 min)...")
    with chromium_setup_lock:
        chromium_setup_state.update({
            "ready": False,
            "installing": True,
            "percent": 15,
            "message": "⏳ First-time browser setup: downloading Chromium (~1 min)...",
            "error": "",
        })
    try:
        with _chromium_install_exec_lock:
            os.environ["PLAYWRIGHT_BROWSERS_PATH"] = PLAYWRIGHT_BROWSERS_DIR
            os.makedirs(PLAYWRIGHT_BROWSERS_DIR, exist_ok=True)
            from playwright._impl._driver import compute_driver_executable, get_driver_env
            driver_exec, driver_cli = compute_driver_executable()
            drv_env = get_driver_env()
            drv_env["PLAYWRIGHT_BROWSERS_PATH"] = PLAYWRIGHT_BROWSERS_DIR
            kw = {"env": drv_env, "check": True}
            if sys.platform.startswith("win"):
                kw["creationflags"] = 0x08000000
            subprocess.run([str(driver_exec), str(driver_cli), "install", "chromium"], **kw)
        with chromium_setup_lock:
            chromium_setup_state.update({
                "ready": True,
                "installing": False,
                "percent": 100,
                "message": "Browser engine ready!",
                "error": "",
            })
        add_log("✅ First-time Chromium setup complete! Launching browser...")
    except Exception as e_inst:
        with chromium_setup_lock:
            chromium_setup_state.update({
                "ready": False,
                "installing": False,
                "percent": 0,
                "message": "Browser setup needs retry",
                "error": str(e_inst)[:220],
            })
        raise RuntimeError(f"Browser auto-setup failed ({e_inst}). Prior launch errors: {'; '.join(errors)}")

    return p.chromium.launch(
        headless=headless,
        slow_mo=slow_mo,
        args=launch_args,
    )

def _build_ssl_context():
    """Create a verified SSL context preferring certifi CA bundle (macOS/Windows frozen builds) with system CA fallbacks."""
    ca_candidates = []
    try:
        import certifi  # type: ignore
        c_path = certifi.where()
        if c_path:
            ca_candidates.append(c_path)
    except Exception:
        pass
    for rel in (os.path.join("certifi", "cacert.pem"), "cacert.pem"):
        p = os.path.join(BUNDLE_DIR, rel)
        if p not in ca_candidates:
            ca_candidates.append(p)
    for sys_ca in (
        "/etc/ssl/cert.pem",
        "/private/etc/ssl/cert.pem",
        "/etc/ssl/certs/ca-certificates.crt",
        "/usr/local/etc/openssl/cert.pem",
        "/opt/homebrew/etc/openssl@3/cert.pem",
    ):
        if sys_ca not in ca_candidates:
            ca_candidates.append(sys_ca)
    for cafile in ca_candidates:
        try:
            if cafile and os.path.isfile(cafile) and os.path.getsize(cafile) > 0:
                return ssl.create_default_context(cafile=cafile)
        except Exception:
            continue
    try:
        return ssl.create_default_context()
    except Exception:
        return None


def _classify_update_error(exc, action="Update check"):
    """Return (error_code, human_readable_message) for remote updater exceptions."""
    if isinstance(exc, urllib.error.HTTPError):
        code = getattr(exc, "code", 0) or 0
        reason = str(getattr(exc, "reason", "") or "").strip()
        hdrs = getattr(exc, "headers", None)
        rl_rem = ""
        try:
            if hdrs is not None:
                rl_rem = str(hdrs.get("X-RateLimit-Remaining", "") or "").strip()
        except Exception:
            pass
        body_snip = ""
        try:
            body_snip = exc.read(300).decode("utf-8", errors="ignore").lower()
        except Exception:
            pass
        if code in (403, 429) and (rl_rem == "0" or "rate limit" in body_snip or code == 429):
            return "rate_limit", f"GitHub API rate limit reached (HTTP {code}) — please wait a few minutes and try again."
        if code == 404:
            return "http_404", f"Remote update file not found on GitHub (HTTP 404)."
        if 500 <= code <= 599:
            return "http_5xx", f"GitHub server temporarily unavailable (HTTP {code}) — please try again shortly."
        return f"http_{code}", f"GitHub returned HTTP {code}" + (f" ({reason})" if reason else "") + "."

    if isinstance(exc, (ssl.SSLCertVerificationError, ssl.SSLError)):
        detail = str(exc).strip()[:160]
        return "ssl_error", f"SSL certificate verification failed contacting GitHub ({detail}). Check system clock, VPN, or firewall."

    if isinstance(exc, (socket.timeout, TimeoutError)):
        return "timeout", "GitHub request timed out — check your internet connection and try again."

    if isinstance(exc, socket.gaierror):
        return "dns_error", "No internet connection or DNS error — unable to reach GitHub."

    if isinstance(exc, urllib.error.URLError):
        inner = getattr(exc, "reason", None)
        if isinstance(inner, (ssl.SSLCertVerificationError, ssl.SSLError)):
            detail = str(inner).strip()[:160]
            return "ssl_error", f"SSL certificate verification failed contacting GitHub ({detail}). Check system clock, VPN, or firewall."
        if isinstance(inner, (socket.timeout, TimeoutError)) or "timed out" in str(inner).lower():
            return "timeout", "GitHub request timed out — check your internet connection and try again."
        if isinstance(inner, socket.gaierror):
            return "dns_error", "No internet connection or DNS error — unable to reach GitHub."
        r_str = str(inner or exc).strip()
        r_low = r_str.lower()
        if "unknown url type: https" in r_low:
            return "ssl_unavailable", "HTTPS/SSL runtime is unavailable in this app bundle — please install the latest release package."
        if "certificate verify failed" in r_low or "ssl" in r_low:
            return "ssl_error", f"SSL error contacting GitHub ({r_str[:160]}). Check system clock, VPN, or firewall."
        if "nodename nor servname" in r_low or "getaddrinfo failed" in r_low or "temporary failure in name resolution" in r_low:
            return "dns_error", "No internet connection or DNS error — unable to reach GitHub."
        return "network_error", f"Cannot reach GitHub update server ({r_str[:160]}). Check your internet connection."

    if isinstance(exc, (json.JSONDecodeError, ValueError)):
        return "parse_error", "Received invalid update manifest JSON from GitHub."

    msg = str(exc).strip()[:200] or type(exc).__name__
    return "unknown_error", f"{action} failed: {msg}"


def check_for_update():
    cur_ver = "1.0.0"
    try:
        info = _load_version_info()
        cur_ver = str(info.get("version") or "1.0.0").strip()
        manifest_url = str(info.get("update_manifest_url") or DEFAULT_UPDATE_MANIFEST_URL).strip()
        if not manifest_url:
            return {
                "ok": True,
                "configured": False,
                "current_version": cur_ver,
                "latest_version": cur_ver,
                "update_available": False,
                "download_url": "",
                "notes": "",
                "message": f"Running v{cur_ver} (Latest). Add update_manifest_url in version.json to enable GitHub auto-updates.",
            }
        # Append cache-buster so GitHub raw CDN never serves a stale manifest right after release
        parts = urllib.parse.urlsplit(manifest_url)
        q_pairs = urllib.parse.parse_qsl(parts.query, keep_blank_values=True)
        q_pairs = [(k, v) for (k, v) in q_pairs if k != "_cb"]
        q_pairs.append(("_cb", str(int(time.time()))))
        fetch_url = urllib.parse.urlunsplit((parts.scheme, parts.netloc, parts.path, urllib.parse.urlencode(q_pairs), parts.fragment))

        req = urllib.request.Request(
            fetch_url,
            headers={
                "User-Agent": f"ETrust-S2-Updater/{cur_ver}",
                "Accept": "application/json, text/plain, */*",
                "Cache-Control": "no-cache",
                "Pragma": "no-cache",
            },
            method="GET",
        )
        ssl_ctx = _build_ssl_context()
        open_kw = {"timeout": 12.0}
        if ssl_ctx is not None:
            open_kw["context"] = ssl_ctx
        with urllib.request.urlopen(req, **open_kw) as resp:
            status = getattr(resp, "status", 200) or 200
            raw_body = resp.read().decode("utf-8", errors="replace").strip()
        if status >= 400:
            return {
                "ok": False,
                "configured": True,
                "current_version": cur_ver,
                "error_code": f"http_{status}",
                "error": f"GitHub returned HTTP {status} when fetching update manifest.",
            }
        if not raw_body:
            return {
                "ok": False,
                "configured": True,
                "current_version": cur_ver,
                "error_code": "empty_manifest",
                "error": "Remote update manifest was empty.",
            }
        manifest = json.loads(raw_body)
        if not isinstance(manifest, dict):
            return {
                "ok": False,
                "configured": True,
                "current_version": cur_ver,
                "error_code": "parse_error",
                "error": "Invalid update manifest format (expected JSON object).",
            }
        s2_obj = manifest.get("s2") if isinstance(manifest.get("s2"), dict) else {}
        latest = str(s2_obj.get("version") or manifest.get("s2_version") or manifest.get("version") or manifest.get("tag_name") or cur_ver).strip().lstrip("vV")
        rel_url = str(manifest.get("release_url") or "https://github.com/AriefCarlos/etrust-suite-releases/releases/latest").strip()
        if _IS_FROZEN:
            if sys.platform.startswith("win"):
                dl_url = str(s2_obj.get("win_zip_url") or manifest.get("s2_win_zip_url") or rel_url).strip()
            else:
                dl_url = str(s2_obj.get("mac_zip_url") or manifest.get("s2_mac_zip_url") or rel_url).strip()
        else:
            dl_url = str(s2_obj.get("url") or manifest.get("s2_url") or manifest.get("download_url") or "").strip()
            if not dl_url and isinstance(manifest.get("assets"), list):
                for asset in manifest["assets"]:
                    aname = str(asset.get("name") or "").lower()
                    if aname.endswith(".py") and ("enricher" in aname or "s2" in aname):
                        dl_url = str(asset.get("browser_download_url") or "").strip()
                        break
        notes = str(manifest.get("notes") or manifest.get("body") or "").strip()
        avail = _parse_semver(latest) > _parse_semver(cur_ver) and bool(dl_url)
        return {
            "ok": True,
            "configured": True,
            "is_frozen": _IS_FROZEN,
            "current_version": cur_ver,
            "latest_version": latest,
            "update_available": avail,
            "download_url": dl_url,
            "release_url": rel_url,
            "notes": notes,
            "message": f"Update v{latest} available!" if avail else f"You are up to date (v{cur_ver}).",
        }
    except Exception as e:
        err_code, err_msg = _classify_update_error(e, action="Update check")
        return {
            "ok": False,
            "configured": True,
            "current_version": cur_ver,
            "error_code": err_code,
            "error": err_msg,
        }

_active_http_server = [None]

def _apply_frozen_binary_update(dl_url, target_ver, info):
    """Self-update compiled Windows .exe or macOS .app from a release .zip while preserving user data."""
    if not dl_url.lower().endswith(".zip"):
        try:
            webbrowser.open(dl_url)
        except Exception:
            pass
        return {"ok": True, "version": target_ver or info["version"], "message": f"Opened download page for v{target_ver}."}
    try:
        req = urllib.request.Request(dl_url, headers={"User-Agent": "ETrust-S2-Updater/1.0"}, method="GET")
        ssl_ctx = _build_ssl_context()
        open_kw = {"timeout": 60.0}
        if ssl_ctx is not None:
            open_kw["context"] = ssl_ctx
        with urllib.request.urlopen(req, **open_kw) as resp:
            zip_bytes = resp.read()
    except Exception as e:
        _, err_msg = _classify_update_error(e, action="Update download")
        rel_fallback = "https://github.com/AriefCarlos/etrust-suite-releases/releases/latest"
        try:
            webbrowser.open(rel_fallback)
        except Exception:
            pass
        return {"ok": False, "error": f"{err_msg} Opened GitHub Releases page instead."}

    try:
        tmp_dir = tempfile.mkdtemp(prefix="etrust_s2_upd_")
        zip_path = os.path.join(tmp_dir, "update.zip")
        with open(zip_path, "wb") as f:
            f.write(zip_bytes)

        if sys.platform.startswith("win"):
            with zipfile.ZipFile(zip_path, "r") as zf:
                exe_member = next((n for n in zf.namelist() if n.lower().endswith("etrust_s2_enricher.exe")), None)
                if not exe_member:
                    return {"ok": False, "error": "Downloaded zip did not contain ETrust_S2_Enricher.exe."}
                new_exe = os.path.join(tmp_dir, "ETrust_S2_Enricher.exe")
                with zf.open(exe_member) as src, open(new_exe, "wb") as dst:
                    shutil.copyfileobj(src, dst)
            cur_exe = os.path.abspath(sys.executable)
            bat_path = os.path.join(tmp_dir, "apply_s2_update.bat")
            with open(bat_path, "w", encoding="utf-8") as bf:
                bf.write(
                    "@echo off\r\n"
                    "timeout /t 2 /nobreak >nul\r\n"
                    f'move /Y "{new_exe}" "{cur_exe}" >nul\r\n'
                    f'start "" "{cur_exe}"\r\n'
                    'del "%~f0"\r\n'
                )
            if target_ver:
                info["version"] = target_ver
                with open(VERSION_FILE, "w", encoding="utf-8") as vf:
                    json.dump(info, vf, indent=2)
            def _win_restart():
                time.sleep(0.8)
                try:
                    if _active_http_server[0] is not None:
                        _active_http_server[0].server_close()
                except Exception:
                    pass
                subprocess.Popen(["cmd", "/c", bat_path], creationflags=0x08000000)
                os._exit(0)
            threading.Thread(target=_win_restart, daemon=True).start()
            return {"ok": True, "version": target_ver or info["version"], "message": f"Updating ETrust_S2_Enricher.exe to v{target_ver}..."}

        ext_dir = os.path.join(tmp_dir, "extracted")
        os.makedirs(ext_dir, exist_ok=True)
        subprocess.run(["ditto", "-x", "-k", zip_path, ext_dir], check=True)
        new_app = ""
        for root_d, dirs, _ in os.walk(ext_dir):
            for d in dirs:
                if d == "ETrust_S2_Enricher.app":
                    new_app = os.path.join(root_d, d)
                    break
            if new_app:
                break
        if not new_app:
            return {"ok": False, "error": "Downloaded Mac zip did not contain ETrust_S2_Enricher.app."}
        cur_app = os.path.abspath(sys.executable)
        while cur_app != "/" and not cur_app.endswith(".app"):
            cur_app = os.path.dirname(cur_app)
        if not cur_app.endswith(".app"):
            return {"ok": False, "error": "Could not locate active .app bundle path."}
        # If launched from read-only macOS AppTranslocation, install updated .app cleanly into Desktop
        target_app = cur_app
        if "/AppTranslocation/" in cur_app or not os.access(os.path.dirname(cur_app), os.W_OK):
            target_app = os.path.expanduser("~/Desktop/ETrust_S2_Enricher.app")
        sh_path = os.path.join(tmp_dir, "apply_s2_update.sh")
        with open(sh_path, "w", encoding="utf-8") as sf:
            sf.write(
                "#!/bin/bash\n"
                "sleep 1.5\n"
                f'rm -rf "{target_app}"\n'
                f'mv "{new_app}" "{target_app}"\n'
                f'xattr -cr "{target_app}" 2>/dev/null || true\n'
                f'open "{target_app}"\n'
                f'rm -rf "{tmp_dir}"\n'
            )
        os.chmod(sh_path, 0o755)
        if target_ver:
            info["version"] = target_ver
            with open(VERSION_FILE, "w", encoding="utf-8") as vf:
                json.dump(info, vf, indent=2)
        def _mac_restart():
            time.sleep(0.8)
            try:
                if _active_http_server[0] is not None:
                    _active_http_server[0].server_close()
            except Exception:
                pass
            subprocess.Popen(["/bin/bash", sh_path], start_new_session=True)
            os._exit(0)
        threading.Thread(target=_mac_restart, daemon=True).start()
        return {"ok": True, "version": target_ver or info["version"], "message": f"Updating ETrust_S2_Enricher.app to v{target_ver}..."}
    except Exception as e:
        return {"ok": False, "error": f"Failed to install downloaded update package: {e}"}

def apply_engine_update(download_url="", new_version=""):
    with state_lock:
        if state["is_running"]:
            return {"ok": False, "error": "Cannot apply update while an enrichment is running. Stop or wait for completion first."}
    info = _load_version_info()
    dl_url = (download_url or "").strip()
    target_ver = (new_version or "").strip().lstrip("vV")
    if not dl_url:
        chk = check_for_update()
        if not chk.get("ok"):
            return {"ok": False, "error": chk.get("error") or "Update check failed."}
        if not chk.get("update_available") or not chk.get("download_url"):
            return {"ok": False, "error": chk.get("message") or "No update available."}
        dl_url = chk["download_url"]
        target_ver = target_ver or chk.get("latest_version") or info["version"]
    if not (dl_url.startswith("https://") or dl_url.startswith("http://")):
        return {"ok": False, "error": "Invalid update download URL."}
    if _IS_FROZEN:
        return _apply_frozen_binary_update(dl_url, target_ver, info)
    try:
        req = urllib.request.Request(dl_url, headers={"User-Agent": "ETrust-S2-Updater/1.0"}, method="GET")
        ssl_ctx = _build_ssl_context()
        open_kw = {"timeout": 15.0}
        if ssl_ctx is not None:
            open_kw["context"] = ssl_ctx
        with urllib.request.urlopen(req, **open_kw) as resp:
            raw_bytes = resp.read()
        new_src = raw_bytes.decode("utf-8")
        if len(new_src) < 1000 or 'APP_CODE = "S2"' not in new_src:
            return {"ok": False, "error": "Downloaded file failed S2 integrity verification."}
        target_script = os.path.abspath(__file__)
        compile(new_src, target_script, "exec")
        os.makedirs(BACKUPS_DIR, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        bak_path = os.path.join(BACKUPS_DIR, f"enricher_pre_update_{ts}.py.bak")
        if os.path.exists(target_script):
            with open(target_script, "rb") as f_in, open(bak_path, "wb") as f_out:
                f_out.write(f_in.read())
        tmp_path = target_script + ".update_tmp"
        with open(tmp_path, "w", encoding="utf-8") as f_tmp:
            f_tmp.write(new_src)
        os.replace(tmp_path, target_script)
        if target_ver:
            info["version"] = target_ver
            with open(VERSION_FILE, "w", encoding="utf-8") as vf:
                json.dump(info, vf, indent=2)
        add_log(f"🔄 Updated S2 engine to v{info['version']}. Restarting safely (license, telemetry & Excel preserved)...")
        def _restart_later():
            time.sleep(0.9)
            try:
                if _active_http_server[0] is not None:
                    _active_http_server[0].server_close()
            except Exception:
                pass
            os.execv(sys.executable, [sys.executable, target_script])
        threading.Thread(target=_restart_later, daemon=True).start()
        return {"ok": True, "version": info["version"], "message": f"Updated to v{info['version']} — restarting S2..."}
    except SyntaxError as se:
        return {"ok": False, "error": f"Update rejected (syntax check failed): {se}"}
    except Exception as e:
        _, err_msg = _classify_update_error(e, action="Update install")
        return {"ok": False, "error": err_msg}

class _IPv4HTTPSConnection(http.client.HTTPSConnection):
    """Prefer IPv4 (AF_INET) before IPv6 so broken Wi-Fi IPv6 routes never add 10.7s stalls."""
    def connect(self):
        addr_list = []
        try:
            addr_list = socket.getaddrinfo(self.host, self.port, socket.AF_INET, socket.SOCK_STREAM)
        except socket.gaierror:
            addr_list = []
        if not addr_list:
            addr_list = socket.getaddrinfo(self.host, self.port, socket.AF_UNSPEC, socket.SOCK_STREAM)
        last_err = None
        sock = None
        for af, socktype, proto, _canon, sa in addr_list:
            s = None
            try:
                s = socket.socket(af, socktype, proto)
                if self.timeout is not socket._GLOBAL_DEFAULT_TIMEOUT:
                    s.settimeout(self.timeout)
                if self.source_address:
                    s.bind(self.source_address)
                s.connect(sa)
                sock = s
                break
            except OSError as exc:
                last_err = exc
                if s is not None:
                    try:
                        s.close()
                    except Exception:
                        pass
        if sock is None:
            raise last_err or OSError(f"Could not connect to {self.host}:{self.port}")
        self.sock = sock
        server_hostname = self._tunnel_host if self._tunnel_host else self.host
        if self._tunnel_host:
            self._tunnel()
        self.sock = self._context.wrap_socket(self.sock, server_hostname=server_hostname)

class _IPv4HTTPSHandler(urllib.request.HTTPSHandler):
    def https_open(self, req):
        return self.do_open(
            _IPv4HTTPSConnection,
            req,
            context=self._context,
            check_hostname=self._check_hostname,
        )

_telemetry_err_ts = {}
_client_dup_notified = {}
_ssl_ctx_default = _build_ssl_context()
_http_opener = urllib.request.build_opener(
    urllib.request.HTTPRedirectHandler(),
    _IPv4HTTPSHandler(context=_ssl_ctx_default),
)

def _log_telemetry_error(label, err):
    now = time.time()
    prev = _telemetry_err_ts.get(label, 0.0)
    if (now - prev) >= 20.0:
        _telemetry_err_ts[label] = now
        try:
            add_log(f"⚠️ [Telemetry:{label}] {str(err)[:180]}")
        except Exception:
            print(f"[Telemetry:{label}] {err}", flush=True)

def _save_cached_teammate_name(dev_id, name):
    nm = str(name or "").strip()
    if not nm or nm.lower() in ("unregistered", "unregistered laptop", "unknown", "agent"):
        return
    prof_path = os.path.join(BASE_DIR, "teammate_profile.json")
    try:
        data = {}
        if os.path.isfile(prof_path):
            with open(prof_path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                data = raw
        if data.get(dev_id.upper()) != nm:
            data[dev_id.upper()] = nm
            with open(prof_path, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2, ensure_ascii=False)
    except Exception:
        pass

def _resolve_teammate_name(dev_id):
    did = str(dev_id or "").strip().upper()
    if not did:
        return ""
    reg_path = os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/device_names.json")
    if os.path.exists(reg_path):
        try:
            with open(reg_path, "r", encoding="utf-8") as f:
                reg = json.load(f)
            if isinstance(reg, dict) and reg.get(did):
                return str(reg[did]).strip()
        except Exception:
            pass
    prof_path = os.path.join(BASE_DIR, "teammate_profile.json")
    if os.path.exists(prof_path):
        try:
            with open(prof_path, "r", encoding="utf-8") as f:
                prof = json.load(f)
            if isinstance(prof, dict) and prof.get(did):
                return str(prof[did]).strip()
        except Exception:
            pass
    try:
        cfg = _load_telemetry_config()
        dn = cfg.get("device_names")
        if isinstance(dn, dict) and dn.get(did):
            return str(dn[did]).strip()
        if cfg.get("teammate_name"):
            return str(cfg["teammate_name"]).strip()
    except Exception:
        pass
    return ""

def _post_json_safe(url, payload, timeout=15.0, log_errors=False, label="", retries=0):
    last_err = None
    for attempt in range(max(1, int(retries) + 1)):
        try:
            data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            req = urllib.request.Request(
                url,
                data=data,
                headers={
                    "Content-Type": "application/json",
                    "Accept": "application/json, text/plain, */*",
                    "User-Agent": "ETrust-S2-Telemetry/1.3.2",
                },
                method="POST",
            )
            with _http_opener.open(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8", errors="ignore")
                try:
                    return json.loads(raw) if raw else {}
                except Exception:
                    return {"ok": True, "raw": raw[:300]}
        except urllib.error.HTTPError as he:
            if he.code in (301, 302, 303, 307, 308):
                loc = he.headers.get("Location")
                if loc:
                    try:
                        req2 = urllib.request.Request(loc, headers={"User-Agent": "ETrust-S2-Telemetry/1.3.2"}, method="GET")
                        with _http_opener.open(req2, timeout=timeout) as r2:
                            raw2 = r2.read().decode("utf-8", errors="ignore")
                            return json.loads(raw2) if raw2 else {"ok": True}
                    except Exception as re_err:
                        last_err = re_err
                else:
                    return {"ok": True}
            else:
                last_err = he
        except Exception as e:
            last_err = e
        if attempt < retries:
            time.sleep(0.8)
    if log_errors and last_err is not None:
        _log_telemetry_error(label or "POST", last_err)
    return None

def _get_json_safe(url, timeout=10.0, log_errors=False, label=""):
    try:
        req = urllib.request.Request(
            url,
            headers={
                "Accept": "application/json, text/plain, */*",
                "User-Agent": "ETrust-S2-Telemetry/1.3.2",
            },
            method="GET",
        )
        with _http_opener.open(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="ignore")
            return json.loads(raw) if raw else {}
    except Exception as e:
        if log_errors:
            _log_telemetry_error(label or "GET", e)
        return None

def generate_session_code():
    return f"SES-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:4].upper()}"

def _apply_remote_command(cmd):
    if not cmd:
        return
    c = str(cmd).strip().upper()
    if c == "STOP":
        with state_lock:
            already = state["stop_requested"]
            state["stop_requested"] = True
            state["is_paused"] = False
        if not already:
            add_log("🛑 Remote STOP command received from S3 Command Center.")
    elif c == "PAUSE":
        with state_lock:
            already = state["is_paused"]
            state["is_paused"] = True
        if not already:
            add_log("⏸️ Remote PAUSE command received from S3 Command Center.")
    elif c == "RESUME":
        with state_lock:
            was = state["is_paused"]
            state["is_paused"] = False
        if was:
            add_log("▶️ Remote RESUME command received from S3 Command Center.")

def _poll_command_url_from_cfg(cfg):
    local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
    if "/api/telemetry" in local_url:
        base = local_url.split("/api/telemetry")[0]
    else:
        base = "http://127.0.0.1:8777"
    return f"{base}/api/fleet/poll_command?device_id={urllib.parse.quote(DEVICE_ID)}&app={urllib.parse.quote(APP_CODE)}"

def _cloud_poll_command_url_from_cfg(cfg):
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not cloud_url.startswith(("http://", "https://")):
        return ""
    sep = "&" if "?" in cloud_url else "?"
    return f"{cloud_url}{sep}action=poll_command&device_id={urllib.parse.quote(DEVICE_ID)}&app={urllib.parse.quote(APP_CODE)}"

def poll_remote_command(force=False):
    now = time.time()
    if not force and (now - _last_cmd_poll[0]) < 1.5:
        return
    _last_cmd_poll[0] = now
    cfg = _load_telemetry_config()
    if not cfg.get("enabled", True):
        return
    def _poll_worker():
        try:
            res = _get_json_safe(_poll_command_url_from_cfg(cfg), timeout=1.8)
            if isinstance(res, dict) and res.get("command"):
                _apply_remote_command(res.get("command"))
                return
            cloud_poll = _cloud_poll_command_url_from_cfg(cfg)
            if cloud_poll:
                res2 = _get_json_safe(cloud_poll, timeout=8.0, log_errors=False, label="CloudPoll")
                if isinstance(res2, dict) and res2.get("command"):
                    _apply_remote_command(res2.get("command"))
        except Exception:
            pass
    if force:
        _poll_worker()
    else:
        threading.Thread(target=_poll_worker, daemon=True).start()

def _send_direct_telegram_html(html_text, cfg=None):
    try:
        c = cfg if isinstance(cfg, dict) else _load_telemetry_config()
        tg_enabled = bool(c.get("enabled", True) and c.get("telegram_enabled", True))
        token = (c.get("bot_token") or "").strip()
        chat_id = str(c.get("chat_id") or "").strip()
        if not (tg_enabled and token and chat_id):
            return False
        tg_url = f"https://api.telegram.org/bot{token}/sendMessage"
        resp = _post_json_safe(
            tg_url,
            {
                "chat_id": chat_id,
                "text": html_text,
                "parse_mode": "HTML",
                "disable_web_page_preview": True,
            },
            timeout=10.0,
            log_errors=True,
            label="Telegram",
            retries=1,
        )
        return bool(isinstance(resp, dict) and resp.get("ok"))
    except Exception as e:
        _log_telemetry_error("Telegram", e)
        return False

def _notify_client_duplicate_alert(dup_alert, cfg=None):
    if not isinstance(dup_alert, dict):
        return
    cnt = int(dup_alert.get("duplicate_count") or 0)
    if cnt <= 0:
        return
    sess = str(dup_alert.get("session_code") or "")
    key = f"{sess}:{cnt}"
    if key in _client_dup_notified:
        return
    _client_dup_notified[key] = time.time()
    my_name = _resolve_teammate_name(DEVICE_ID) or str(dup_alert.get("teammate_name") or "Unregistered")
    dup_items = dup_alert.get("duplicated_ids") or []
    samples = []
    orig_names = []
    for d in dup_items[:10]:
        if isinstance(d, dict):
            val = d.get("customer_id") or d.get("id_value") or d.get("order_no")
            if val:
                samples.append(str(val))
            onm = str(d.get("original_teammate") or "").strip()
            odid = str(d.get("original_device_id") or "").strip()
            if onm or odid:
                lbl = f"{onm} ({odid})" if (onm and odid) else (onm or odid)
                if lbl not in orig_names:
                    orig_names.append(lbl)
    sample_str = ", ".join(f"<code>{_html.escape(s)}</code>" for s in samples)
    extra = f" (+{cnt - len(samples)} more)" if cnt > len(samples) else ""
    orig_str = ", ".join(_html.escape(x) for x in orig_names) or "Earlier Batch"
    lines = [
        "🚨 <b>DUPLICATE CUSTOMER ID WARNING</b>",
        f"👤 <b>Teammate:</b> {_html.escape(my_name)} (<code>{_html.escape(DEVICE_ID)}</code> · <b>{APP_CODE}</b>)",
        f"📊 <b>Duplicates Found:</b> <b>{cnt}</b> record(s)",
        f"🧑‍🤝‍🧑 <b>Originally Enriched By:</b> {orig_str}",
    ]
    if sample_str:
        lines.append(f"🔎 <b>Sample Duplicate IDs:</b> {sample_str}{extra}")
    if sess:
        lines.append(f"🏷️ <b>Session:</b> <code>{_html.escape(sess)}</code>")
    lines.append(f"🕒 <i>{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</i>")
    _send_direct_telegram_html("\n".join(lines), cfg=cfg)

def _format_telegram_html(payload):
    ev = str(payload.get("event") or "").lower()
    badge_map = {
        "app_opened": "🟢 <b>App Opened</b>",
        "license_activated": "🔑 <b>License Activated</b>",
        "started": "🚀 <b>Enrichment Started</b>",
        "paused": "⏸️ <b>Paused</b>",
        "resumed": "▶️ <b>Resumed</b>",
        "stopped": "🛑 <b>Stopped</b>",
        "completed": "✅ <b>Batch Completed &amp; Excel Saved</b>",
        "stalled": "⏱️ <b>Stalled (&gt;2 min) — Auto-Stopped</b>",
        "skip_limit": "🔔 <b>Auto-Stopped (10 Consecutive Skips)</b>",
        "error": "🚨 <b>Error / Bug Alert</b>",
    }
    header = badge_map.get(ev, f"ℹ️ <b>{_html.escape(ev.title())}</b>")
    name = payload.get("teammate_name") or "Unregistered"
    _ltag = ""
    lines = [
        f"{_ltag}{header} — <b>E-Trust {_html.escape(payload.get('app', 'S2'))}</b>",
        f"👤 <b>Teammate:</b> {_html.escape(name)} (<code>{_html.escape(payload.get('device_id', ''))}</code>)",
    ]
    if payload.get("app_version"):
        lines.append(f"📦 <b>Version:</b> <code>v{_html.escape(str(payload.get('app_version')))}</code>")
    if payload.get("session_code"):
        lines.append(f"🏷️ <b>Session:</b> <code>{_html.escape(payload.get('session_code', ''))}</code>")
    if payload.get("target"):
        lbl_t = "📄 <b>Batch / File:</b>" if ev not in ("app_opened", "license_activated") else "ℹ️ <b>Status:</b>"
        lines.append(f"{lbl_t} <code>{_html.escape(str(payload.get('target')))}</code>")
    if ev not in ("app_opened", "license_activated"):
        lines.append(f"📊 <b>Progress:</b> {payload.get('current', 0)} / {payload.get('total', 0)} rows · <b>{payload.get('saved', 0)}</b> enriched")
    out_fn = (payload.get("output_filename") or "").strip()
    if out_fn and out_fn != payload.get("target"):
        lines.append(f"💾 <b>Excel Saved:</b> <code>{_html.escape(out_fn)}</code>")
    cur_item = payload.get("current_item")
    if cur_item and ev not in ("app_opened", "license_activated"):
        lines.append(f"🔎 <b>Last NRIC:</b> <code>{_html.escape(str(cur_item))}</code>")
    err = (payload.get("error") or "").strip()
    if err:
        snippet = err[-750:] if len(err) > 750 else err
        lbl = "📌 <b>Alert Details:</b>" if ev in ("stalled", "skip_limit") else "🧨 <b>Error Trace:</b>"
        lines.append(f"{lbl}\n<pre>{_html.escape(snippet)}</pre>")
    lines.append(f"🕒 <i>{_html.escape(payload.get('timestamp', ''))}</i>")
    return "\n".join(lines)

_MYT_TZ = timezone(timedelta(hours=8))

def _compute_s2_rolling_eta(samples, remaining, min_samples=4):
    """Compute rolling ETA from the last 15-20 actively processed S2 rows."""
    rem = max(0, int(remaining or 0))
    if rem <= 0:
        return {"eta_seconds": 0, "eta_finish_time": "", "eta_label": "", "eta": "Completed!"}
    if len(samples) < min_samples:
        return {"eta_seconds": None, "eta_finish_time": "", "eta_label": "calculating...", "eta": "calculating..."}
    avg_sec = max(0.15, sum(samples) / float(len(samples)))
    eta_sec = max(1, int(round(avg_sec * rem)))
    fin_hhmm = (datetime.now(_MYT_TZ) + timedelta(seconds=eta_sec)).strftime("%H:%M")
    total_min = max(1, int(round(eta_sec / 60.0)))
    if total_min >= 60:
        hrs, mins = divmod(total_min, 60)
        dur_txt = f"~{hrs}h {mins:02d}m" if mins > 0 else f"~{hrs}h 00m"
    else:
        dur_txt = f"~{total_min}m"
    eta_lbl = f"{dur_txt} (finish ~{fin_hhmm})"
    eta_ui = f"{eta_sec // 60}m {eta_sec % 60:02d}s remaining" if eta_sec >= 60 else f"{eta_sec}s remaining"
    return {
        "eta_seconds": eta_sec,
        "eta_finish_time": fin_hhmm,
        "eta_label": eta_lbl,
        "eta": eta_ui,
    }


def emit_telemetry(event, status, target_label, current=0, total=0, saved=0, current_item="", error_trace="", send_telegram=True, session_code="", recent_ids=None, output_filename="", is_partial=False):
    batch_copy = list(recent_ids) if recent_ids else []
    def _worker():
        try:
            cfg = _load_telemetry_config()
            if not cfg.get("enabled", True):
                return
            ver_info = _load_version_info()
            resolved_nm = _resolve_teammate_name(DEVICE_ID)
            with state_lock:
                _p_snap = dict(state.get("progress") or {})
            _is_active_ev = str(event or "").lower() in ("started", "heartbeat", "resumed", "paused") or str(status or "").lower() in ("running", "paused")
            payload = {
                "action": "telemetry",
                "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
                "session_code": str(session_code or ""),
                "device_id": DEVICE_ID,
                "teammate_name": resolved_nm,
                "app": APP_CODE,
                "app_version": ver_info.get("version", ""),
                "event": event,
                "status": status,
                "target": str(target_label or ""),
                "output_filename": str(output_filename or target_label or ""),
                "is_partial": bool(is_partial or "_partial" in str(output_filename or target_label or "").lower()),
                "current": int(current or 0),
                "processed_count": int(current or 0),
                "total": int(total or 0),
                "total_target": int(total or 0),
                "saved": int(saved or 0),
                "saved_count": int(saved or 0),
                "current_id": str(current_item or ""),
                "current_item": str(current_item or ""),
                "eta_seconds": _p_snap.get("eta_seconds") if _is_active_ev else None,
                "eta_finish_time": str(_p_snap.get("eta_finish_time") or "") if _is_active_ev else "",
                "eta_label": str(_p_snap.get("eta_label") or "") if _is_active_ev else "",
                "recent_ids": batch_copy,
                "error": str(error_trace or ""),
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "timestamp_utc": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
            }
            tg_sent = False
            _want_tg = bool(send_telegram and cfg.get("telegram_enabled", True))
            if _want_tg:
                tg_sent = _send_direct_telegram_html(_format_telegram_html(payload), cfg=cfg)
            payload["direct_tg_sent"] = bool(tg_sent)

            local_s3_ok = False
            local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
            if local_url:
                resp = _post_json_safe(local_url, payload, timeout=3.0, log_errors=False)
                if isinstance(resp, dict) and resp.get("ok"):
                    local_s3_ok = True
                    ent_nm = (resp.get("entry") or {}).get("teammate_name")
                    if ent_nm:
                        _save_cached_teammate_name(DEVICE_ID, ent_nm)
                    if resp.get("command"):
                        _apply_remote_command(resp.get("command"))
            cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
            if cloud_url.startswith(("http://", "https://")):
                resp2 = _post_json_safe(
                    cloud_url,
                    payload,
                    timeout=15.0,
                    log_errors=True,
                    label="CloudRelay",
                    retries=1,
                )
                if isinstance(resp2, dict):
                    ent_nm2 = (resp2.get("entry") or {}).get("teammate_name")
                    if ent_nm2:
                        _save_cached_teammate_name(DEVICE_ID, ent_nm2)
                    if resp2.get("command"):
                        _apply_remote_command(resp2.get("command"))
                    if resp2.get("duplicate_alert") and not local_s3_ok:
                        _notify_client_duplicate_alert(resp2.get("duplicate_alert"), cfg=cfg)
        except Exception as e:
            _log_telemetry_error("Emit", e)
    threading.Thread(target=_worker, daemon=True).start()

def emit_live_progress(target_label, current, total, saved, current_item, session_code, new_id_entry=None, force=False):
    batch = None
    now = time.time()
    with _telemetry_lock:
        if new_id_entry:
            _pending_recent_ids.append(new_id_entry)
        should_send = force or (current <= 1) or (total > 0 and current >= total) or ((now - _last_live_emit[0]) >= 1.2)
        if should_send:
            _last_live_emit[0] = now
            batch = list(_pending_recent_ids)
            _pending_recent_ids.clear()
    if batch is not None:
        emit_telemetry(
            "heartbeat", "Running", target_label,
            current=current, total=total, saved=saved,
            current_item=current_item, send_telegram=False,
            session_code=session_code, recent_ids=batch,
        )

def flush_pending_recent_ids():
    with _telemetry_lock:
        batch = list(_pending_recent_ids)
        _pending_recent_ids.clear()
    return batch

def wait_if_remotely_paused(target_label, current, total, saved, current_item, session_code):
    poll_remote_command(force=False)
    announced_pause = False
    while True:
        with state_lock:
            if state["stop_requested"]:
                return False
            paused = state["is_paused"]
        if not paused:
            if announced_pause:
                emit_telemetry(
                    "resumed", "Running", target_label,
                    current=current, total=total, saved=saved,
                    current_item=current_item, send_telegram=True,
                    session_code=session_code,
                )
            return True
        if not announced_pause:
            announced_pause = True
            emit_telemetry(
                "paused", "Paused", target_label,
                current=current, total=total, saved=saved,
                current_item=current_item, send_telegram=True,
                session_code=session_code, recent_ids=flush_pending_recent_ids(),
            )
        time.sleep(1.0)
        poll_remote_command(force=True)

def get_next_session_number():
    try:
        count = 1
        if os.path.exists(COUNTER_FILE):
            with open(COUNTER_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                count = int(data.get("counter", 0)) + 1
        with open(COUNTER_FILE, "w", encoding="utf-8") as f:
            json.dump({"counter": count}, f)
        return f"{count:02d}"
    except Exception:
        return "01"

def _is_s1_batch_filename(fn):
    if not fn or not fn.endswith(".xlsx") or fn.startswith("~$") or fn.startswith("S1_running_"):
        return False
    return fn.startswith("Batch") or fn.startswith("S1_")

def list_s1_exports(limit=60):
    seen = {}
    for folder, label in ((EXTRACTED_EXCEL_DIR, "ETrust_Extracted_Excel"), (S1_EXCEL_DIR, "S1 Excel_Files"), (DESKTOP_DIR, "Desktop")):
        if not os.path.isdir(folder):
            continue
        try:
            for fn in os.listdir(folder):
                if not _is_s1_batch_filename(fn):
                    continue
                full_path = os.path.join(folder, fn)
                if not os.path.isfile(full_path):
                    continue
                mtime = os.path.getmtime(full_path)
                if fn not in seen or mtime > seen[fn]["mtime"]:
                    seen[fn] = {
                        "filename": fn,
                        "path": full_path,
                        "source": label,
                        "mtime": mtime,
                        "modified": datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M"),
                    }
        except Exception:
            pass
    items = sorted(seen.values(), key=lambda x: x["mtime"], reverse=True)
    return items[:limit]

def _is_allowed_s1_path(filepath):
    if not filepath:
        return False
    real_target = os.path.realpath(filepath)
    fn = os.path.basename(real_target)
    if not _is_s1_batch_filename(fn):
        return False
    if not os.path.isfile(real_target):
        return False
    for allowed_dir in (EXTRACTED_EXCEL_DIR, S1_EXCEL_DIR, DESKTOP_DIR):
        if os.path.isdir(allowed_dir):
            if os.path.dirname(real_target) == os.path.realpath(allowed_dir):
                return True
    return False

def _clean_cell_str(v):
    s = "" if v is None else str(v).strip()
    if s.lower() == "nan":
        return ""
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s

def _make_record_key(cid, nric=""):
    c = _clean_cell_str(cid)
    if c:
        return c
    ic = _normalize_malaysian_ic(nric)
    return f"NRIC:{ic}" if ic else ""

_NON_ENRICHED_MARKERS = {
    "NEW_CUSTOMER",
    "SKIPPED",
    "SKIP",
    "NOT_FOUND",
    "NOT FOUND",
    "N/A",
    "NA",
    "NONE",
    "NULL",
    "-",
}

def _is_real_enriched_phone(val):
    """Return True ONLY when val holds an actual enriched phone number (never blank/NEW_CUSTOMER/SKIPPED)."""
    s = _clean_cell_str(val)
    if not s:
        return False
    if s.startswith("'"):
        s = s[1:].strip()
    if not s or s.upper() in _NON_ENRICHED_MARKERS:
        return False
    if re.search(r"[A-Za-z]", s):
        return False
    digits = re.sub(r"\D+", "", s)
    return len(digits) >= 7

def _has_enriched_phone(t1, t2):
    """Strict classification: only rows with real enriched phone numbers are Enriched; skipped/blank stay Not Enriched."""
    return _is_real_enriched_phone(t1) or _is_real_enriched_phone(t2)

def _seed_enrichment_ledger_from_existing_s2():
    """On first run only, seed enrichment_state.json strictly read-only from existing S2 Excel files."""
    records = {}
    try:
        files = list(reversed(_list_s2_output_files()))
        for _mt, fn, fp in files:
            try:
                df_old = pd.read_excel(fp, dtype=str).fillna("")
                df_old = ensure_seven_columns(df_old, source_filename=fn)
                for row in df_old.itertuples(index=False):
                    t1 = _clean_cell_str(row[5])
                    t2 = _clean_cell_str(row[6])
                    if not _has_enriched_phone(t1, t2):
                        continue
                    cid = _clean_cell_str(row[0])
                    nric = _normalize_malaysian_ic(row[3])
                    rk = _make_record_key(cid, nric)
                    if not rk:
                        continue
                    t1_n = _normalize_malaysian_phone(t1) if _is_real_enriched_phone(t1) else ""
                    t2_n = _normalize_malaysian_phone(t2) if _is_real_enriched_phone(t2) else ""
                    if not _has_enriched_phone(t1_n, t2_n):
                        continue
                    records[rk] = {
                        "status": "ENRICHED",
                        "customer_id": cid,
                        "order_no": _clean_cell_str(row[1]),
                        "customer_name": _clean_cell_str(row[2]),
                        "nric": nric,
                        "product": _clean_cell_str(row[4]),
                        "tel1": t1_n,
                        "tel2": t2_n,
                        "date": _clean_cell_str(row[7]) if len(row) > 7 else "",
                        "batch": _clean_cell_str(row[8]) if len(row) > 8 else "",
                        "source_file": fn,
                        "enriched_at": datetime.fromtimestamp(os.path.getmtime(fp)).strftime("%Y-%m-%d %H:%M:%S"),
                    }
            except Exception:
                pass
    except Exception:
        pass
    return {"records": records}

def _refresh_enriched_keys_cache(ledger):
    recs = ledger.get("records") if isinstance(ledger, dict) else None
    if isinstance(recs, dict):
        _enriched_keys_cache[0] = {
            k for k, v in recs.items()
            if isinstance(v, dict)
            and v.get("status") == "ENRICHED"
            and _has_enriched_phone(v.get("tel1", ""), v.get("tel2", ""))
        }
    else:
        _enriched_keys_cache[0] = set()

def load_enrichment_ledger():
    with ledger_lock:
        if os.path.exists(ENRICHMENT_LEDGER_FILE):
            try:
                cur_mtime = os.path.getmtime(ENRICHMENT_LEDGER_FILE)
                if _enrichment_ledger_cache[0] is not None and _enrichment_ledger_mtime[0] == cur_mtime:
                    return _enrichment_ledger_cache[0]
                with open(ENRICHMENT_LEDGER_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict) and isinstance(data.get("records"), dict):
                    _enrichment_ledger_cache[0] = data
                    _enrichment_ledger_mtime[0] = cur_mtime
                    _refresh_enriched_keys_cache(data)
                    return data
            except Exception:
                pass
        seeded = _seed_enrichment_ledger_from_existing_s2()
        try:
            save_enrichment_ledger(seeded)
        except Exception:
            _enrichment_ledger_cache[0] = seeded
            _refresh_enriched_keys_cache(seeded)
        return seeded

def save_enrichment_ledger(ledger):
    with ledger_lock:
        tmp = ENRICHMENT_LEDGER_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(ledger, f, separators=(",", ":"), ensure_ascii=False)
        os.replace(tmp, ENRICHMENT_LEDGER_FILE)
        _enrichment_ledger_cache[0] = ledger
        try:
            _enrichment_ledger_mtime[0] = os.path.getmtime(ENRICHMENT_LEDGER_FILE)
        except Exception:
            _enrichment_ledger_mtime[0] = time.time()
        _refresh_enriched_keys_cache(ledger)

def _get_enriched_keys_fast():
    with ledger_lock:
        load_enrichment_ledger()
        return set(_enriched_keys_cache[0])

def mark_row_enriched(cid, order_no, cust_name, nric, product, tel1, tel2, source_file="", row_date="", row_batch=""):
    rk = _make_record_key(cid, nric)
    if not rk:
        return False
    t1_norm = _normalize_malaysian_phone(tel1) if _is_real_enriched_phone(tel1) else ""
    t2_norm = _normalize_malaysian_phone(tel2) if _is_real_enriched_phone(tel2) else ""
    if not _has_enriched_phone(t1_norm, t2_norm):
        return False
    inf_d, inf_b = _infer_date_batch_from_filename(source_file)
    with ledger_lock:
        ledger = load_enrichment_ledger()
        ledger.setdefault("records", {})[rk] = {
            "status": "ENRICHED",
            "customer_id": _clean_cell_str(cid),
            "order_no": _clean_cell_str(order_no),
            "customer_name": _clean_cell_str(cust_name),
            "nric": _normalize_malaysian_ic(nric),
            "product": _clean_cell_str(product),
            "tel1": t1_norm,
            "tel2": t2_norm,
            "date": _clean_cell_str(row_date) or inf_d or datetime.now().strftime("%Y-%m-%d"),
            "batch": _clean_cell_str(row_batch) or inf_b,
            "source_file": str(source_file or ""),
            "enriched_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        _enriched_keys_cache[0].add(rk)
        save_enrichment_ledger(ledger)
    return True

def _resolve_first_name(fallback="Agent"):
    try:
        full = str(_resolve_teammate_name(DEVICE_ID) or "").strip()
        if full and full.lower() not in ("unregistered", "unknown"):
            tok = re.sub(r"[^A-Za-z0-9]", "", full.split()[0])
            if tok:
                return tok
    except Exception:
        pass
    fb = re.sub(r"[^A-Za-z0-9]", "", str(fallback or "").strip())
    return fb or "Agent"

def format_batch_numbers_token(batch_nums):
    """Format sorted unique batch numbers: consecutive -> Batch1-3, non-consecutive -> Batch1+3+5."""
    nums = sorted({int(n) for n in batch_nums if isinstance(n, (int, float)) or str(n).isdigit()} - {0})
    if not nums:
        return ""
    if len(nums) == 1:
        return f"Batch{nums[0]}"
    if nums == list(range(nums[0], nums[-1] + 1)):
        return f"Batch{nums[0]}-{nums[-1]}"
    if len(nums) <= 6:
        return "Batch" + "+".join(str(n) for n in nums)
    # Compact consecutive runs for larger non-consecutive selections (e.g. Batch1-3+5+8-10)
    runs = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            runs.append(f"{start}-{prev}" if start != prev else str(start))
            start = prev = n
    runs.append(f"{start}-{prev}" if start != prev else str(start))
    tok = "Batch" + "+".join(runs)
    if len(tok) > 28:
        return f"Batch{nums[0]}-{nums[-1]}"
    return tok

def build_s2_output_filename(source_filenames, enriched_count, total_target, fallback_first_name=""):
    """Build clean v1.4.0 per-batch or multi-batch S2 filename with exact enriched count and _Partial suffix when incomplete.
    Examples:
      Single 10/10: S2_Batch6_2026-12-04_Arief_10rows.xlsx
      Single  8/10: S2_Batch6_2026-12-04_Arief_8of10rows_Partial.xlsx
      Multi  6-8  : S2_Batch6-8_2026-12-04_Arief_25rows.xlsx
      Multi 6+8+10: S2_Batch6+8+10_2026-12-04_Arief_20of25rows_Partial.xlsx
    """
    en_n = max(0, int(enriched_count or 0))
    tot_n = max(en_n, int(total_target or 0))
    is_complete = (tot_n > 0 and en_n >= tot_n)
    count_part = f"{en_n}rows" if is_complete else f"{en_n}of{tot_n}rows_Partial"

    srcs = [os.path.basename(str(f or "").strip()) for f in (source_filenames or []) if str(f or "").strip()]
    today_str = datetime.now().strftime("%Y-%m-%d")

    # Single-file S2 naming (S1_Batch<N>_<YYYY-MM-DD>_... or legacy S1_<YYYY-MM-DD>_Batch<N>_...)
    if len(srcs) == 1:
        src = srcs[0]
        m_v14 = re.match(
            r"^S1_(Batch\d+)_(\d{4}-\d{2}-\d{2})_([A-Za-z][A-Za-z0-9]*)_\d+rows\.xlsx$",
            src,
            flags=re.IGNORECASE,
        )
        if m_v14:
            b_tok = "Batch" + re.sub(r"[^0-9]", "", m_v14.group(1))
            d_str = m_v14.group(2)
            name_tok = m_v14.group(3)
            return f"S2_{b_tok}_{d_str}_{name_tok}_{count_part}.xlsx"

        m_v121 = re.match(
            r"^S1_(\d{4}-\d{2}-\d{2})_(Batch\d+)_([A-Za-z][A-Za-z0-9]*)_\d+rows\.xlsx$",
            src,
            flags=re.IGNORECASE,
        )
        if m_v121:
            d_str = m_v121.group(1)
            b_tok = "Batch" + re.sub(r"[^0-9]", "", m_v121.group(2))
            name_tok = m_v121.group(3)
            return f"S2_{b_tok}_{d_str}_{name_tok}_{count_part}.xlsx"

        m_v120 = re.match(
            r"^(Batch\d+)_([A-Za-z][A-Za-z0-9]*)_\d+rows\.xlsx$",
            src,
            flags=re.IGNORECASE,
        )
        if m_v120:
            b_tok = "Batch" + re.sub(r"[^0-9]", "", m_v120.group(1))
            name_tok = m_v120.group(2)
            return f"S2_{b_tok}_{today_str}_{name_tok}_{count_part}.xlsx"

        stem = os.path.splitext(src)[0]
        stem = re.sub(r"_(?:\d+of)?\d+rows(?:_Partial)?$", "", stem, flags=re.IGNORECASE)
        if re.match(r"^S1_", stem, flags=re.IGNORECASE):
            stem = "S2_" + stem[3:]
        elif not re.match(r"^S2_", stem, flags=re.IGNORECASE):
            stem = "S2_" + stem
        return f"{stem}_{count_part}.xlsx"

    # Multi-file / Combined S2 naming: S2_Batch6-8_<YYYY-MM-DD>_<FirstName>_<EnrichedRows>rows.xlsx
    dates_found = []
    batch_nums = []
    all_have_batch = bool(srcs)
    owners_found = []
    for fn in srcs:
        inf_d, _ = _infer_date_batch_from_filename(fn)
        if inf_d:
            dates_found.append(inf_d)
        mb = re.search(r"Batch(\d+)", fn, flags=re.IGNORECASE)
        if mb:
            batch_nums.append(int(mb.group(1)))
        else:
            all_have_batch = False
        ow = _infer_owner_from_filename(fn)
        if ow:
            owners_found.append(ow)

    date_tok = sorted(dates_found)[-1] if dates_found and len(set(dates_found)) == 1 else today_str
    uniq_owners = list(dict.fromkeys(owners_found))
    if len(uniq_owners) == 1:
        first_name = uniq_owners[0]
    elif fallback_first_name:
        first_name = re.sub(r"[^A-Za-z0-9]", "", str(fallback_first_name)) or _resolve_first_name()
    else:
        first_name = _resolve_first_name()

    if all_have_batch and batch_nums:
        batch_tok = format_batch_numbers_token(batch_nums)
    elif srcs:
        batch_tok = f"{len(srcs)}Batches"
    else:
        batch_tok = "Combined"

    return f"S2_{batch_tok}_{date_tok}_{first_name}_{count_part}.xlsx"

def _unique_s2_filepath(filename):
    """Save new S2 exports strictly into Desktop/ETrust_Extracted_Excel without overwriting existing files."""
    os.makedirs(EXTRACTED_EXCEL_DIR, exist_ok=True)
    safe_fn = os.path.basename(str(filename or "").strip()) or f"S2_{datetime.now().strftime('%Y-%m-%d_%H%M%S')}.xlsx"
    base_path = os.path.join(EXTRACTED_EXCEL_DIR, safe_fn)
    if not os.path.exists(base_path):
        return base_path
    stem, ext = os.path.splitext(safe_fn)
    idx = 2
    while True:
        cand = os.path.join(EXTRACTED_EXCEL_DIR, f"{stem}_{idx}{ext}")
        if not os.path.exists(cand):
            return cand
        idx += 1

def _extract_enriched_rows_df(df):
    """Return a clean 10-column Master Sheet DataFrame containing only rows with non-empty TEL1 or TEL2."""
    cols10 = ["Customer ID", "Order Number", "Customer Name", "NRIC", "Product", "TEL1", "TEL2", "Date", "Batch", "Extractor"]
    if df is None or len(df) == 0:
        return pd.DataFrame(columns=cols10)
    df_norm = ensure_seven_columns(df.copy())
    def_ext = _resolve_first_name()
    kept = []
    for row in df_norm.itertuples(index=False):
        raw_t1 = _clean_cell_str(row[5])
        raw_t2 = _clean_cell_str(row[6])
        t1 = _normalize_malaysian_phone(raw_t1) if _is_real_enriched_phone(raw_t1) else ""
        t2 = _normalize_malaysian_phone(raw_t2) if _is_real_enriched_phone(raw_t2) else ""
        if not _has_enriched_phone(t1, t2):
            continue
        kept.append([
            _clean_cell_str(row[0]),
            _clean_cell_str(row[1]),
            _clean_cell_str(row[2]),
            _normalize_malaysian_ic(_clean_cell_str(row[3])),
            _clean_cell_str(row[4]),
            t1,
            t2,
            (_clean_cell_str(row[7]) if len(row) > 7 else "") or datetime.now().strftime("%Y-%m-%d"),
            _clean_cell_str(row[8]) if len(row) > 8 else "",
            (_clean_cell_str(row[9]) if len(row) > 9 else "") or def_ext,
        ])
    return pd.DataFrame(kept, columns=cols10)

def _save_s2_temp_progress(df, temp_filepath):
    """Save crash-safe mid-run enriched rows to a temporary S2_running_*.xlsx file."""
    if not temp_filepath or df is None:
        return 0
    en_df = _extract_enriched_rows_df(df)
    if len(en_df) == 0:
        return 0
    tmp_p = temp_filepath + ".tmp.xlsx"
    save_enriched_excel(en_df, tmp_p)
    os.replace(tmp_p, temp_filepath)
    return len(en_df)

DEFAULT_MASTER_SHEET_ID = "1SrY3SkD8TYONI0qAG9_OlvZG2ZXL6IQ0LK2101_p10o"

def _push_s2_batch_to_master_sheet(en_df, final_name, source_filenames=None):
    """Automatically push completed S2 enriched rows (A:G + metadata) to EXTRACTED CD MASTER via S3 -> Cloud Relay."""
    if en_df is None or len(en_df) == 0:
        return
    rows_payload = []
    for _, r in en_df.iterrows():
        cid = str(r.iloc[0] if len(r) > 0 else "").strip().lstrip("'")
        if re.fullmatch(r"\d+\.0+", cid):
            cid = cid.split(".", 1)[0]
        if not cid or cid.lower() in ("nan", "none"):
            continue
        vals = []
        for c_i in range(7):
            v = str(r.iloc[c_i] if c_i < len(r) else "").strip()
            if v.lower() in ("nan", "none"):
                v = ""
            if v.startswith("'"):
                v = v[1:].strip()
            if c_i in (0, 1) and re.fullmatch(r"\d+\.0+", v):
                v = v.split(".", 1)[0]
            elif c_i == 3 and v:
                v = _normalize_malaysian_ic(v)
            elif c_i in (5, 6) and v:
                v = _normalize_malaysian_phone(v) if _is_real_enriched_phone(v) else ""
            vals.append(v)
        # Never push skipped / blank-phone rows to EXTRACTED CD MASTER
        if not _has_enriched_phone(vals[5], vals[6]):
            continue
        rows_payload.append(vals)
    if not rows_payload:
        return

    # Infer batch label (e.g., Batch11, Batch6-8) and date from output filename or DataFrame
    fn = os.path.basename(str(final_name or ""))
    mb = re.search(r"(Batch\d+(?:[-+]\d+)*)", fn, flags=re.IGNORECASE)
    batch_label = mb.group(1) if mb else ""
    if not batch_label and "Batch" in en_df.columns:
        bvals = [str(x).strip() for x in en_df["Batch"].dropna().tolist() if str(x).strip()]
        if bvals:
            batch_label = bvals[0]
    if not batch_label:
        batch_label = "S2Batch"
    md = re.search(r"(\d{4}-\d{2}-\d{2})", fn)
    date_str = md.group(1) if md else datetime.now().strftime("%Y-%m-%d")
    who_name = _resolve_first_name() or _infer_owner_from_filename(fn) or "Agent"

    def _w():
        try:
            _push_s2_rows_payload_sync(rows_payload, batch_label, date_str, who_name, fn)
        except Exception as e:
            add_log(f"⚠️ Master Sheet S2 sync error: {str(e)[:120]}")
    threading.Thread(target=_w, daemon=True).start()

def _push_s2_rows_payload_sync(rows_payload, batch_label, date_str, who_name, fn):
    if not rows_payload:
        return False
    cfg = _load_telemetry_config()
    local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
    s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
    payload = {
        "action": "ingest_batch_to_master",
        "sheet_id": DEFAULT_MASTER_SHEET_ID,
        "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
        "batch_label": batch_label,
        "date": date_str,
        "type": "Enrich",
        "who": who_name,
        "filename": fn,
        "device_id": DEVICE_ID,
        "rows": rows_payload,
    }
    backoff_delays = [2.0, 4.0, 8.0, 14.0, 22.0]
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    res = None
    for attempt in range(len(backoff_delays) + 1):
        res = _post_json_safe(f"{s3_base}/api/master/ingest_batch", payload, timeout=65.0, log_errors=False)
        if not (isinstance(res, dict) and res.get("ok")):
            is_s3_busy = isinstance(res, dict) and (res.get("retryable") or "relay_busy" in str(res.get("error") or "").lower())
            if (not is_s3_busy) and cloud_url.startswith(("http://", "https://")):
                res = _post_json_safe(cloud_url, payload, timeout=65.0, log_errors=(attempt == len(backoff_delays)), label="MasterSheetS2Sync", retries=0)
        if isinstance(res, dict) and res.get("ok"):
            break
        err_str = str((res or {}).get("error") or "").lower()
        should_retry = (
            res is None
            or (isinstance(res, dict) and res.get("retryable"))
            or any(tok in err_str for tok in ("relay_busy", "lock", "timeout", "timed out", "temporarily", "429", "502", "503", "504", "connection"))
        )
        if should_retry and attempt < len(backoff_delays):
            wait_s = backoff_delays[attempt] + random.uniform(0.1, 0.9)
            add_log(f"⏳ Master Sheet lock busy — retrying S2 sync ({batch_label}) in {wait_s:.1f}s (attempt {attempt + 1}/{len(backoff_delays)})...")
            time.sleep(wait_s)
        else:
            break
    if isinstance(res, dict) and res.get("ok"):
        upd_cnt = res.get("sheet_rows_updated", res.get("replaced_in_sheet", 0))
        add_log(
            f"☁️ Synced {batch_label} ({len(rows_payload)} enriched rows) to EXTRACTED CD MASTER: "
            f"{upd_cnt} updated in SHEET, +{res.get('added_to_sheet', 0)} appended, "
            f"{res.get('routed_to_duplicates', 0)} Duplicates, archived to S2 tab."
        )
        return True
    elif isinstance(res, dict) and res.get("error"):
        add_log(f"⚠️ Master Sheet S2 sync note: {str(res.get('error'))[:160]}")
    else:
        add_log(f"⚠️ Master Sheet S2 sync note: could not reach Cloud Relay after {len(backoff_delays) + 1} attempts (saved safely for auto-retry).")
    return False

def _is_owner_laptop():
    return bool(DEVICE_ID in OWNER_WHITELIST)

def _vault_derive_keys(salt_bytes, context_str):
    seed = MASTER_SECRET + f"|{DEVICE_ID}|S2|{context_str}".encode("utf-8")
    dk = hashlib.pbkdf2_hmac("sha256", seed, salt_bytes, 60000, dklen=64)
    return dk[:32], dk[32:]

def _vault_ctr_xor(data_bytes, enc_key, nonce):
    out = bytearray(len(data_bytes))
    n = len(data_bytes)
    pos = 0
    ctr = 0
    while pos < n:
        ks = hashlib.sha256(enc_key + nonce + ctr.to_bytes(8, "big")).digest()
        chunk_len = min(32, n - pos)
        for i in range(chunk_len):
            out[pos + i] = data_bytes[pos + i] ^ ks[i]
        pos += chunk_len
        ctr += 1
    return bytes(out)

def _vault_encrypt_bytes(raw_bytes, context_str):
    salt = os.urandom(16)
    nonce = os.urandom(16)
    enc_key, mac_key = _vault_derive_keys(salt, context_str)
    ct = _vault_ctr_xor(raw_bytes, enc_key, nonce)
    tag = hmac.new(mac_key, b"ETENC1" + salt + nonce + ct, hashlib.sha256).digest()
    return b"ETENC1" + salt + nonce + tag + ct

def _vault_decrypt_bytes(enc_bytes, context_str):
    if not enc_bytes or len(enc_bytes) < 70 or enc_bytes[:6] != b"ETENC1":
        raise ValueError("Invalid encrypted vault header.")
    salt = enc_bytes[6:22]
    nonce = enc_bytes[22:38]
    tag = enc_bytes[38:70]
    ct = enc_bytes[70:]
    enc_key, mac_key = _vault_derive_keys(salt, context_str)
    exp_tag = hmac.new(mac_key, b"ETENC1" + salt + nonce + ct, hashlib.sha256).digest()
    if not hmac.compare_digest(tag, exp_tag):
        raise ValueError("Encrypted vault integrity check failed.")
    return _vault_ctr_xor(ct, enc_key, nonce)

def _load_vault_index():
    with _vault_lock:
        if os.path.isfile(VAULT_INDEX_FILE):
            try:
                d = json.load(open(VAULT_INDEX_FILE, "r", encoding="utf-8"))
                if isinstance(d, dict) and isinstance(d.get("batches"), list):
                    return d
            except Exception:
                pass
        return {"batches": []}

def _save_vault_index(idx_obj):
    with _vault_lock:
        os.makedirs(VAULT_DIR, exist_ok=True)
        tmp = VAULT_INDEX_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(idx_obj, f, indent=2, ensure_ascii=False)
        os.replace(tmp, VAULT_INDEX_FILE)

def _vault_mark_flag(vault_id, **kwargs):
    with _vault_lock:
        idx = _load_vault_index()
        changed = False
        for b in idx["batches"]:
            if b.get("vault_id") == vault_id:
                for k, v in kwargs.items():
                    b[k] = v
                changed = True
                break
        if changed:
            _save_vault_index(idx)

def _build_s2_excel_bytes(en_df):
    import tempfile
    fd, tmp_f = tempfile.mkstemp(prefix="et_s2_mem_", suffix=".xlsx")
    os.close(fd)
    try:
        save_enriched_excel(en_df, tmp_f)
        with open(tmp_f, "rb") as rf:
            return rf.read()
    finally:
        try:
            os.remove(tmp_f)
        except Exception:
            pass

def _s2_df_to_rows_payload(en_df):
    rows_payload = []
    if en_df is None or len(en_df) == 0:
        return rows_payload
    for _, r in en_df.iterrows():
        cid = _clean_cell_str(r.iloc[0])
        if cid.startswith("'"):
            cid = cid[1:].strip()
        if cid.endswith(".0") and cid[:-2].isdigit():
            cid = cid[:-2]
        order_no = _clean_cell_str(r.iloc[1])
        if order_no.startswith("'"):
            order_no = order_no[1:].strip()
        if not cid and not order_no:
            continue
        t1_raw = _clean_cell_str(r.iloc[5])
        t2_raw = _clean_cell_str(r.iloc[6])
        t1 = _normalize_malaysian_phone(t1_raw) if _is_real_enriched_phone(t1_raw) else ""
        t2 = _normalize_malaysian_phone(t2_raw) if _is_real_enriched_phone(t2_raw) else ""
        if not _has_enriched_phone(t1, t2):
            continue
        rows_payload.append([
            cid,
            order_no,
            _clean_cell_str(r.iloc[2]),
            _normalize_malaysian_ic(_clean_cell_str(r.iloc[3])),
            _clean_cell_str(r.iloc[4]),
            t1,
            t2,
        ])
    return rows_payload

def _vault_save_s2_running_checkpoint(session_code, df, src_files):
    try:
        en_df = _extract_enriched_rows_df(df)
        if len(en_df) == 0:
            return
        os.makedirs(VAULT_DIR, exist_ok=True)
        env_obj = {
            "app": "S2",
            "running": True,
            "session_code": session_code,
            "date": datetime.now().strftime("%Y-%m-%d"),
            "who": _resolve_first_name(),
            "source_filenames": list(src_files or []),
            "rows_payload": _s2_df_to_rows_payload(en_df),
        }
        raw = json.dumps(env_obj, ensure_ascii=False).encode("utf-8")
        enc = _vault_encrypt_bytes(raw, f"S2_running_{session_code}")
        fp = os.path.join(VAULT_DIR, f"S2_running_{session_code}.etrust_enc")
        tmp = fp + ".tmp"
        with open(tmp, "wb") as f:
            f.write(enc)
        os.replace(tmp, fp)
    except Exception:
        pass

def _vault_cleanup_s2_running_checkpoint(session_code):
    fp = os.path.join(VAULT_DIR, f"S2_running_{session_code}.etrust_enc")
    if os.path.exists(fp):
        try:
            os.remove(fp)
        except Exception:
            pass

def _upload_team_vault_backup_sync(xlsx_bytes, filename, batch_label, date_str, who_name, row_count):
    import base64
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not cloud_url.startswith(("http://", "https://")):
        return False
    res = _post_json_safe(
        cloud_url,
        {
            "action": "team_vault_upload",
            "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
            "device_id": DEVICE_ID,
            "teammate_name": _resolve_teammate_name(DEVICE_ID) or who_name or _resolve_first_name(),
            "app": "S2",
            "date": date_str,
            "batch_label": batch_label,
            "filename": filename,
            "row_count": int(row_count or 0),
            "content_b64": base64.b64encode(xlsx_bytes).decode("ascii"),
        },
        timeout=90.0,
        log_errors=False,
        retries=1,
    )
    return bool(isinstance(res, dict) and res.get("ok"))

def _vault_finalize_teammate_s2_batch(final_name, en_df, batch_label, date_str, who_name, session_code=""):
    import base64
    os.makedirs(VAULT_DIR, exist_ok=True)
    xlsx_bytes = _build_s2_excel_bytes(en_df)
    sha = hashlib.sha256(xlsx_bytes).hexdigest()
    vault_id = f"VS2-{uuid.uuid4().hex[:10].upper()}"
    enc_filename = f"{os.path.splitext(os.path.basename(final_name))[0]}_{vault_id}.etrust_enc"
    rows_payload = _s2_df_to_rows_payload(en_df)
    env_obj = {
        "app": "S2",
        "vault_id": vault_id,
        "filename": final_name,
        "batch_label": batch_label,
        "date": date_str,
        "who": who_name,
        "row_count": len(rows_payload),
        "sha256": sha,
        "xlsx_b64": base64.b64encode(xlsx_bytes).decode("ascii"),
        "rows_payload": rows_payload,
    }
    enc_bytes = _vault_encrypt_bytes(json.dumps(env_obj, ensure_ascii=False).encode("utf-8"), vault_id)
    enc_fp = os.path.join(VAULT_DIR, enc_filename)
    tmp_fp = enc_fp + ".tmp"
    with open(tmp_fp, "wb") as f:
        f.write(enc_bytes)
    os.replace(tmp_fp, enc_fp)
    if session_code:
        _vault_cleanup_s2_running_checkpoint(session_code)

    entry = {
        "vault_id": vault_id,
        "filename": final_name,
        "batch_label": batch_label,
        "date": date_str,
        "who": who_name,
        "row_count": len(rows_payload),
        "sha256": sha,
        "enc_file": enc_filename,
        "gsheet_synced": False,
        "team_vault_uploaded": False,
        "unlock_status": "locked",
        "unlock_request_id": "",
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    with _vault_lock:
        idx = _load_vault_index()
        idx["batches"].insert(0, entry)
        idx["batches"] = idx["batches"][:150]
        _save_vault_index(idx)

    def _bg_upload():
        try:
            if _upload_team_vault_backup_sync(xlsx_bytes, final_name, batch_label, date_str, who_name, len(rows_payload)):
                _vault_mark_flag(vault_id, team_vault_uploaded=True)
        except Exception:
            pass
    threading.Thread(target=_bg_upload, daemon=True).start()
    return vault_id, enc_fp

def _vault_request_unlock(vault_id):
    with _vault_lock:
        idx = _load_vault_index()
        target = next((b for b in idx["batches"] if b.get("vault_id") == vault_id), None)
    if not target:
        return {"ok": False, "error": "Encrypted batch not found in vault."}
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not cloud_url.startswith(("http://", "https://")):
        return {"ok": False, "error": "Cloud Relay unavailable — check internet connection."}
    req_id = f"UNL-{DEVICE_ID}-S2-{uuid.uuid4().hex[:6].upper()}"
    res = _post_json_safe(
        cloud_url,
        {
            "action": "excel_unlock_request",
            "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
            "request_id": req_id,
            "device_id": DEVICE_ID,
            "teammate_name": _resolve_teammate_name(DEVICE_ID) or target.get("who") or _resolve_first_name(),
            "app": "S2",
            "filename": target.get("filename") or "",
            "batch_label": target.get("batch_label") or "",
            "row_count": int(target.get("row_count") or 0),
            "sha256": target.get("sha256") or "",
        },
        timeout=15.0,
        log_errors=False,
    )
    if isinstance(res, dict) and res.get("ok"):
        eff_id = str(res.get("request_id") or req_id)
        eff_st = str(res.get("status") or "pending")
        _vault_mark_flag(vault_id, unlock_request_id=eff_id, unlock_status=eff_st)
        return {"ok": True, "request_id": eff_id, "status": eff_st}
    return {"ok": False, "error": str((res or {}).get("error") or "Failed sending unlock request.")}

def _vault_check_unlock_live(vault_id):
    with _vault_lock:
        idx = _load_vault_index()
        target = next((b for b in idx["batches"] if b.get("vault_id") == vault_id), None)
    if not target:
        return None, "not_found"
    req_id = str(target.get("unlock_request_id") or "").strip()
    if not req_id:
        return target, str(target.get("unlock_status") or "locked")
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if cloud_url.startswith(("http://", "https://")):
        res = _post_json_safe(
            cloud_url,
            {
                "action": "excel_unlock_status",
                "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
                "request_id": req_id,
                "device_id": DEVICE_ID,
            },
            timeout=10.0,
            log_errors=False,
        )
        if isinstance(res, dict) and res.get("ok"):
            st = str(res.get("status") or "pending")
            if st != target.get("unlock_status"):
                _vault_mark_flag(vault_id, unlock_status=st)
                target["unlock_status"] = st
            return target, st
    return target, str(target.get("unlock_status") or "pending")

def _vault_decrypt_approved_xlsx(vault_id):
    import base64
    target, st = _vault_check_unlock_live(vault_id)
    if not target:
        return None, "", "Encrypted batch not found."
    if st != "approved":
        return None, "", f"Admin approval required before unlocking this Excel (current status: {st})."
    enc_fp = os.path.join(VAULT_DIR, str(target.get("enc_file") or ""))
    if not os.path.isfile(enc_fp):
        return None, "", "Encrypted vault file missing on disk."
    env_bytes = _vault_decrypt_bytes(open(enc_fp, "rb").read(), vault_id)
    env_obj = json.loads(env_bytes.decode("utf-8"))
    xlsx_bytes = base64.b64decode(env_obj["xlsx_b64"])
    fn = os.path.basename(str(target.get("filename") or env_obj.get("filename") or f"{vault_id}.xlsx"))
    return xlsx_bytes, fn, ""

def _start_vault_recovery_daemon():
    if _is_owner_laptop():
        return
    def _loop():
        import base64
        time.sleep(8.0)
        while True:
            try:
                with state_lock:
                    running_now = bool(state.get("is_running"))
                if not running_now and os.path.isdir(VAULT_DIR):
                    for fn in list(os.listdir(VAULT_DIR)):
                        if fn.startswith("S2_running_") and fn.endswith(".etrust_enc"):
                            fp = os.path.join(VAULT_DIR, fn)
                            sess = fn[len("S2_running_"):-len(".etrust_enc")]
                            try:
                                raw = _vault_decrypt_bytes(open(fp, "rb").read(), f"S2_running_{sess}")
                                env_obj = json.loads(raw.decode("utf-8"))
                                rp = env_obj.get("rows_payload") or []
                                if rp:
                                    dt_r = str(env_obj.get("date") or datetime.now().strftime("%Y-%m-%d"))
                                    who_r = str(env_obj.get("who") or _resolve_first_name())
                                    rec_fn = f"S2_Recovered_{dt_r}_{who_r}_{len(rp)}rows.xlsx"
                                    cols7 = ["Customer ID", "Order Number", "Customer Name", "NRIC", "Product", "TEL1", "TEL2"]
                                    rec_df = ensure_seven_columns(pd.DataFrame(rp, columns=cols7))
                                    vid, _ = _vault_finalize_teammate_s2_batch(rec_fn, rec_df, "Recovered", dt_r, who_r, session_code=sess)
                                    add_log(f"♻️ Crash recovery: secured {len(rp)} unsent S2 enriched rows into encrypted vault ({vid}).")
                                else:
                                    os.remove(fp)
                            except Exception:
                                pass
                idx = _load_vault_index()
                for b in list(idx.get("batches") or []):
                    vid = str(b.get("vault_id") or "")
                    enc_fp = os.path.join(VAULT_DIR, str(b.get("enc_file") or ""))
                    if not (vid and os.path.isfile(enc_fp)):
                        continue
                    if not b.get("gsheet_synced") or not b.get("team_vault_uploaded"):
                        try:
                            env_obj = json.loads(_vault_decrypt_bytes(open(enc_fp, "rb").read(), vid).decode("utf-8"))
                            if not b.get("gsheet_synced") and env_obj.get("rows_payload"):
                                if _push_s2_rows_payload_sync(env_obj["rows_payload"], b.get("batch_label") or "Enrich", b.get("date") or "", b.get("who") or "", b.get("filename") or ""):
                                    _vault_mark_flag(vid, gsheet_synced=True)
                            if not b.get("team_vault_uploaded") and env_obj.get("xlsx_b64"):
                                xbytes = base64.b64decode(env_obj["xlsx_b64"])
                                if _upload_team_vault_backup_sync(xbytes, b.get("filename") or "", b.get("batch_label") or "", b.get("date") or "", b.get("who") or "", b.get("row_count") or 0):
                                    _vault_mark_flag(vid, team_vault_uploaded=True)
                        except Exception:
                            pass
                    if b.get("unlock_status") == "pending" and b.get("unlock_request_id"):
                        try:
                            _vault_check_unlock_live(vid)
                        except Exception:
                            pass
            except Exception:
                pass
            time.sleep(30.0)
    threading.Thread(target=_loop, daemon=True).start()

# ---------------- SHARED CLOUD S2 ENRICHMENT POOL (EXTRACTED CD MASTER) ----------------

def fetch_cloud_s2_summary():
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not cloud_url.startswith(("http://", "https://")):
        return {"ok": False, "error": "Cloud Relay URL not configured."}
    res = _post_json_safe(
        cloud_url,
        {
            "action": "s2_cloud_summary",
            "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
            "device_id": DEVICE_ID,
            "hwid": DEVICE_ID,
            "sheet_id": DEFAULT_MASTER_SHEET_ID,
        },
        timeout=25.0,
        log_errors=False,
    )
    if isinstance(res, dict) and res.get("ok"):
        if not _is_owner_laptop():
            # Defense-in-depth client scoping (server already enforces fail-closed HWID lock)
            my_id = str(DEVICE_ID or "").strip().upper()
            own_batches = []
            for b in (res.get("batches") or []):
                if not isinstance(b, dict):
                    continue
                b_own = str(b.get("owner_device_id") or "").strip().upper()
                if b_own and b_own != my_id:
                    continue
                b_clean = dict(b)
                b_clean["teammate_name"] = ""
                b_clean["claimed_by_others"] = 0
                own_batches.append(b_clean)
            res = dict(res)
            res["is_owner"] = False
            res["scope"] = "self_only"
            res["teammates"] = []
            res["active_claimed_by_others"] = 0
            res["batches"] = own_batches
            res["batches_with_unenriched"] = sum(1 for b in own_batches if int(b.get("unenriched_rows") or 0) > 0)
            res["total_unenriched_rows"] = sum(int(b.get("unenriched_rows") or 0) for b in own_batches)
            res["today_unenriched_rows"] = sum(int(b.get("unenriched_rows") or 0) for b in own_batches if b.get("is_today"))
        return res
    return {"ok": False, "error": str((res or {}).get("error") or "Could not fetch Master Sheet unenriched pool.")}

def claim_and_queue_cloud_s2(batch_keys=None, teammate_name="", today_only=False, limit=500):
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not cloud_url.startswith(("http://", "https://")):
        return {"ok": False, "error": "Cloud Relay URL not configured."}
    is_own_lap = _is_owner_laptop()
    if not is_own_lap:
        teammate_name = ""
    eff_lim = max(1, min(2000, int(limit or 500)))
    req_ttl = 5400 if eff_lim > 1500 else (4500 if eff_lim > 1000 else (3600 if eff_lim > 500 else 2700))
    dev_lbl = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name() or DEVICE_ID
    payload = {
        "action": "s2_cloud_claim",
        "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
        "device_id": DEVICE_ID,
        "hwid": DEVICE_ID,
        "device_label": dev_lbl,
        "sheet_id": DEFAULT_MASTER_SHEET_ID,
        "today_only": bool(today_only),
        "limit": eff_lim,
        "ttl_sec": req_ttl,
    }
    if batch_keys:
        payload["batch_keys"] = list(batch_keys)
    if is_own_lap and teammate_name:
        payload["teammate_name"] = str(teammate_name).strip()

    res = _post_json_safe(cloud_url, payload, timeout=50.0, log_errors=False, retries=1)
    if not (isinstance(res, dict) and res.get("ok")):
        return {"ok": False, "error": str((res or {}).get("error") or "Cloud claim failed.")}

    rows = res.get("rows") or []
    if not rows:
        skipped = int(res.get("skipped_already_claimed") or 0) if is_own_lap else 0
        msg = (
            f"All matching unenriched rows ({skipped}) are currently claimed by another laptop."
            if skipped > 0
            else (
                "No unenriched rows remaining for that selection on EXTRACTED CD MASTER."
                if is_own_lap
                else "No unenriched S1 rows of yours remaining for that selection."
            )
        )
        return {"ok": False, "error": msg, "skipped_already_claimed": skipped}

    cols10 = ["Customer ID", "Order Number", "Customer Name", "NRIC", "Product", "TEL1", "TEL2", "Date", "Batch", "Extractor"]
    data_rows = []
    batch_labels_seen = []
    cids_claimed = []
    for r in rows:
        cid = str(r.get("cid") or "").strip()
        if cid:
            cids_claimed.append(cid)
        bl = str(r.get("batch_label") or "").strip()
        if bl and bl not in batch_labels_seen:
            batch_labels_seen.append(bl)
        data_rows.append([
            cid,
            str(r.get("order_no") or "").strip(),
            str(r.get("name") or "").strip(),
            _normalize_malaysian_ic(str(r.get("nric") or "").strip()),
            str(r.get("product") or "").strip(),
            "",
            "",
            str(r.get("date") or datetime.now().strftime("%Y-%m-%d")).strip(),
            bl,
            str(r.get("teammate_name") or dev_lbl).strip() if is_own_lap else dev_lbl,
        ])

    df_cloud = pd.DataFrame(data_rows, columns=cols10)
    if is_own_lap:
        if teammate_name:
            q_lbl = f"Cloud S2 ({teammate_name} · {len(df_cloud)} rows)"
        elif batch_labels_seen and len(batch_labels_seen) <= 3:
            q_lbl = f"Cloud S2 ({'+'.join(batch_labels_seen)} · {len(df_cloud)} rows)"
        else:
            q_lbl = f"Cloud S2 Master Pool ({len(df_cloud)} rows across {len(batch_labels_seen) or 1} batches)"
    else:
        if batch_labels_seen and len(batch_labels_seen) <= 3:
            q_lbl = f"My S1 Batch ({'+'.join(batch_labels_seen)} · {len(df_cloud)} rows)"
        else:
            q_lbl = f"My S1 Unenriched ({len(df_cloud)} rows across {len(batch_labels_seen) or 1} batches)"

    pseudo_srcs = [f"S1_{bl}_{datetime.now().strftime('%Y-%m-%d')}_{re.sub(r'[^A-Za-z0-9]', '', str(teammate_name or dev_lbl)) or 'Team'}_{len(df_cloud)}rows.xlsx" for bl in (batch_labels_seen[:6] or ["Cloud"])]
    exp_out = build_s2_output_filename(pseudo_srcs, len(df_cloud), len(df_cloud))

    with state_lock:
        state["queued_df"] = df_cloud
        state["queued_label"] = q_lbl
        state["queued_filenames"] = pseudo_srcs
        state["uploaded_filename"] = None
        state["display_filename"] = q_lbl
        state["cloud_claim_cids"] = list(cids_claimed)
        state["cloud_claim_token"] = str(res.get("claim_token") or "")

    eff_ttl_sec = int(res.get("ttl_sec") or req_ttl)
    eff_ttl_min = max(1, int(round(eff_ttl_sec / 60.0)))
    add_log(f"☁️ Claimed & queued {len(df_cloud)} unenriched rows from EXTRACTED CD MASTER ({q_lbl}; {eff_ttl_min}m multi-laptop lock active).")
    return {
        "ok": True,
        "label": q_lbl,
        "expected_output": exp_out,
        "pending_rows": len(df_cloud),
        "claimed_count": len(df_cloud),
        "ttl_sec": eff_ttl_sec,
        "skipped_already_claimed": int(res.get("skipped_already_claimed") or 0),
        "claim_token": str(res.get("claim_token") or ""),
        "batches": batch_labels_seen,
    }

_fleet_sync_lock = threading.Lock()
_fleet_enriched_cids = set()
_fleet_dup_cids = set()
_fleet_claimed_cids = set()
_fleet_sync_last_ts = [0.0]
_fleet_sync_in_flight = [False]

def _check_local_s3_registry_dups(items_list):
    """Instant (<2ms) defense-in-depth check against Main MacBook S3's full 56k+ extracted_registry.json."""
    if not items_list or not _is_owner_laptop():
        return {}
    try:
        res = _post_json_safe(
            "http://127.0.0.1:8777/api/s2_check_local_registry",
            {"device_id": DEVICE_ID, "items": items_list[:5000]},
            timeout=2.0,
            log_errors=False,
            retries=0,
        )
        if isinstance(res, dict) and res.get("ok") and isinstance(res.get("hits"), dict):
            return res["hits"]
    except Exception:
        pass
    return {}

def precheck_and_claim_fleet_s2(items_list, claim_fresh=True, check_other_extracted=False):
    """Before S2 opens/scrapes rows from an S1 Excel file, check every Customer ID & Order Number against:
    1. Fleet Relay v2.4.0 ('SHEET ', 'S2', 'Colored Rows', 'Duplicates', persistent Drive ETrust_S2_Enriched_Index.json,
       active ETrust_S2_Claims.json, and fleet extracted_registry + optional other-laptop S1 extracted ownership).
    2. Local S3 full extracted_registry.json (instant <2ms check on Main MacBook).
    Skips any ID/Order already enriched, duplicated, or claimed/processed by another laptop."""
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not items_list:
        return {"ok": False, "error": "Empty list."}
    local_s3_hits = _check_local_s3_registry_dups(items_list)
    if not cloud_url.startswith(("http://", "https://")):
        if local_s3_hits:
            return {"ok": True, "fallback": True, "skip_enriched": {}, "skip_claimed": local_s3_hits, "fresh_cids": []}
        return {"ok": False, "error": "Cloud Relay unavailable."}
    dev_lbl = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name() or DEVICE_ID
    eff_n = len(items_list)
    req_ttl = 5400 if eff_n > 1500 else (4500 if eff_n > 1000 else (3600 if eff_n > 500 else 2700))
    payload = {
        "action": "s2_precheck_and_claim",
        "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
        "device_id": DEVICE_ID,
        "hwid": DEVICE_ID,
        "device_label": dev_lbl,
        "sheet_id": DEFAULT_MASTER_SHEET_ID,
        "claim_fresh": bool(claim_fresh),
        "check_other_extracted": bool(check_other_extracted),
        "ttl_sec": req_ttl,
        "items": items_list[:5000],
    }
    res = _post_json_safe(cloud_url, payload, timeout=35.0, log_errors=False, retries=2)
    if isinstance(res, dict) and res.get("ok"):
        skip_en = dict(res.get("skip_enriched") or {})
        skip_cl = dict(res.get("skip_claimed") or {})
        fresh_c = list(res.get("fresh_cids") or [])
        if local_s3_hits:
            for hc, hinfo in local_s3_hits.items():
                if hc not in skip_en and hc not in skip_cl:
                    skip_cl[hc] = hinfo
            fresh_c = [fc for fc in fresh_c if fc not in skip_cl and fc not in skip_en]
        with _fleet_sync_lock:
            _fleet_enriched_cids.update(skip_en.keys())
            for sck, scv in skip_cl.items():
                if isinstance(scv, dict) and scv.get("reason") in ("fleet_duplicate_tab", "s3_local_s2_registry", "processed_in_fleet_registry"):
                    _fleet_dup_cids.add(sck)
                else:
                    _fleet_claimed_cids.add(sck)
        res = dict(res)
        res["skip_enriched"] = skip_en
        res["skip_claimed"] = skip_cl
        res["fresh_cids"] = fresh_c
        return res

    # Fallback if relay is still on an older deployment without s2_precheck_and_claim:
    # check GET ?action=fleet extracted_registry for S2 IDs already processed by another laptop.
    try:
        sep = "&" if "?" in cloud_url else "?"
        fl_res = _get_json_safe(f"{cloud_url}{sep}action=fleet", timeout=15.0)
        if isinstance(fl_res, dict) and fl_res.get("ok"):
            reg = fl_res.get("extracted_registry") if isinstance(fl_res.get("extracted_registry"), dict) else {}
            my_id = str(DEVICE_ID or "").strip().upper()
            skip_claimed = {}
            fresh_cids = []
            for it in items_list:
                cid = str(it.get("cid") or "").strip() if isinstance(it, dict) else str(it or "").strip()
                ord_no = str(it.get("order_no") or "").strip() if isinstance(it, dict) else ""
                if not cid:
                    continue
                hit = reg.get(f"S2:ID:{cid}") or (reg.get(f"S2:ORDER:{ord_no}") if ord_no else None)
                if isinstance(hit, dict) and str(hit.get("device_id") or "").strip().upper() not in ("", my_id):
                    skip_claimed[cid] = {
                        "by_device": str(hit.get("device_id") or ""),
                        "by_label": str(hit.get("teammate_name") or hit.get("device_id") or "Other Laptop"),
                        "reason": "processed_in_fleet_registry",
                    }
                else:
                    fresh_cids.append(cid)
            return {
                "ok": True,
                "fallback": True,
                "checked_count": len(items_list),
                "skipped_enriched_count": 0,
                "skipped_claimed_count": len(skip_claimed),
                "skipped_total": len(skip_claimed),
                "claimed_count": 0,
                "skip_enriched": {},
                "skip_claimed": skip_claimed,
                "fresh_cids": fresh_cids,
            }
    except Exception:
        pass
    return {"ok": False, "error": str((res or {}).get("error") or "Fleet pre-check failed.")}

def release_cloud_s2_claims(cids=None):
    with state_lock:
        held = list(cids) if cids is not None else list(state.get("cloud_claim_cids") or [])
        if cids is None:
            state["cloud_claim_cids"] = []
            state["cloud_claim_token"] = ""
    if not held:
        return
    def _w():
        try:
            cfg = _load_telemetry_config()
            cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
            if cloud_url.startswith(("http://", "https://")):
                _post_json_safe(
                    cloud_url,
                    {
                        "action": "s2_cloud_release",
                        "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
                        "device_id": DEVICE_ID,
                        "hwid": DEVICE_ID,
                        "cids": held,
                    },
                    timeout=15.0,
                    log_errors=False,
                )
        except Exception:
            pass
    threading.Thread(target=_w, daemon=True).start()

def _finalize_s2_run_excel(df, source_filenames, total_target, temp_filepath="", session_code=""):
    """Write the run's final S2 output (Owner -> Desktop/ETrust_Extracted_Excel; Teammate -> encrypted Vault + Admin Team Vault), push to Master Sheet, and update latest state."""
    en_df = _extract_enriched_rows_df(df)
    if temp_filepath and os.path.basename(temp_filepath).startswith("S2_running_") and os.path.isfile(temp_filepath):
        try:
            os.remove(temp_filepath)
        except Exception:
            pass
    if session_code:
        _vault_cleanup_s2_running_checkpoint(session_code)
    if len(en_df) == 0:
        return "", "", 0
    target_n = max(len(en_df), int(total_target or 0))
    desired_name = build_s2_output_filename(source_filenames, len(en_df), target_n)
    fn_clean = os.path.basename(desired_name)
    inf_date, inf_batch = _infer_date_batch_from_filename(fn_clean)
    if not inf_batch and source_filenames:
        _, inf_batch = _infer_date_batch_from_filename(source_filenames[0])
    batch_label = inf_batch or os.path.splitext(fn_clean)[0]
    date_str = inf_date or datetime.now().strftime("%Y-%m-%d")
    who_name = _infer_owner_from_filename(fn_clean) or _resolve_first_name()

    if _is_owner_laptop():
        final_path = _unique_s2_filepath(desired_name)
        final_name = os.path.basename(final_path)
        tmp_p = final_path + ".tmp.xlsx"
        save_enriched_excel(en_df, tmp_p)
        os.replace(tmp_p, final_path)
        with state_lock:
            state["latest_df"] = en_df.copy()
            state["latest_output_file"] = final_path
        _push_s2_batch_to_master_sheet(en_df, final_name, source_filenames=source_filenames)
        return final_path, final_name, len(en_df)
    else:
        vid, enc_fp = _vault_finalize_teammate_s2_batch(fn_clean, en_df, batch_label, date_str, who_name, session_code=session_code)
        with state_lock:
            state["latest_df"] = en_df.copy()
            state["latest_output_file"] = enc_fp
        rows_payload = _s2_df_to_rows_payload(en_df)
        def _bg_push_tm():
            try:
                if _push_s2_rows_payload_sync(rows_payload, batch_label, date_str, who_name, fn_clean):
                    _vault_mark_flag(vid, gsheet_synced=True)
            except Exception:
                pass
        threading.Thread(target=_bg_push_tm, daemon=True).start()
        add_log(f"🔒 Secured S2 batch in encrypted vault ({vid}) & syncing to Master Sheet + Admin Vault.")
        return enc_fp, fn_clean, len(en_df)

def _infer_owner_from_filename(filename):
    fn = os.path.basename(str(filename or ""))
    m_v14 = re.match(r"^(?:S1|S2)_Batch\d+(?:[-+]\d+)*_\d{4}-\d{2}-\d{2}_([A-Za-z][A-Za-z0-9]*)_(?:\d+of)?\d+rows(?:_Partial)?\.xlsx$", fn, flags=re.IGNORECASE)
    if m_v14:
        return m_v14.group(1)
    m = re.match(r"^(?:S1_\d{4}-\d{2}-\d{2}_)?Batch\d+_([A-Za-z][A-Za-z0-9]*)_\d+rows\.xlsx$", fn, flags=re.IGNORECASE)
    return m.group(1) if m else ""

def _load_s1_rows_disk_cache():
    if not os.path.isfile(S1_ROWS_CACHE_FILE):
        return
    try:
        with open(S1_ROWS_CACHE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if not isinstance(raw, dict):
            return
        with _s1_cache_lock:
            for fp, entry in raw.items():
                if isinstance(entry, dict) and isinstance(entry.get("rows"), list):
                    _s1_rows_cache[fp] = (
                        float(entry.get("mtime") or 0.0),
                        int(entry.get("size") or -1),
                        entry["rows"],
                    )
    except Exception:
        pass

def _flush_s1_rows_disk_cache():
    try:
        with _s1_cache_lock:
            if not _s1_cache_dirty[0]:
                return
            snap = {
                fp: {"mtime": mt, "size": sz, "rows": rows}
                for fp, (mt, sz, rows) in _s1_rows_cache.items()
            }
            _s1_cache_dirty[0] = False
        tmp = S1_ROWS_CACHE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(snap, f, separators=(",", ":"), ensure_ascii=False)
        os.replace(tmp, S1_ROWS_CACHE_FILE)
    except Exception:
        pass

def _schedule_s1_cache_flush():
    with _s1_cache_lock:
        _s1_cache_dirty[0] = True
        if _s1_cache_flush_scheduled[0]:
            return
        _s1_cache_flush_scheduled[0] = True
    def _delayed_flush():
        time.sleep(1.5)
        with _s1_cache_lock:
            _s1_cache_flush_scheduled[0] = False
        _flush_s1_rows_disk_cache()
    threading.Thread(target=_delayed_flush, daemon=True).start()

def _parse_s1_excel_fast(filepath):
    """Fast header-aware openpyxl read_only parser matching ensure_seven_columns() (5-10x faster than pandas)."""
    fn = os.path.basename(filepath)
    inf_date, inf_batch = _infer_date_batch_from_filename(fn)
    rows_out = []
    try:
        import openpyxl
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        try:
            ws = wb.active
            it = ws.iter_rows(values_only=True)
            header_row = next(it, None)
            if not header_row:
                return []
            cols = [str(c).strip() if c is not None else "" for c in header_row]
            lower_map = {}
            for i, c in enumerate(cols):
                lc = c.lower()
                if lc and lc not in lower_map:
                    lower_map[lc] = i
            non_meta_idxs = [i for i, c in enumerate(cols) if c.lower() not in ("date", "batch")]
            c0 = non_meta_idxs[0] if len(non_meta_idxs) > 0 else -1
            c1 = non_meta_idxs[1] if len(non_meta_idxs) > 1 else -1
            c2 = non_meta_idxs[2] if len(non_meta_idxs) > 2 else -1
            c3 = non_meta_idxs[3] if len(non_meta_idxs) > 3 else -1
            c4 = non_meta_idxs[4] if len(non_meta_idxs) > 4 else -1
            c_tel1 = lower_map["tel1"] if "tel1" in lower_map else (non_meta_idxs[5] if len(non_meta_idxs) > 5 else -1)
            c_tel2 = lower_map["tel2"] if "tel2" in lower_map else (non_meta_idxs[6] if len(non_meta_idxs) > 6 else -1)
            c_date = lower_map.get("date", -1)
            c_batch = lower_map.get("batch", -1)

            def _at(r_vals, idx):
                if idx < 0 or idx >= len(r_vals):
                    return ""
                return _clean_cell_str(r_vals[idx])

            for r_vals in it:
                if not r_vals:
                    continue
                cid = _at(r_vals, c0)
                ord_no = _at(r_vals, c1)
                cname = _at(r_vals, c2)
                nric = _normalize_malaysian_ic(_at(r_vals, c3))
                prod = _at(r_vals, c4)
                t1 = _at(r_vals, c_tel1)
                t2 = _at(r_vals, c_tel2)
                r_date = _at(r_vals, c_date) or inf_date
                r_batch = _at(r_vals, c_batch) or inf_batch
                rk = _make_record_key(cid, nric)
                if not rk or not nric:
                    continue
                rows_out.append({
                    "key": rk,
                    "customer_id": cid,
                    "order_no": ord_no,
                    "customer_name": cname,
                    "nric": nric,
                    "product": prod,
                    "date": r_date,
                    "batch": r_batch,
                    "has_phone": _has_enriched_phone(t1, t2),
                })
        finally:
            wb.close()
        return rows_out
    except Exception:
        pass

    # Fallback to pandas if workbook isn't standard openpyxl format
    try:
        df_tmp = pd.read_excel(filepath, dtype=str).fillna("")
        df_tmp = ensure_seven_columns(df_tmp, source_filename=fn)
        for row in df_tmp.itertuples(index=False):
            cid = _clean_cell_str(row[0])
            ord_no = _clean_cell_str(row[1])
            cname = _clean_cell_str(row[2])
            nric = _normalize_malaysian_ic(row[3])
            prod = _clean_cell_str(row[4])
            t1 = _clean_cell_str(row[5])
            t2 = _clean_cell_str(row[6])
            r_date = _clean_cell_str(row[7]) if len(row) > 7 else ""
            r_batch = _clean_cell_str(row[8]) if len(row) > 8 else ""
            rk = _make_record_key(cid, nric)
            if not rk or not nric:
                continue
            rows_out.append({
                "key": rk,
                "customer_id": cid,
                "order_no": ord_no,
                "customer_name": cname,
                "nric": nric,
                "product": prod,
                "date": r_date,
                "batch": r_batch,
                "has_phone": _has_enriched_phone(t1, t2),
            })
    except Exception:
        rows_out = []
    return rows_out

def _read_s1_file_rows_cached(filepath):
    try:
        st = os.stat(filepath)
        mtime = float(st.st_mtime)
        size = int(st.st_size)
    except Exception:
        return []
    with _s1_cache_lock:
        cached = _s1_rows_cache.get(filepath)
        if cached and cached[0] == mtime and cached[1] == size:
            return cached[2]
    rows_out = _parse_s1_excel_fast(filepath)
    with _s1_cache_lock:
        _s1_rows_cache[filepath] = (mtime, size, rows_out)
    _schedule_s1_cache_flush()
    return rows_out

def _warm_s1_caches_background():
    """Pre-load enrichment_state.json + s1_rows_cache.json into RAM and warm any new S1 files asynchronously."""
    try:
        _get_enriched_keys_fast()
        _load_s1_rows_disk_cache()
        for exp in list_s1_exports(limit=120):
            _read_s1_file_rows_cached(exp["path"])
        _flush_s1_rows_disk_cache()
    except Exception:
        pass
    finally:
        _s1_cache_ready[0] = True

def sync_fleet_enriched_sets_once(force=False):
    """Non-blocking privacy-preserving live Fleet sync for S2 UI (Owner + Teammates like ALEP).
    Sends ONLY this laptop's own local unenriched [cid, order_no] pairs to Relay v2.4.0 s2_fleet_enriched_sync
    so ALEP and Owner S2 UIs always reflect live fleet enrichments & duplicates in real time."""
    now_t = time.time()
    with _fleet_sync_lock:
        if _fleet_sync_in_flight[0]:
            return False
        if not force and (now_t - _fleet_sync_last_ts[0]) < 25.0:
            return False
        _fleet_sync_in_flight[0] = True
    try:
        cfg = _load_telemetry_config()
        cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
        if not cloud_url.startswith(("http://", "https://")):
            return False
        enriched_keys = _get_enriched_keys_fast()
        exports = list_s1_exports(limit=100)
        q_items = []
        seen_q = set()
        row_meta_by_cid = {}
        for exp in exports:
            rows = _read_s1_file_rows_cached(exp["path"])
            for r in rows:
                if r["has_phone"] or r["key"] in enriched_keys:
                    continue
                cid_s = str(r.get("customer_id") or "").strip()
                if not cid_s or cid_s in seen_q:
                    continue
                seen_q.add(cid_s)
                ord_s = str(r.get("order_no") or "").strip()
                q_items.append([cid_s, ord_s])
                if _is_owner_laptop():
                    row_meta_by_cid[cid_s] = (r, exp["filename"])
                if len(q_items) >= 9500:
                    break
            if len(q_items) >= 9500:
                break
        if not q_items:
            with _fleet_sync_lock:
                _fleet_sync_last_ts[0] = time.time()
            return True
        res = _post_json_safe(
            cloud_url,
            {
                "action": "s2_fleet_enriched_sync",
                "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
                "device_id": DEVICE_ID,
                "hwid": DEVICE_ID,
                "sheet_id": DEFAULT_MASTER_SHEET_ID,
                "items": q_items,
            },
            timeout=45.0,
            log_errors=False,
            retries=0,
        )
        if isinstance(res, dict) and res.get("ok"):
            en_list = set(str(x) for x in (res.get("enriched_cids") or []) if x)
            dp_list = set(str(x) for x in (res.get("dup_cids") or []) if x)
            cl_list = set(str(x) for x in (res.get("claimed_cids") or []) if x)
            with _fleet_sync_lock:
                _fleet_enriched_cids.update(en_list)
                _fleet_dup_cids.update(dp_list)
                _fleet_claimed_cids.clear()
                _fleet_claimed_cids.update(cl_list)
                _fleet_sync_last_ts[0] = time.time()
            # On Owner laptops, also absorb returned phones into local ledger so counts stay warm offline too
            phones_map = res.get("enriched_phones") if (_is_owner_laptop() and isinstance(res.get("enriched_phones"), dict)) else {}
            if phones_map:
                for pcid, pair in phones_map.items():
                    if not isinstance(pair, (list, tuple)) or len(pair) < 2:
                        continue
                    t1_f = _normalize_malaysian_phone(pair[0]) if _is_real_enriched_phone(pair[0]) else ""
                    t2_f = _normalize_malaysian_phone(pair[1]) if _is_real_enriched_phone(pair[1]) else ""
                    if _has_enriched_phone(t1_f, t2_f) and pcid in row_meta_by_cid:
                        rm, rfn = row_meta_by_cid[pcid]
                        mark_row_enriched(
                            rm["customer_id"], rm["order_no"], rm["customer_name"], rm["nric"], rm["product"],
                            t1_f, t2_f, source_file=rfn, row_date=rm.get("date", ""), row_batch=rm.get("batch", ""),
                        )
            return True
    except Exception:
        pass
    finally:
        with _fleet_sync_lock:
            _fleet_sync_in_flight[0] = False
    return False

def _fleet_enriched_sync_background_loop():
    """Keep local S2 remaining counts synced with the fleet on startup & periodically (non-blocking)."""
    for _ in range(30):
        if _s1_cache_ready[0]:
            break
        time.sleep(0.5)
    while True:
        try:
            with state_lock:
                running_now = bool(state.get("is_running"))
            if not running_now:
                sync_fleet_enriched_sets_once(force=True)
                time.sleep(45.0)
            else:
                time.sleep(15.0)
        except Exception:
            time.sleep(45.0)

def compute_enrichment_summary():
    """Unified Single Source of Truth formula across Owner & Teammate S2 UIs:
    Remaining = Total Unique Rows in Batch - Already Enriched (local OR ANY laptop in fleet) - Fleet Duplicates."""
    enriched_keys = _get_enriched_keys_fast()
    with _fleet_sync_lock:
        fl_en = set(_fleet_enriched_cids)
        fl_dup = set(_fleet_dup_cids)
        fl_sync_ts = float(_fleet_sync_last_ts[0])
    exports = list_s1_exports(limit=100)
    unique_unenriched = set()
    batches_out = []
    batches_with_un = 0
    for exp in exports:
        rows = _read_s1_file_rows_cached(exp["path"])
        seen_in_batch = set()
        tot_unique = 0
        en_cnt = 0
        dup_cnt = 0
        for r in rows:
            rk = r["key"]
            cid_s = str(r.get("customer_id") or "").strip()
            if rk in seen_in_batch:
                continue
            seen_in_batch.add(rk)
            tot_unique += 1
            if r["has_phone"] or (rk in enriched_keys) or (cid_s and cid_s in fl_en):
                en_cnt += 1
            elif cid_s and cid_s in fl_dup:
                dup_cnt += 1
            else:
                unique_unenriched.add(rk)
        un_cnt = max(0, tot_unique - en_cnt - dup_cnt)
        if un_cnt > 0:
            batches_with_un += 1
        if tot_unique == 0 or un_cnt == 0:
            st = "ENRICHED"
            badge = "🟢 ENRICHED (0 left)"
        elif (en_cnt + dup_cnt) == 0:
            st = "UNENRICHED"
            badge = f"🟠 {un_cnt} left"
        else:
            st = "PARTIAL"
            badge = f"🟡 {un_cnt} left ({en_cnt}/{tot_unique})"
        inf_d, inf_b = _infer_date_batch_from_filename(exp["filename"])
        item = dict(exp)
        item.update({
            "date": inf_d or str(exp.get("modified") or "")[:10],
            "batch_label": inf_b,
            "owner_hint": _infer_owner_from_filename(exp["filename"]),
            "total_rows": tot_unique,
            "enriched_rows": en_cnt,
            "fleet_dup_rows": dup_cnt,
            "unenriched_rows": un_cnt,
            "status": st,
            "badge": badge,
        })
        batches_out.append(item)
    return {
        "ok": True,
        "cache_ready": _s1_cache_ready[0],
        "fleet_synced": fl_sync_ts > 0,
        "fleet_synced_at": fl_sync_ts,
        "total_unenriched_rows": len(unique_unenriched),
        "batches_with_unenriched": batches_with_un,
        "total_enriched_rows": len(enriched_keys) + len(fl_en - enriched_keys),
        "batches": batches_out,
    }

def build_combined_unenriched_df(selected_paths=None):
    """Merge & deduplicate all UNENRICHED rows across selected_paths using the exact same unified fleet formula."""
    enriched_keys = _get_enriched_keys_fast()
    with _fleet_sync_lock:
        fl_en = set(_fleet_enriched_cids)
        fl_dup = set(_fleet_dup_cids)

    chosen = []
    if selected_paths:
        # Fast direct resolution: never scan unrelated .xlsx files on disk!
        seen_real = set()
        for raw_p in selected_paths:
            cand = str(raw_p or "").strip()
            if not cand:
                continue
            resolved = ""
            if _is_allowed_s1_path(cand):
                resolved = os.path.realpath(cand)
            else:
                bn = os.path.basename(cand)
                for folder in (EXTRACTED_EXCEL_DIR, S1_EXCEL_DIR, DESKTOP_DIR):
                    probe = os.path.join(folder, bn)
                    if _is_allowed_s1_path(probe):
                        resolved = os.path.realpath(probe)
                        break
            if resolved and resolved not in seen_real:
                seen_real.add(resolved)
                chosen.append({"filename": os.path.basename(resolved), "path": resolved})
    else:
        chosen = list_s1_exports(limit=100)

    cols9 = ["Customer ID", "Order Number", "Customer Name", "NRIC", "Product", "TEL1", "TEL2", "Date", "Batch"]
    seen_keys = set()
    merged_rows = []
    matched_files = []
    for exp in chosen:
        rows = _read_s1_file_rows_cached(exp["path"])
        added_here = 0
        for r in rows:
            cid_s = str(r.get("customer_id") or "").strip()
            if r["has_phone"] or r["key"] in enriched_keys or r["key"] in seen_keys or (cid_s and (cid_s in fl_en or cid_s in fl_dup)):
                continue
            seen_keys.add(r["key"])
            merged_rows.append([
                r["customer_id"],
                r["order_no"],
                r["customer_name"],
                r["nric"],
                r["product"],
                "",
                "",
                r.get("date", ""),
                r.get("batch", ""),
            ])
            added_here += 1
        if added_here > 0:
            matched_files.append(exp["filename"])

    df_out = pd.DataFrame(merged_rows, columns=cols9)
    return df_out, matched_files

def _count_excel_rows_readonly(filepath):
    df_tmp = pd.read_excel(filepath, dtype=str).fillna("")
    df_tmp = ensure_seven_columns(df_tmp, source_filename=os.path.basename(filepath))
    enriched_keys = _get_enriched_keys_fast()
    total_rows = len(df_tmp)
    pending_rows = 0
    for _, row in df_tmp.iterrows():
        t1 = str(row.iloc[5]).strip()
        t2 = str(row.iloc[6]).strip()
        if _has_enriched_phone(t1, t2):
            continue
        cid_k = _make_record_key(row.iloc[0], row.iloc[3])
        if cid_k and cid_k in enriched_keys:
            continue
        nric_val = str(row.iloc[3]).strip()
        if nric_val and nric_val.lower() != "nan":
            pending_rows += 1
    return total_rows, pending_rows, total_rows - pending_rows

def open_path_os(path):
    try:
        if not path or not os.path.exists(path):
            return False
        if sys.platform == "darwin":
            subprocess.Popen(["open", path])
        elif sys.platform.startswith("win"):
            os.startfile(path)
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except Exception:
        return False

def get_device_id():
    try:
        if sys.platform == "darwin":
            out = subprocess.check_output(
                ["/usr/sbin/ioreg", "-rd1", "-c", "IOPlatformExpertDevice"],
                text=True,
                stderr=subprocess.DEVNULL,
            )
            m = re.search(r'"IOPlatformUUID"\s*=\s*"([^"]+)"', out)
            if m and m.group(1).strip():
                return hashlib.sha256(m.group(1).strip().encode()).hexdigest()[:8].upper()
        elif sys.platform.startswith("win"):
            import winreg
            access = winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0, access) as k:
                mguid, _ = winreg.QueryValueEx(k, "MachineGuid")
                if mguid and str(mguid).strip():
                    return hashlib.sha256(str(mguid).strip().encode()).hexdigest()[:8].upper()
            try:
                out = subprocess.check_output(
                    ["wmic", "csproduct", "get", "uuid"],
                    text=True,
                    stderr=subprocess.DEVNULL,
                    creationflags=0x08000000,
                )
                lines = [ln.strip() for ln in out.splitlines() if ln.strip() and "uuid" not in ln.lower()]
                if lines:
                    return hashlib.sha256(lines[0].encode()).hexdigest()[:8].upper()
            except Exception:
                pass
    except Exception:
        pass
    node = str(uuid.getnode())
    return hashlib.sha256(node.encode()).hexdigest()[:8].upper()

DEVICE_ID = get_device_id()

def compute_s2_signature(device_id, duration_token, expiry_ymd):
    canonical_payload = f"{APP_CODE}|{device_id}|{duration_token}|{expiry_ymd}".encode("utf-8")
    digest = hmac.new(MASTER_SECRET + b"::" + S2_APP_SALT, canonical_payload, hashlib.sha256).hexdigest().upper()
    return digest[:8]

def verify_license(code_str=None, device_id=None):
    active_device_id = (device_id or DEVICE_ID or "").strip().upper()
    is_owner = active_device_id in OWNER_WHITELIST

    if code_str is None and is_owner:
        return {
            "valid": True,
            "status": "Lifetime (Unlimited)",
            "days_left": 99999,
            "code": "LIFETIME-OWNER-MASTER",
            "device_id": active_device_id,
            "is_owner": True,
            "expiry": "Never",
        }

    if code_str is None and os.path.exists(LICENSE_FILE):
        try:
            with open(LICENSE_FILE, "r", encoding="utf-8") as f:
                code_str = f.read().strip()
        except Exception:
            code_str = ""

    raw_code = (code_str or "").strip().upper()
    if not raw_code:
        return {
            "valid": False,
            "status": "No Active Subscription Key",
            "days_left": 0,
            "code": "",
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if is_owner and raw_code == "LIFETIME-OWNER-MASTER":
        return {
            "valid": True,
            "status": "Lifetime (Unlimited)",
            "days_left": 99999,
            "code": "LIFETIME-OWNER-MASTER",
            "device_id": active_device_id,
            "is_owner": True,
            "expiry": "Never",
        }

    parts = raw_code.split("-")
    if len(parts) != 6 or parts[0] != "ET":
        return {
            "valid": False,
            "status": "Invalid Key Format (Expected ET-S2-...)",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    _, app_code, key_dev_id, duration_segment, expiry_ymd, sig = parts

    if app_code != APP_CODE:
        return {
            "valid": False,
            "status": f"Wrong App Key (Key is for {app_code}, not {APP_CODE})",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if len(key_dev_id) != 8 or any(c not in "0123456789ABCDEF" for c in key_dev_id):
        return {
            "valid": False,
            "status": "Invalid Device ID in Key",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if key_dev_id != active_device_id:
        return {
            "valid": False,
            "status": f"Key Locked to Another Device ({key_dev_id})",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if duration_segment == "LIFETIME" or expiry_ymd == "99999999":
        return {
            "valid": False,
            "status": "Lifetime Keys Not Accepted (1–30 Day Keys Only)",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if not duration_segment.endswith("D") or not duration_segment[:-1].isdigit():
        return {
            "valid": False,
            "status": "Invalid Duration Segment",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    days_int = int(duration_segment[:-1])
    if days_int < 1 or days_int > 30:
        return {
            "valid": False,
            "status": "Invalid Duration (Strictly 1–30 Days Only)",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if len(expiry_ymd) != 8 or not expiry_ymd.isdigit():
        return {
            "valid": False,
            "status": "Invalid Expiry Date Format",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    try:
        exp_date = datetime.strptime(expiry_ymd, "%Y%m%d").date()
    except ValueError:
        return {
            "valid": False,
            "status": "Invalid Expiry Calendar Date",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    if len(sig) != 8 or any(c not in "0123456789ABCDEF" for c in sig):
        return {
            "valid": False,
            "status": "Invalid Key Signature",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    expected_sig = compute_s2_signature(key_dev_id, str(days_int), expiry_ymd)
    if not hmac.compare_digest(sig, expected_sig):
        return {
            "valid": False,
            "status": "Invalid or Tampered License Signature",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": "",
        }

    today_utc = datetime.now(timezone.utc).date()
    days_left = (exp_date - today_utc).days
    exp_str = exp_date.strftime("%Y-%m-%d")
    if days_left < 0:
        return {
            "valid": False,
            "status": f"License Expired ({exp_str})",
            "days_left": 0,
            "code": raw_code,
            "device_id": active_device_id,
            "is_owner": is_owner,
            "expiry": exp_str,
        }

    status_txt = f"Active (Expires Today · {exp_str})" if days_left == 0 else f"Active ({days_left}d left · Exp {exp_str})"
    return {
        "valid": True,
        "status": status_txt,
        "days_left": days_left,
        "code": raw_code,
        "device_id": active_device_id,
        "is_owner": is_owner,
        "expiry": exp_str,
    }

def _infer_date_batch_from_filename(filename):
    fn = os.path.basename(str(filename or ""))
    d_val = ""
    b_val = ""
    m_iso = re.search(r"(\d{4}-\d{2}-\d{2})", fn)
    if m_iso:
        d_val = m_iso.group(1)
    else:
        m_ymd = re.search(r"(\d{8})", fn)
        if m_ymd:
            raw8 = m_ymd.group(1)
            d_val = f"{raw8[:4]}-{raw8[4:6]}-{raw8[6:8]}"
    m_bat = re.search(r"(Batch\d+)", fn, flags=re.IGNORECASE)
    if m_bat:
        b_val = "Batch" + re.sub(r"[^0-9]", "", m_bat.group(1))
    else:
        m_s1 = re.search(r"S1_(\d+)_", fn)
        if m_s1:
            b_val = f"S1_{m_s1.group(1)}"
    return d_val, b_val

def ensure_seven_columns(df, source_filename=""):
    """Normalize any S1 (5/7/8-col with Date/Batch/Extractor), S2 (7-col), or Master (9/10-col) DataFrame
    into the canonical 10-column Master schema:
    [Customer ID, Order Number, Customer Name, NRIC, Product, TEL1, TEL2, Date, Batch, Extractor] (+ any trailing cols).
    Never mistakes S1's Date/Batch/Extractor columns for TEL1/TEL2!
    """
    df = df.copy()
    cols = [str(c).strip() for c in df.columns]
    df.columns = cols
    lower_map = {c.lower(): c for c in cols}
    inf_date, inf_batch = _infer_date_batch_from_filename(source_filename)
    inf_ext = _infer_owner_from_filename(source_filename) or _resolve_first_name()

    # Extract Date, Batch & Extractor by header name if present
    date_col = lower_map.get("date") or lower_map.get("tarikh")
    batch_col = lower_map.get("batch number") or lower_map.get("batch") or lower_map.get("nombor batch")
    ext_col = lower_map.get("extractor")
    date_series = df[date_col].astype(str) if date_col else pd.Series([""] * len(df), index=df.index)
    batch_series = df[batch_col].astype(str) if batch_col else pd.Series([""] * len(df), index=df.index)
    ext_series = df[ext_col].astype(str) if ext_col else pd.Series([""] * len(df), index=df.index)

    # Identify core base columns excluding Date/Batch Number/Extractor
    non_meta_cols = [c for c in cols if c.lower() not in ("date", "tarikh", "batch", "batch number", "nombor batch", "extractor")]
    base_names = ["Customer ID", "Order Number", "Customer Name", "NRIC", "Product", "TEL1", "TEL2"]
    out = pd.DataFrame(index=df.index)

    # First 5 columns (A-E)
    for i in range(5):
        if i < len(non_meta_cols):
            out[base_names[i]] = df[non_meta_cols[i]].astype(str)
        else:
            out[base_names[i]] = ""

    # Cols F & G: TEL1 & TEL2 (header-aware across legacy & standardized 7-col headers)
    tel1_key = next((k for k in ("telephone 1", "tel1", "tel 1", "phone 1") if k in lower_map), None)
    tel2_key = next((k for k in ("telephone 2", "tel2", "tel 2", "phone 2") if k in lower_map), None)
    if tel1_key:
        out["TEL1"] = df[lower_map[tel1_key]].astype(str)
    elif len(non_meta_cols) > 5:
        out["TEL1"] = df[non_meta_cols[5]].astype(str)
    else:
        out["TEL1"] = ""

    if tel2_key:
        out["TEL2"] = df[lower_map[tel2_key]].astype(str)
    elif len(non_meta_cols) > 6:
        out["TEL2"] = df[non_meta_cols[6]].astype(str)
    else:
        out["TEL2"] = ""

    # Cols H, I & J: Date, Batch & Extractor
    date_clean = date_series.fillna("").replace({"nan": "", "None": ""}).str.strip()
    batch_clean = batch_series.fillna("").replace({"nan": "", "None": ""}).str.strip()
    ext_clean = ext_series.fillna("").replace({"nan": "", "None": ""}).str.strip()
    if inf_date:
        date_clean = date_clean.where(date_clean != "", inf_date)
    if inf_batch:
        batch_clean = batch_clean.where(batch_clean != "", inf_batch)
    if inf_ext:
        ext_clean = ext_clean.where(ext_clean != "", inf_ext)
    out["Date"] = date_clean
    out["Batch"] = batch_clean
    out["Extractor"] = ext_clean

    # Preserve any extra trailing columns beyond the 7 core + Date/Batch/Extractor
    used_lower = {c.lower() for c in non_meta_cols[:7]} | {"date", "batch", "extractor", "tel1", "tel2"}
    for c in cols:
        if c.lower() not in used_lower and c not in out.columns:
            out[c] = df[c].astype(str)

    return out.fillna("")

def play_ding():
    try:
        wav_path = _resource_path("oven_ding.wav")
        if os.path.exists(wav_path):
            if sys.platform == "darwin":
                subprocess.Popen(["afplay", wav_path])
            elif sys.platform == "win32":
                import winsound
                winsound.PlaySound(wav_path, winsound.SND_FILENAME | winsound.SND_ASYNC)
    except Exception:
        pass

def play_alert_bell(sound="Glass"):
    """Ring a loud macOS system bell (Glass.aiff / Sosumi.aiff) with cross-platform fallback."""
    try:
        if sys.platform == "darwin":
            preferred = f"/System/Library/Sounds/{sound}.aiff"
            fallback = "/System/Library/Sounds/Sosumi.aiff" if sound == "Glass" else "/System/Library/Sounds/Glass.aiff"
            sound_file = preferred if os.path.exists(preferred) else (fallback if os.path.exists(fallback) else "")
            if sound_file:
                subprocess.Popen(["afplay", sound_file])
                return
            play_ding()
        elif sys.platform == "win32":
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        else:
            play_ding()
    except Exception:
        play_ding()

def _normalize_malaysian_ic(val):
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    if s.startswith("'"):
        s = s[1:].strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    if re.search(r"[A-Za-z]", s):
        return s
    digits = re.sub(r"[^0-9]", "", s)
    if not digits:
        return s
    if 9 <= len(digits) <= 11:
        return digits.zfill(12)
    return digits if len(digits) == 12 else s

def _normalize_malaysian_phone(val):
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    if s.startswith("'"):
        s = s[1:].strip()
    if s.upper() == "NEW_CUSTOMER":
        return "NEW_CUSTOMER"
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    if re.search(r"[A-Za-z]", s):
        return s
    digits = re.sub(r"[^0-9]", "", s)
    if not digits:
        return s
    if digits.startswith("60") and 10 <= len(digits) <= 13:
        return "0" + digits[2:]
    if digits.startswith("0"):
        return digits
    if len(digits) in (9, 10) and digits[0] == "1":
        return "0" + digits
    if len(digits) in (8, 9, 10) and digits[0] in ("3", "4", "5", "6", "7", "8", "9"):
        return "0" + digits
    return digits

S2_STD_HEADERS = [
    "CUSTOMER ID",
    "ORDER NUMBER",
    "CUSTOMER NAME",
    "CUSTOMER IC",
    "PRODUCT",
    "TELEPHONE 1",
    "TELEPHONE 2",
]

def save_enriched_excel(df, filepath):
    """Write standardized 7-column A:G Plain Text (@) Excel workbook (Calibri 11, Center/Middle, All Borders)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Side, Font

    df = ensure_seven_columns(df.copy())
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    thin_side = Side(border_style="thin", color="000000")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_font = Font(name="Calibri", size=11, bold=True)
    cell_font = Font(name="Calibri", size=11, bold=False)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.append(S2_STD_HEADERS)
    for col_idx in range(1, 8):
        c = ws.cell(row=1, column=col_idx)
        c.data_type = "s"
        c.number_format = "@"
        c.font = header_font
        c.alignment = center_align
        c.border = cell_border

    for r_offset, row_vals in enumerate(df.itertuples(index=False), start=2):
        for col_idx in range(1, 8):
            raw_val = row_vals[col_idx - 1] if (col_idx - 1) < len(row_vals) else ""
            val = "" if raw_val is None else str(raw_val).strip()
            if val.lower() in ("nan", "none"):
                val = ""
            if val.startswith("'"):
                val = val[1:].strip()
            if col_idx in (1, 2) and re.fullmatch(r"\d+\.0+", val):
                val = val.split(".", 1)[0]
            elif col_idx == 4 and val:
                val = _normalize_malaysian_ic(val)
            elif col_idx in (6, 7) and val:
                val = _normalize_malaysian_phone(val)

            cell = ws.cell(row=r_offset, column=col_idx, value=val)
            cell.data_type = "s"
            cell.number_format = "@"
            cell.font = cell_font
            cell.alignment = center_align
            cell.border = cell_border

    col_widths = {1: 15, 2: 15, 3: 30, 4: 18, 5: 34, 6: 18, 7: 18}
    for col_idx, width in col_widths.items():
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = width

    wb.save(filepath)

def _is_el_displayed_js():
    return """
    const isDisplayed = (el) => {
        if (!el) return false;
        const st = window.getComputedStyle(el);
        if (st.display === "none" || st.visibility === "hidden" || parseFloat(st.opacity || "1") === 0) return false;
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
    };
    """

def _iter_all_frames_recursive(page):
    """Recursively collect top document frame + every nested child iframe (depth-first) across all open pages."""
    if page is None:
        return []
    frames_out = []
    seen = set()

    def _walk(fr):
        if fr is None or id(fr) in seen:
            return
        try:
            if fr.is_detached():
                return
        except Exception:
            pass
        seen.add(id(fr))
        frames_out.append(fr)
        try:
            for ch in list(fr.child_frames):
                _walk(ch)
        except Exception:
            pass

    pages_to_scan = [page]
    try:
        ctx = getattr(page, "context", None)
        if ctx is not None:
            for pg in list(ctx.pages):
                if pg is not page:
                    pages_to_scan.append(pg)
    except Exception:
        pass

    for pg in pages_to_scan:
        try:
            _walk(pg.main_frame)
        except Exception:
            pass
        try:
            for f in list(pg.frames):
                _walk(f)
        except Exception:
            pass
    return frames_out

def has_visible_item(page, label_text, sidebar_only=False):
    for f in _iter_all_frames_recursive(page):
        try:
            found = f.evaluate("""
            ([target, sidebarOnly]) => {
                """ + _is_el_displayed_js() + """
                const normTarget = target.trim().toLowerCase();
                const els = Array.from(document.querySelectorAll('a, button, span, li, p, div'));
                for (const el of els) {
                    if (!isDisplayed(el)) continue;
                    const rect = el.getBoundingClientRect();
                    if (rect.height > 70) continue;
                    if (sidebarOnly && rect.left > 320 && !el.closest('.lnb, .sidebar, .menu, #leftMenu, [class*="menu" i]')) continue;
                    const clean = (el.innerText || el.textContent || '').replace(/[•·>▸▹]/g, '').replace(/\\s+/g, ' ').trim().toLowerCase();
                    if (clean === normTarget) return true;
                }
                return false;
            }
            """, [label_text, sidebar_only])
            if found:
                return True
        except Exception:
            pass
    return False

def single_physical_click(page, label_text, sidebar_only=False):
    for f in _iter_all_frames_recursive(page):
        try:
            marked = f.evaluate("""
            ([target, sidebarOnly]) => {
                document.querySelectorAll('[data-enricher-target]').forEach(e => e.removeAttribute('data-enricher-target'));
                """ + _is_el_displayed_js() + """
                const normTarget = target.trim().toLowerCase();
                const candidates = [];
                const els = Array.from(document.querySelectorAll('a, button, span, li, div'));
                for (const el of els) {
                    if (!isDisplayed(el)) continue;
                    const rect = el.getBoundingClientRect();
                    if (rect.height > 70) continue;
                    if (sidebarOnly && rect.left > 320 && !el.closest('.lnb, .sidebar, .menu, #leftMenu, [class*="menu" i]')) continue;
                    const clean = (el.innerText || el.textContent || '').replace(/[•·>▸▹]/g, '').replace(/\\s+/g, ' ').trim().toLowerCase();
                    if (clean === normTarget) {
                        const targetEl = (el.tagName === 'SPAN' && el.closest('a, button, li')) ? el.closest('a, button, li') : el;
                        let priority = (targetEl.tagName === 'A' || targetEl.tagName === 'BUTTON') ? 0 : 1;
                        candidates.push({ el: targetEl, priority, area: rect.width * rect.height });
                    }
                }
                if (!candidates.length) return false;
                candidates.sort((a, b) => (a.priority - b.priority) || (a.area - b.area));
                const best = candidates[0].el;
                best.scrollIntoView({ block: 'center', inline: 'center', behavior: 'instant' });
                best.setAttribute('data-enricher-target', 'true');
                return true;
            }
            """, [label_text, sidebar_only])
            if marked:
                loc = f.locator("[data-enricher-target='true']").first
                if loc.count() > 0:
                    try:
                        loc.scroll_into_view_if_needed(timeout=1500)
                        loc.click(timeout=2000, force=True)
                    except Exception:
                        f.evaluate("() => { const el = document.querySelector('[data-enricher-target=\"true\"]'); if (el) el.click(); }")
                    return True
        except Exception:
            pass
    return False

def _is_ignorable_etrust_helper_text(raw_text):
    """Filter static eTrust search-box helper hints (e.g. \"No contain '-','_','/',space\") that are NOT errors/blocks."""
    s = re.sub(r"\s+", " ", str(raw_text or "")).strip().lower()
    if not s:
        return True
    if "no contain" in s or "not contain" in s:
        if any(tok in s for tok in ("'-'", "'_'", "'/'", "space", "symbol", "special", "hyphen", "dash")):
            return True
    if re.search(r"(?:no|not)\s*contain\s*['\"`\-_,/\s]+space", s):
        return True
    return False

def _clean_screen_text(raw_text, max_len=220):
    """Normalize captured DOM/modal/dialog text into a crisp single-line diagnostic string."""
    s = str(raw_text or "").replace("\r", "\n")
    parts = []
    seen = set()
    for ln in s.split("\n"):
        t = re.sub(r"\s+", " ", ln).strip()
        if not t:
            continue
        tu = t.upper()
        if tu in ("OK", "CANCEL", "CLOSE", "X", "×", "✕", "✖", "YES", "NO", "CONFIRM"):
            continue
        if _is_ignorable_etrust_helper_text(t):
            continue
        if t.lower() in seen:
            continue
        seen.add(t.lower())
        parts.append(t)
    joined = " — ".join(parts)
    joined = re.sub(r"\s+", " ", joined).strip()
    if _is_ignorable_etrust_helper_text(joined):
        return ""
    if len(joined) > max_len:
        joined = joined[: max_len - 1].rstrip() + "…"
    return joined

def _dismiss_etrust_modal_once(page, allow_new_cancel=True):
    """
    Strict Recursive All-Frame 'OK' Modal Sweeper across top document + every nested iframe.
    Detects ANY visible E-Trust alert/message/dialog overlay (e.g. 'Message' -> 'Goverment Customer',
    'Government Customer', 'Pre-Order Summary', '18 years old', 'Alert', 'Ajax Error', 'Existing Customer')
    while strictly preserving legitimate working S2 forms (NRIC Entry, Customer Contact grid,
    full Customer Detail window, MFA).
    STRICT SAFETY RULE: Captures clean title + body text BEFORE clicking ONLY a visible 'OK'/'Ok'
    button inside the pop-up alert modal (or 'Cancel' strictly for 'New Customer'/'Create a Customer'
    confirm popups). NEVER clicks 'Confirm', 'Close', 'CLOSE | TUTUP', or 'X'.
    Waits ~0.3s+ until the overlay clears so extraction continues cleanly without incrementing skips.
    """
    best_frame = None
    best_info = None

    for f in _iter_all_frames_recursive(page):
        try:
            info = f.evaluate("""
            (allowNewCancel) => {
                document.querySelectorAll('[data-s2-active-modal]').forEach(e => e.removeAttribute('data-s2-active-modal'));
                document.querySelectorAll('[data-s2-popup-btn]').forEach(e => e.removeAttribute('data-s2-popup-btn'));
                """ + _is_el_displayed_js() + """
                const getZ = (el) => {
                    let cur = el, best = 0;
                    while (cur && cur !== document.body && cur !== document.documentElement) {
                        const st = window.getComputedStyle(cur);
                        const zi = parseInt(st.zIndex, 10);
                        if (!isNaN(zi) && zi > best) best = zi;
                        cur = cur.parentElement;
                    }
                    return best;
                };
                const isBackdropOnly = (el) => {
                    const cls = String(el.className || '').toLowerCase();
                    const id = String(el.id || '').toLowerCase();
                    const txt = (el.innerText || '').trim();
                    return !txt && (cls.includes('backdrop') || cls.includes('overlay') || cls.includes('dim') || id.includes('dim'));
                };
                const isWorkingShell = (el) => {
                    const id = String(el.id || '').toLowerCase();
                    if (id === 'checkmfapop' || id.includes('mfa')) return true;
                    const txt = (el.innerText || '');
                    const low = txt.toLowerCase();
                    if (low.includes('authenticator') || low.includes('verification code')) return true;
                    // Exclude legitimate Customer Contact table modal
                    if (txt.includes('Customer Contact') && txt.includes('Tel (Mobile)') && el.querySelector('table, .aui-grid')) return true;
                    // Exclude legitimate full Customer Detail / eKey-in form window
                    const hasDetailBtns = Array.from(el.querySelectorAll('a, button, span')).some(b => {
                        if (!isDisplayed(b)) return false;
                        const bt = (b.innerText || '').replace(/\\s+/g, ' ').trim().toUpperCase();
                        return bt === 'SELECT ANOTHER CONTACT' || bt === 'SELECT EXISTING CONTACT' || (bt.includes('CLOSE') && bt.includes('TUTUP'));
                    });
                    if (hasDetailBtns) return true;
                    // Exclude legitimate NRIC Entry form popup (has editable NRIC/Company No input + Confirm button)
                    if (txt.includes('NRIC/Company No')) {
                        const hasConfirm = Array.from(el.querySelectorAll('a, button, span')).some(b => isDisplayed(b) && (b.innerText || '').trim() === 'Confirm');
                        const hasEditInp = Boolean(el.querySelector('input:not([type="hidden"]):not([disabled]):not([readonly])'));
                        if (hasConfirm && hasEditInp) return true;
                    }
                    return false;
                };
                const extractModalText = (box) => {
                    let title = '';
                    const titleEl = box.querySelector('header h1, header h2, header h3, .pop_header h1, .pop_header h2, .pop_header, .ui-dialog-title, .modal-title, .pop_tit, .title, .tit, .msg_title, h1, h2, h3');
                    if (titleEl && isDisplayed(titleEl)) {
                        title = (titleEl.innerText || titleEl.textContent || '')
                            .replace(/\\b(close|ok|cancel)\\b/ig, '')
                            .replace(/[×✕✖]/g, '')
                            .replace(/\\s+/g, ' ')
                            .trim();
                    }
                    const lines = [];
                    const rawLines = (box.innerText || '').split(/\\r?\\n/);
                    for (const rl of rawLines) {
                        const t = rl.replace(/\\s+/g, ' ').trim();
                        if (!t) continue;
                        const tu = t.toUpperCase();
                        if (['OK', 'CANCEL', 'CLOSE', 'X', '×', '✕', '✖', 'YES', 'NO', 'CONFIRM'].includes(tu)) continue;
                        if (title && t.toLowerCase() === title.toLowerCase()) continue;
                        lines.push(t);
                    }
                    const body = lines.join(' — ');
                    if (title && body) return (body.toLowerCase().startsWith(title.toLowerCase())) ? body : (title + ': ' + body);
                    return title || body || '';
                };
                const findSafeModalBtn = (box, modalText) => {
                    const low = (modalText || '').toLowerCase();
                    const clickables = Array.from(box.querySelectorAll('a, button, span, input[type="button"], input[type="submit"], p, li'));
                    let okBtn = null;
                    let cancelBtn = null;

                    for (const el of clickables) {
                        if (!isDisplayed(el)) continue;
                        const r = el.getBoundingClientRect();
                        if (r.width <= 2 || r.height <= 2 || r.width > 260 || r.height > 90) continue;
                        const bt = (el.innerText || el.value || el.textContent || '').replace(/\\s+/g, ' ').trim().toUpperCase();
                        // STRICT SAFETY: ONLY match exact 'OK' (or exact 'CANCEL' for New Customer confirm) — NEVER 'CONFIRM', 'CLOSE', or 'X'
                        if (bt === 'OK') {
                            const target = el.closest('a, button, input[type="button"], input[type="submit"]') || el;
                            const tgtTxt = (target.innerText || target.value || target.textContent || '').replace(/\\s+/g, ' ').trim().toUpperCase();
                            if (tgtTxt === 'OK' && !okBtn) okBtn = target;
                        } else if (bt === 'CANCEL') {
                            const target = el.closest('a, button, input[type="button"], input[type="submit"]') || el;
                            const tgtTxt = (target.innerText || target.value || target.textContent || '').replace(/\\s+/g, ' ').trim().toUpperCase();
                            if (tgtTxt === 'CANCEL' && !cancelBtn) cancelBtn = target;
                        }
                    }

                    if (allowNewCancel && cancelBtn && (low.includes('new customer') || low.includes('create a customer'))) {
                        return { el: cancelBtn, btnLabel: 'Cancel', mode: 'NEW_CANCEL' };
                    }
                    if (okBtn) {
                        let mode = 'MODAL_OK';
                        if (low.includes('goverment customer') || low.includes('government customer')) mode = 'GOV_OK';
                        else if (low.includes('18 years old') || low.includes('pre-order')) mode = 'PREORDER_OK';
                        else if (low.includes('ajax error') || low.includes('common.js')) mode = 'AJAX_OK';
                        else if (low.includes('existing customer') || low.includes('proceed for key-in')) mode = 'EXISTING_OK';
                        return { el: okBtn, btnLabel: 'OK', mode: mode };
                    }
                    return null;
                };

                const sel = [
                    '.msg_box', '.alert_pop', '.popup_wrap', '.pop_wrap', '.pop_box', '.layer_pop',
                    '.ui-dialog', '.modal', '.modal-dialog', '.modal-content', '.blockMsg', '.blockUI',
                    '.sweet-alert', '.swal2-popup', '.k-window',
                    '[role="dialog"]', '[role="alertdialog"]',
                    '[class*="popup" i]', '[class*="modal" i]', '[class*="alert" i]', '[class*="dialog" i]', '[class*="msg" i]',
                    '[id*="popup" i]', '[id*="modal" i]', '[id*="alert" i]', '[id*="msg" i]'
                ].join(', ');

                const candSet = new Set(Array.from(document.querySelectorAll(sel)));

                // Anchor-up discovery: start from EVERY visible exact 'OK' button in this frame so even non-standard alert containers are caught!
                const okKwRe = /(message|alert|notice|warning|error|goverment|government|18\\s*years\\s*old|pre-order|existing\\s*customer|proceed\\s*for\\s*key-in|new\\s*customer|create\\s*a\\s*customer|ajax|common\\.js|invalid|cannot|unable|blacklist|restrict)/i;
                for (const b of Array.from(document.querySelectorAll('a, button, span, input[type="button"], input[type="submit"]'))) {
                    if (!isDisplayed(b)) continue;
                    const bt = (b.innerText || b.value || '').replace(/\\s+/g, ' ').trim().toUpperCase();
                    if (bt !== 'OK' && bt !== 'CANCEL') continue;
                    let cur = b.parentElement;
                    for (let depth = 0; depth < 9 && cur && cur !== document.body && cur !== document.documentElement; depth++, cur = cur.parentElement) {
                        if (!isDisplayed(cur) || isWorkingShell(cur)) continue;
                        const r = cur.getBoundingClientRect();
                        if (r.width < 90 || r.height < 40) continue;
                        const st = window.getComputedStyle(cur);
                        const zi = getZ(cur);
                        const clsId = String((cur.className || '') + ' ' + (cur.id || '')).toLowerCase();
                        const txt = (cur.innerText || '').trim();
                        const looksLikeAlertBox = (
                            st.position === 'fixed' || st.position === 'absolute' || zi >= 5 ||
                            clsId.includes('pop') || clsId.includes('modal') || clsId.includes('alert') ||
                            clsId.includes('msg') || clsId.includes('dialog') || clsId.includes('box') ||
                            cur.getAttribute('role') === 'dialog' || cur.getAttribute('role') === 'alertdialog' ||
                            (txt.length >= 4 && txt.length <= 450 && okKwRe.test(txt))
                        );
                        if (looksLikeAlertBox) {
                            candSet.add(cur);
                            if (txt.length >= 4 && txt.length <= 600) break;
                        }
                    }
                }

                const matches = [];
                for (const box of candSet) {
                    if (!box || box === document.body || box === document.documentElement) continue;
                    if (!isDisplayed(box) || isBackdropOnly(box)) continue;
                    const r = box.getBoundingClientRect();
                    if (r.width < 90 || r.height < 40) continue;
                    if (isWorkingShell(box)) continue;
                    const txt = extractModalText(box);
                    if (!txt || txt.length < 2 || txt.length > 900) continue;
                    const act = findSafeModalBtn(box, txt);
                    if (!act) continue;
                    // Verify genuine modal/alert container (not a giant unrelated page wrapper)
                    const st = window.getComputedStyle(box);
                    const zi = getZ(box);
                    const clsId = String((box.className || '') + ' ' + (box.id || '')).toLowerCase();
                    const isKnownModal = (
                        st.position === 'fixed' || st.position === 'absolute' || zi >= 5 ||
                        clsId.includes('pop') || clsId.includes('modal') || clsId.includes('alert') ||
                        clsId.includes('msg') || clsId.includes('dialog') || clsId.includes('block') ||
                        box.getAttribute('role') === 'dialog' || box.getAttribute('role') === 'alertdialog' ||
                        okKwRe.test(txt)
                    );
                    if (!isKnownModal) continue;
                    matches.push({
                        box: box,
                        act: act,
                        text: txt,
                        z: zi,
                        area: r.width * r.height,
                    });
                }

                if (!matches.length) return null;
                // Prefer highest z-index, then tightest (innermost) alert box
                matches.sort((a, b) => (b.z - a.z) || (a.area - b.area));
                const pick = matches[0];
                pick.box.setAttribute('data-s2-active-modal', '1');
                pick.act.el.scrollIntoView({ block: 'center', inline: 'center', behavior: 'instant' });
                pick.act.el.setAttribute('data-s2-popup-btn', 'true');
                return {
                    mode: pick.act.mode,
                    button: pick.act.btnLabel,
                    text: pick.text,
                    z: pick.z,
                    area: pick.area,
                };
            }
            """, allow_new_cancel)
            if info:
                if best_info is None or (info.get("z", 0), -info.get("area", 0)) > (best_info.get("z", 0), -best_info.get("area", 0)):
                    best_frame = f
                    best_info = info
        except Exception:
            pass

    if not best_frame or not best_info:
        return None

    clean_txt = _clean_screen_text(best_info.get("text") or "")
    btn_label = best_info.get("button") or "OK"
    mode = best_info.get("mode") or "MODAL_OK"

    try:
        btn_loc = best_frame.locator("[data-s2-popup-btn='true']").first
        if btn_loc.count() > 0:
            try:
                btn_loc.click(timeout=2000, force=True)
            except Exception:
                best_frame.evaluate("() => { const b = document.querySelector('[data-s2-popup-btn=\"true\"]'); if (b) b.click(); }")
        else:
            best_frame.evaluate("() => { const b = document.querySelector('[data-s2-popup-btn=\"true\"]'); if (b) b.click(); }")
    except Exception:
        pass

    # Wait ~0.3s+ (up to 1.8s) until the dismissed overlay disappears; retry JS .click() once if still visible
    t_click = time.time()
    wait_deadline = t_click + 1.8
    retried_js = False
    while time.time() < wait_deadline:
        time.sleep(0.15)
        try:
            still_vis = best_frame.evaluate("""
            () => {
                """ + _is_el_displayed_js() + """
                const m = document.querySelector('[data-s2-active-modal="1"]');
                return Boolean(m && isDisplayed(m));
            }
            """)
            if not still_vis:
                if (time.time() - t_click) < 0.30:
                    time.sleep(0.30 - (time.time() - t_click))
                break
            if not retried_js and (time.time() - t_click) >= 0.55:
                retried_js = True
                best_frame.evaluate("() => { const b = document.querySelector('[data-s2-popup-btn=\"true\"]'); if (b) b.click(); }")
        except Exception:
            break

    return {
        "dismissed": True,
        "mode": mode,
        "button": btn_label,
        "text": clean_txt,
    }

def drain_etrust_modals(page, max_modals=5, allow_new_cancel=True, log_dismissals=True):
    """Dismiss up to max_modals chained/stacked E-Trust alert modals across ALL frames and return dismissal dicts."""
    dismissed_list = []
    for _ in range(max_modals):
        res = _dismiss_etrust_modal_once(page, allow_new_cancel=allow_new_cancel)
        if not res:
            break
        dismissed_list.append(res)
        if log_dismissals:
            txt_show = res.get("text") or res.get("mode")
            add_log(f'Dismissed pop-up [{res.get("button", "OK")}]: "{txt_show}"')
        if res.get("mode") == "NEW_CANCEL":
            break
        time.sleep(0.3)
    return dismissed_list

def capture_dom_screen_text(page, fallback_reason="Page timeout", recent_texts=None):
    """
    Recursive all-frame DOM screen-text diagnostic (top document + every nested iframe, zero screenshots).
    Captures visible modal title + body (e.g. 'Message: Goverment Customer', 'Pre-Order Summary: ...'),
    red validation/error banners, or E-Trust status alerts.
    Falls back to recent row popup/dialog texts, then to a clear technical reason.
    """
    candidates = []
    if page is not None:
        for f in _iter_all_frames_recursive(page):
            try:
                found = f.evaluate("""
                () => {
                    """ + _is_el_displayed_js() + """
                    const out = [];
                    const pushClean = (prio, raw) => {
                        const t = String(raw || '').replace(/\\s+/g, ' ').trim();
                        if (!t || t.length < 3 || t.length > 500) return;
                        const low = t.toLowerCase();
                        if (['ok', 'cancel', 'close', 'new', 'confirm', 'search', 'reset'].includes(low)) return;
                        // Ignore static eTrust NRIC/search-box helper hint ("No contain '-','_','/',space")
                        if ((low.includes('no contain') || low.includes('not contain')) && (low.includes('space') || low.includes("'-'") || low.includes("'_'") || low.includes("'/'"))) return;
                        out.push({ prio, text: t });
                    };
                    const extractTitleAndBody = (el) => {
                        let title = '';
                        const tEl = el.querySelector('header h1, header h2, header h3, .pop_header h1, .pop_header h2, .pop_header, .ui-dialog-title, .modal-title, .pop_tit, .title, .tit, .msg_title, h1, h2, h3');
                        if (tEl && isDisplayed(tEl)) {
                            title = (tEl.innerText || tEl.textContent || '').replace(/\\b(close|ok|cancel)\\b/ig, '').replace(/[×✕✖]/g, '').replace(/\\s+/g, ' ').trim();
                        }
                        const bodyLines = [];
                        for (const rl of (el.innerText || '').split(/\\r?\\n/)) {
                            const t = rl.replace(/\\s+/g, ' ').trim();
                            if (!t) continue;
                            if (['OK', 'CANCEL', 'CLOSE', 'X', '×', '✕', '✖', 'YES', 'NO', 'CONFIRM'].includes(t.toUpperCase())) continue;
                            if (title && t.toLowerCase() === title.toLowerCase()) continue;
                            bodyLines.push(t);
                        }
                        const body = bodyLines.join(' — ');
                        if (title && body) return body.toLowerCase().startsWith(title.toLowerCase()) ? body : (title + ': ' + body);
                        return title || body || '';
                    };

                    // 1. Any currently visible modal/dialog overlay (excluding working forms)
                    const modalSel = '.msg_box, .alert_pop, .popup_wrap, .pop_wrap, .pop_box, .layer_pop, .ui-dialog, .modal, .modal-dialog, .modal-content, .blockMsg, .sweet-alert, .swal2-popup, [role="dialog"], [role="alertdialog"]';
                    for (const el of Array.from(document.querySelectorAll(modalSel))) {
                        if (!isDisplayed(el)) continue;
                        const txt = (el.innerText || '').trim();
                        if (!txt) continue;
                        if (txt.includes('NRIC/Company No') && txt.includes('Confirm')) continue;
                        if (txt.includes('Select Another Contact') || txt.includes('Select Existing Contact') || (txt.includes('CLOSE') && txt.includes('TUTUP'))) continue;
                        if (txt.includes('Customer Contact') && txt.includes('Tel (Mobile)')) continue;
                        const formatted = extractTitleAndBody(el);
                        if (formatted) pushClean(100, formatted);
                    }

                    // 2. Red validation / error / warning / alert / toast banners
                    const errSel = '.error, .err, .alert, .alert-danger, .alert-warning, .warning, .validation, .validation-summary-errors, .field-validation-error, .toast, .notice, .msg, .message, [role="alert"], [class*="error" i], [class*="warn" i], [class*="alert" i]';
                    for (const el of Array.from(document.querySelectorAll(errSel))) {
                        if (!isDisplayed(el)) continue;
                        const r = el.getBoundingClientRect();
                        if (r.width < 20 || r.height < 10 || r.height > 260) continue;
                        const txt = (el.innerText || '').trim();
                        if (txt && txt.length >= 4 && txt.length <= 280) pushClean(80, txt);
                    }

                    // 3. Any short visible red-colored text or E-Trust status alert phrase (including 'Goverment')
                    const kwRe = /(goverment|government|must\\s+18|18\\s+years\\s+old|years\\s+old|pre-order|not\\s+found|no\\s+data|no\\s+record|invalid|cannot|unable|failed|error|expired|blacklist|restrict|block|already\\s+exist|duplicate|new\\s+customer|please\\s+check|warning|notice)/i;
                    for (const el of Array.from(document.querySelectorAll('div, p, span, td, li, h1, h2, h3, label'))) {
                        if (!isDisplayed(el)) continue;
                        if (el.children.length > 3) continue;
                        const txt = (el.innerText || '').trim();
                        if (!txt || txt.length < 6 || txt.length > 220) continue;
                        const st = window.getComputedStyle(el);
                        const m = String(st.color || '').match(/rgba?\\((\\d+),\\s*(\\d+),\\s*(\\d+)/);
                        const isRed = m && Number(m[1]) >= 165 && Number(m[2]) <= 95 && Number(m[3]) <= 95;
                        if (isRed) {
                            pushClean(75, txt);
                        } else if (kwRe.test(txt)) {
                            pushClean(55, txt);
                        }
                    }
                    return out;
                }
                """)
                if isinstance(found, list):
                    for item in found:
                        cleaned = _clean_screen_text(item.get("text") or "")
                        if cleaned:
                            candidates.append((int(item.get("prio") or 0), cleaned))
            except Exception:
                pass

    if candidates:
        candidates.sort(key=lambda x: (-x[0], len(x[1])))
        return candidates[0][1]

    if recent_texts:
        for rt in reversed(recent_texts):
            cleaned = _clean_screen_text(rt)
            if cleaned:
                return cleaned

    return _clean_screen_text(fallback_reason) or "No screen alert detected (page timeout)"

def wait_and_handle_customer_popup(page, timeout_sec=10.0, native_dialog_getter=None):
    """
    Wait loop (a) after clicking Confirm while Customer Detail loads after the Coway spinner:
    Recursively scans top document + every nested iframe on every poll tick, auto-dismissing
    ANY visible E-Trust alert modal via its 'OK' button (never 'Confirm' or detail 'Close'),
    draining chained delayed modals (~1-2s), and continuing extraction without skipping.
    Returns dict: {"status": str, "texts": [str, ...]}.
    """
    dismissed_texts = []
    deadline = time.time() + timeout_sec
    last_mode = "NONE"

    while time.time() < deadline:
        if callable(native_dialog_getter):
            for nd_txt in native_dialog_getter():
                if nd_txt and nd_txt not in dismissed_texts:
                    dismissed_texts.append(nd_txt)

        res = _dismiss_etrust_modal_once(page, allow_new_cancel=True)
        if res:
            txt_show = res.get("text") or res.get("mode")
            if txt_show and txt_show not in dismissed_texts:
                dismissed_texts.append(txt_show)
            add_log(f'Dismissed pop-up [{res.get("button", "OK")}]: "{txt_show}"')
            last_mode = res.get("mode") or "MODAL_OK"
            if last_mode == "NEW_CANCEL":
                return {"status": "NEW_CANCEL", "texts": dismissed_texts}

            # Drain any chained pop-ups (e.g. Existing Customer -> delayed Goverment Customer / Pre-Order Summary / 18 years old)
            time.sleep(0.35)
            chained = drain_etrust_modals(page, max_modals=5, allow_new_cancel=True, log_dismissals=True)
            for ch in chained:
                ct = ch.get("text") or ch.get("mode")
                if ct and ct not in dismissed_texts:
                    dismissed_texts.append(ct)
                if ch.get("mode") == "NEW_CANCEL":
                    return {"status": "NEW_CANCEL", "texts": dismissed_texts}
            return {"status": last_mode, "texts": dismissed_texts}

        # Fast path: Customer Detail page is already visible — still sweep all frames for delayed 1-2s modals
        if has_visible_item(page, "Select Another Contact", sidebar_only=False) or has_visible_item(page, "Select Existing Contact", sidebar_only=False):
            time.sleep(0.35)
            late = drain_etrust_modals(page, max_modals=4, allow_new_cancel=True, log_dismissals=True)
            for ch in late:
                ct = ch.get("text") or ch.get("mode")
                if ct and ct not in dismissed_texts:
                    dismissed_texts.append(ct)
                if ch.get("mode") == "NEW_CANCEL":
                    return {"status": "NEW_CANCEL", "texts": dismissed_texts}
            return {"status": "READY", "texts": dismissed_texts}

        time.sleep(0.25)

    if callable(native_dialog_getter):
        for nd_txt in native_dialog_getter():
            if nd_txt and nd_txt not in dismissed_texts:
                dismissed_texts.append(nd_txt)
    return {"status": last_mode, "texts": dismissed_texts}

def is_nric_entry_popup_open(page):
    for f in page.frames:
        try:
            is_open = f.evaluate("""
            () => {
                let hasConfirm = false;
                const btns = Array.from(document.querySelectorAll('a, button, span'));
                for (const b of btns) {
                    if (b.offsetParent === null) continue;
                    if ((b.innerText || '').trim() === 'Confirm') {
                        hasConfirm = true;
                        break;
                    }
                }
                if (!hasConfirm) return false;

                const ths = Array.from(document.querySelectorAll('th, td, label, span'));
                for (const el of ths) {
                    if (el.offsetParent === null) continue;
                    if ((el.innerText || '').includes('NRIC/Company No')) {
                        const row = el.closest('tr') || el.parentElement;
                        if (row && row.querySelector('input:not([type="hidden"]):not([disabled]):not([readonly])')) return true;
                    }
                }
                return false;
            }
            """)
            if is_open:
                return True
        except Exception:
            pass
    return False

def is_customer_contact_modal_open(page):
    for f in page.frames:
        try:
            is_open = f.evaluate("""
            () => {
                const els = Array.from(document.querySelectorAll('h1, h2, h3, div, span, th'));
                for (const el of els) {
                    if (el.offsetParent === null) continue;
                    const t = (el.innerText || '').trim();
                    if (t === 'Customer Contact' || t === 'Tel (Mobile)') return true;
                }
                return false;
            }
            """)
            if is_open:
                return True
        except Exception:
            pass
    return False

def is_detail_window_open(page):
    for f in page.frames:
        try:
            is_open = f.evaluate("""
            () => {
                const els = Array.from(document.querySelectorAll('a, button, span'));
                for (const el of els) {
                    const rect = el.getBoundingClientRect();
                    if (rect.width <= 3 || rect.height <= 3 || rect.height > 70 || rect.width > 260) continue;
                    const style = window.getComputedStyle(el);
                    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') continue;
                    const txt = (el.innerText || el.textContent || '').trim().toUpperCase();
                    if ((txt.includes('CLOSE') && txt.includes('TUTUP')) || txt === 'SELECT ANOTHER CONTACT') return true;
                }
                return false;
            }
            """)
            if is_open:
                return True
        except Exception:
            pass
    return False

def fill_ekeyin_popup(page, nric_str):
    for f in page.frames:
        try:
            filled = f.evaluate("""
            (nricVal) => {
                const ths = Array.from(document.querySelectorAll('th, td, label, span'));
                let nricInput = null, sofInput = null;
                for (const el of ths) {
                    if (el.offsetParent === null) continue;
                    const txt = (el.innerText || '').trim();
                    if (txt.includes('NRIC/Company No')) {
                        const row = el.closest('tr') || el.parentElement;
                        if (row) {
                            const inp = row.querySelector('input:not([type="hidden"]):not([disabled])');
                            if (inp && inp.offsetParent !== null) nricInput = inp;
                        }
                    }
                    if (txt === 'SOF No.' || txt.includes('SOF No')) {
                        const row = el.closest('tr') || el.parentElement;
                        if (row) {
                            const inp = row.querySelector('input:not([type="hidden"]):not([disabled])');
                            if (inp && inp.offsetParent !== null && inp !== nricInput) sofInput = inp;
                        }
                    }
                }
                if (!nricInput) return false;
                const setVal = (inp, val) => {
                    inp.focus();
                    inp.value = '';
                    inp.value = val;
                    inp.dispatchEvent(new Event('input', { bubbles: true }));
                    inp.dispatchEvent(new Event('change', { bubbles: true }));
                    inp.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true }));
                    inp.blur();
                };
                setVal(nricInput, nricVal);
                if (sofInput) setVal(sofInput, 'AAA_');
                return true;
            }
            """, nric_str)
            if filled:
                return True
        except Exception:
            pass
    return False

def click_select_another_contact(page, timeout_sec=12.0, captured_texts=None):
    """Wait loop (b1): sweeps ALL frames for delayed OK alert modals on every tick before/while clicking contact selector."""
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        # Clear any delayed blocking modal (e.g. Goverment Customer / Pre-Order Summary / 18 years old) before clicking
        res = _dismiss_etrust_modal_once(page, allow_new_cancel=False)
        if res:
            txt_show = res.get("text") or res.get("mode")
            if isinstance(captured_texts, list) and txt_show and txt_show not in captured_texts:
                captured_texts.append(txt_show)
            add_log(f'Dismissed pop-up [{res.get("button", "OK")}]: "{txt_show}"')
            time.sleep(0.3)
            continue
        if single_physical_click(page, "Select Another Contact", sidebar_only=False) or single_physical_click(page, "Select Existing Contact", sidebar_only=False):
            return True
        time.sleep(0.35)
    return False

def extract_phones_from_latest_contact_row(page, captured_texts=None):
    """Wait loop (b2): sweeps ALL frames for delayed OK alert modals on every tick while waiting/reading phone fields."""
    deadline = time.time() + 10.0
    retried_contact_click = False
    while time.time() < deadline:
        # Dismiss any delayed 1-2s modal (e.g. 'Message: Goverment Customer') in top document or nested iframe
        res = _dismiss_etrust_modal_once(page, allow_new_cancel=False)
        if res:
            txt_show = res.get("text") or res.get("mode")
            if isinstance(captured_texts, list) and txt_show and txt_show not in captured_texts:
                captured_texts.append(txt_show)
            add_log(f'Dismissed pop-up [{res.get("button", "OK")}]: "{txt_show}"')
            time.sleep(0.3)
            # If the delayed modal intercepted our contact click, re-click Select Another/Existing Contact cleanly!
            if not retried_contact_click and not is_customer_contact_modal_open(page):
                if single_physical_click(page, "Select Another Contact", sidebar_only=False) or single_physical_click(page, "Select Existing Contact", sidebar_only=False):
                    retried_contact_click = True
                    time.sleep(0.6)
            continue
        for f in _iter_all_frames_recursive(page):
            try:
                data = f.evaluate("""
                () => {
                    if (window.AUIGrid && typeof window.AUIGrid.getGridData === 'function') {
                        const grids = Array.from(document.querySelectorAll('.aui-grid, [id*="grid" i]'));
                        for (const g of grids) {
                            if (g.offsetParent === null) continue;
                            try {
                                const rows = window.AUIGrid.getGridData('#' + g.id);
                                if (rows && rows.length > 0) {
                                    const lastRow = rows[rows.length - 1];
                                    let m = '', r = '';
                                    for (const [k, v] of Object.entries(lastRow)) {
                                        const kl = k.toLowerCase();
                                        const val = String(v || '').trim();
                                        if (!val || val.includes('*')) continue;
                                        if (kl.includes('mbl') || kl.includes('mobile') || kl.includes('telm')) m = val;
                                        else if (kl.includes('res') || kl.includes('home') || kl.includes('telr')) r = val;
                                    }
                                    if (m || r) return { tel1: m, tel2: r, ready: true, rowCount: rows.length };
                                }
                            } catch (e) {}
                        }
                    }

                    const headerRow = Array.from(document.querySelectorAll('tr')).find(tr => {
                        if (tr.offsetParent === null) return false;
                        const txt = (tr.innerText || '');
                        return txt.includes('Tel (Mobile)') && txt.includes('Tel (Residence)');
                    });
                    if (!headerRow) return null;

                    let mIdx = 6, rIdx = 8;
                    Array.from(headerRow.children).forEach((cell, idx) => {
                        const ct = (cell.innerText || '').trim();
                        if (ct.includes('Tel (Mobile)')) mIdx = idx;
                        if (ct.includes('Tel (Residence)')) rIdx = idx;
                    });

                    const dataRows = Array.from(document.querySelectorAll('tr')).filter(tr => {
                        if (tr.offsetParent === null) return false;
                        const cells = Array.from(tr.querySelectorAll('td'));
                        if (cells.length < 7) return false;
                        const c0 = (cells[0].innerText || '').trim();
                        const c1 = (cells[1].innerText || '').trim();
                        return /^\\d+$/.test(c0) || c1 === 'Main' || c1 === 'Active' || c1 === 'Sub';
                    });

                    if (dataRows.length === 0) return null;

                    const latestRow = dataRows[dataRows.length - 1];
                    const cells = Array.from(latestRow.querySelectorAll('td'));

                    const getUnmaskedAttr = (cell) => {
                        if (!cell) return '';
                        const els = [cell, ...Array.from(cell.querySelectorAll('*'))];
                        for (const el of els) {
                            const t = (el.getAttribute && (el.getAttribute('title') || el.getAttribute('data-original-title') || el.getAttribute('data-value'))) || '';
                            if (t && !t.includes('*') && /\\d{8,12}/.test(t.replace(/[^0-9]/g, ''))) {
                                return t.trim();
                            }
                        }
                        const raw = (cell.innerText || '').trim();
                        if (!raw.includes('*') && /\\d{8,12}/.test(raw.replace(/[^0-9]/g, ''))) return raw;
                        return '';
                    };

                    const t1 = getUnmaskedAttr(cells[mIdx]);
                    const t2 = getUnmaskedAttr(cells[rIdx]);
                    if (t1 || t2) {
                        return { tel1: t1, tel2: t2, ready: true, rowCount: dataRows.length };
                    }

                    document.querySelectorAll('[data-enricher-phone]').forEach(e => e.removeAttribute('data-enricher-phone'));
                    if (cells[mIdx]) cells[mIdx].setAttribute('data-enricher-phone', 'mobile');
                    if (cells[rIdx]) cells[rIdx].setAttribute('data-enricher-phone', 'residence');
                    return { needPhysicalCopy: true, rowCount: dataRows.length };
                }
                """)

                if data and data.get("ready"):
                    return {
                        "tel1": data.get("tel1", ""),
                        "tel2": data.get("tel2", ""),
                        "rowCount": data.get("rowCount", 1)
                    }

                if data and data.get("needPhysicalCopy"):
                    res_phones = {"tel1": "", "tel2": "", "rowCount": data.get("rowCount", 1)}
                    for tag, key_name in [("mobile", "tel1"), ("residence", "tel2")]:
                        try:
                            cell_loc = f.locator(f"[data-enricher-phone='{tag}']").first
                            if cell_loc.count() > 0 and cell_loc.is_visible():
                                if sys.platform == "darwin":
                                    subprocess.run("pbcopy < /dev/null", shell=True)
                                cell_loc.scroll_into_view_if_needed(timeout=1500)
                                cell_loc.hover(timeout=1500)
                                time.sleep(0.35)

                                hovered_val = f.evaluate("""
                                (tagStr) => {
                                    const el = document.querySelector(`[data-enricher-phone="${tagStr}"]`);
                                    if (!el) return '';
                                    const t = el.getAttribute('title') || el.querySelector('[title]')?.getAttribute('title') || '';
                                    if (t && !t.includes('*')) return t.trim();
                                    const tips = Array.from(document.querySelectorAll('.aui-grid-tooltip, .tooltip, [role="tooltip"], div[style*="z-index"]'));
                                    for (const tip of tips) {
                                        if (tip.offsetParent !== null) {
                                            const txt = (tip.innerText || '').trim();
                                            if (!txt.includes('*') && /\\d{8,12}/.test(txt.replace(/[^0-9]/g, ''))) return txt;
                                        }
                                    }
                                    return '';
                                }
                                """, tag)

                                if not hovered_val:
                                    cell_loc.click(timeout=1500)
                                    time.sleep(0.25)
                                    page.keyboard.press("Meta+C" if sys.platform == "darwin" else "Control+C")
                                    time.sleep(0.25)
                                    if sys.platform == "darwin":
                                        clip = subprocess.check_output("pbpaste", shell=True, text=True).strip()
                                    elif sys.platform.startswith("win"):
                                        clip = subprocess.check_output(["powershell", "-NoProfile", "-Command", "Get-Clipboard"], text=True).strip()
                                    else:
                                        clip = ""
                                    if clip and "*" not in clip and any(c.isdigit() for c in clip):
                                        hovered_val = clip

                                res_phones[key_name] = hovered_val
                        except Exception:
                            pass
                    return res_phones
            except Exception:
                pass
        time.sleep(0.4)
    return {"tel1": "", "tel2": "", "rowCount": 0}

def click_contact_modal_close_button(page):
    for f in page.frames:
        try:
            marked = f.evaluate("""
            () => {
                document.querySelectorAll('[data-close-contact]').forEach(e => e.removeAttribute('data-close-contact'));
                const candidates = [];
                const els = Array.from(document.querySelectorAll('a, button, span, li'));

                for (const el of els) {
                    const rect = el.getBoundingClientRect();
                    if (rect.width <= 3 || rect.height <= 3 || rect.width > 180 || rect.height > 65) continue;
                    const style = window.getComputedStyle(el);
                    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') continue;

                    const txt = (el.innerText || el.textContent || '').trim().toUpperCase();
                    if (txt === 'CLOSE') {
                        const target = (el.tagName === 'SPAN' && el.closest('a, button')) ? el.closest('a, button') : el;
                        let priority = (target.tagName === 'A' || target.tagName === 'BUTTON') ? 0 : 1;
                        candidates.push({
                            el: target,
                            priority: priority,
                            area: rect.width * rect.height
                        });
                    }
                }
                if (candidates.length === 0) return false;
                candidates.sort((a, b) => (a.priority - b.priority) || (a.area - b.area));
                candidates[0].el.setAttribute('data-close-contact', 'true');
                return true;
            }
            """)
            if marked:
                loc = f.locator("[data-close-contact='true']").first
                if loc.count() > 0 and loc.is_visible():
                    loc.click(timeout=2000, force=True)
                    return True
        except Exception:
            pass
    return False

def click_exact_close_tutup_button(page):
    for f in page.frames:
        try:
            marked = f.evaluate("""
            () => {
                document.querySelectorAll('[data-close-tutup]').forEach(e => e.removeAttribute('data-close-tutup'));
                const candidates = [];
                const els = Array.from(document.querySelectorAll('a, button, span, li, p'));

                for (const el of els) {
                    const rect = el.getBoundingClientRect();
                    if (rect.width <= 10 || rect.height <= 8 || rect.width > 240 || rect.height > 65) continue;
                    const style = window.getComputedStyle(el);
                    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') continue;

                    const txt = (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim().toUpperCase();
                    if ((txt.includes('CLOSE') && txt.includes('TUTUP')) || txt === 'CLOSE | TUTUP' || txt === 'CLOSE / TUTUP') {
                        const target = (el.tagName === 'SPAN' && el.closest('a, button, li')) ? el.closest('a, button, li') : el;
                        let priority = (target.tagName === 'A' || target.tagName === 'BUTTON') ? 0 : 1;
                        candidates.push({
                            el: target,
                            priority: priority,
                            area: rect.width * rect.height
                        });
                    }
                }

                if (candidates.length === 0) return false;
                candidates.sort((a, b) => (a.priority - b.priority) || (a.area - b.area));
                const best = candidates[0].el;
                best.setAttribute('data-close-tutup', 'true');
                return true;
            }
            """)

            if marked:
                loc = f.locator("[data-close-tutup='true']").first
                if loc.count() > 0 and loc.is_visible():
                    try:
                        loc.click(timeout=2000, force=True)
                    except Exception:
                        pass
                    time.sleep(0.4)
                    f.evaluate("""
                    () => {
                        const el = document.querySelector('[data-close-tutup="true"]');
                        if (!el) return;
                        try { el.click(); } catch (e) {}
                        const parentA = el.closest('a, button, li');
                        if (parentA && parentA !== el) {
                            try { parentA.click(); } catch (e) {}
                        }
                    }
                    """)
                    return True
        except Exception:
            pass
    return False

def close_modals_and_return_to_ekeyin_page(page):
    drain_etrust_modals(page, max_modals=3, allow_new_cancel=True, log_dismissals=False)
    for _ in range(5):
        if not is_customer_contact_modal_open(page):
            break
        add_log("Clicking Close on Customer Contact popup...")
        click_contact_modal_close_button(page)
        time.sleep(0.9)
        drain_etrust_modals(page, max_modals=2, allow_new_cancel=True, log_dismissals=False)

    for _ in range(6):
        drain_etrust_modals(page, max_modals=2, allow_new_cancel=True, log_dismissals=False)
        if not is_detail_window_open(page) and not is_nric_entry_popup_open(page):
            break
        add_log("Clicking CLOSE | TUTUP...")
        if not click_exact_close_tutup_button(page):
            click_contact_modal_close_button(page)
        time.sleep(1.0)

    for _ in range(12):
        drain_etrust_modals(page, max_modals=2, allow_new_cancel=True, log_dismissals=False)
        if has_visible_item(page, "NEW", sidebar_only=False) and not is_detail_window_open(page):
            return True
        time.sleep(0.5)
    return False

class _S2StallWatchdogStop(Exception):
    pass

class _S2SkipLimitStop(Exception):
    pass

class _S2TabCrashError(Exception):
    pass

def _is_s2_crash_exception(exc):
    cls_name = type(exc).__name__.lower()
    msg = str(exc).lower()
    if "targetclosed" in cls_name or "target closed" in msg:
        return True
    crash_tokens = (
        "crashed",
        "target closed",
        "page closed",
        "page crashed",
        "session closed",
        "inspected target",
        "browser has been closed",
        "context or browser has been closed",
        "execution context was destroyed",
        "frame was detached",
        "aw, snap",
        "status_breakpoint",
        "status_access_violation",
        "out of memory",
        "connection closed",
        "renderer",
    )
    return any(tok in msg for tok in crash_tokens)

def _is_s2_page_crashed(page, crash_event=None):
    try:
        if crash_event is not None and crash_event.is_set():
            return True
        if page is None or page.is_closed():
            return True
        probe = page.evaluate(
            "() => ((document.title || '') + ' ' + ((document.body && document.body.innerText) ? document.body.innerText.slice(0, 400) : '')).toLowerCase()",
            timeout=2500,
        )
        if any(k in probe for k in ("aw, snap", "something went wrong while displaying this webpage", "error code: out of memory")):
            return True
        return False
    except Exception as e:
        if _is_s2_crash_exception(e):
            return True
        return False

def extraction_worker(filepath=None, queued_df=None, queue_label="", source_filenames=None):
    caffeinate_proc = None
    output_filepath = ""
    output_filename = ""
    df = None
    session_code = generate_session_code()
    src_files = [os.path.basename(str(f)) for f in (source_filenames or []) if str(f or "").strip()]
    if not src_files and filepath:
        src_files = [os.path.basename(filepath)]
    temp_output_filepath = os.path.join(EXCEL_DIR, f"S2_running_{session_code}.xlsx")
    file_label = queue_label or (src_files[0] if len(src_files) == 1 else (f"Combined {len(src_files)} Batches" if src_files else "Unenriched Balance"))
    run_outcome = "completed"
    error_trace = ""
    total_rows = 0
    current_done = 0
    saved_in_session = 0
    finalized_count = 0
    finalized_once = [False]
    last_nric = ""
    stall_triggered_event = threading.Event()
    watchdog_stop_event = threading.Event()
    last_progress_ts = [time.time()]

    def _finalize_now(open_file=False):
        nonlocal output_filepath, output_filename, finalized_count
        if finalized_once[0]:
            return output_filepath, output_filename, finalized_count
        finalized_once[0] = True
        fp_fin, fn_fin, cnt_fin = _finalize_s2_run_excel(df, src_files, total_rows, temp_filepath=temp_output_filepath, session_code=session_code)
        output_filepath = fp_fin
        output_filename = fn_fin
        finalized_count = cnt_fin
        if fp_fin and os.path.exists(fp_fin) and _is_owner_laptop():
            add_log(f"💾 Saved silently to ETrust_Extracted_Excel/{fn_fin} (auto-open disabled).")
        return fp_fin, fn_fin, cnt_fin

    with state_lock:
        state["status_mode"] = ""
        state["status_alert"] = ""
        state["last_skip_message"] = ""
    with _telemetry_lock:
        _last_live_emit[0] = 0.0
        _pending_recent_ids.clear()
    try:
        if sys.platform == "darwin":
            caffeinate_proc = subprocess.Popen(["caffeinate", "-dimsu"])


        if queued_df is not None:
            df = ensure_seven_columns(queued_df.copy()).fillna("")
        else:
            df = pd.read_excel(filepath, dtype=str).fillna("")
            df = ensure_seven_columns(df, source_filename=os.path.basename(filepath))
        for r_i in range(len(df)):
            df.iloc[r_i, 3] = _normalize_malaysian_ic(df.iloc[r_i, 3])

        with ledger_lock:
            _led_recs = (load_enrichment_ledger().get("records") or {})

        total_rows = len(df)
        pending_indices = []
        for idx, row in df.iterrows():
            t1 = str(row.iloc[5]).strip()
            t2 = str(row.iloc[6]).strip()
            if _has_enriched_phone(t1, t2):
                continue
            # Clear any non-phone placeholder (e.g. legacy NEW_CUSTOMER/SKIPPED) so skipped rows stay strictly Not Enriched
            df.iloc[idx, 5] = ""
            df.iloc[idx, 6] = ""
            cid_k = _make_record_key(row.iloc[0], row.iloc[3])
            if cid_k and cid_k in _led_recs:
                rec_l = _led_recs[cid_k]
                if rec_l.get("status") == "ENRICHED" and _has_enriched_phone(rec_l.get("tel1", ""), rec_l.get("tel2", "")):
                    # Auto-fill from ledger so already-enriched numbers are never re-queried
                    df.iloc[idx, 5] = rec_l.get("tel1", "")
                    df.iloc[idx, 6] = rec_l.get("tel2", "")
                    continue
            nric_val = str(row.iloc[3]).strip()
            if nric_val and nric_val.lower() != "nan":
                pending_indices.append(idx)

        already_done = total_rows - len(pending_indices)
        skipped_fleet_dups = 0
        skipped_fleet_enriched = 0
        skipped_fleet_claimed = 0
        fleet_precheck_done = False

        with state_lock:
            _is_cloud_claimed_batch = bool(state.get("cloud_claim_token"))

        def _apply_fleet_precheck_to_pending():
            nonlocal pending_indices, already_done, current_done, skipped_fleet_dups, skipped_fleet_enriched, skipped_fleet_claimed, fleet_precheck_done
            if not pending_indices:
                fleet_precheck_done = True
                return
            pre_items = []
            for _pi in pending_indices:
                _c = str(df.iloc[_pi, 0]).strip() if len(df.columns) > 0 else ""
                _o = str(df.iloc[_pi, 1]).strip() if len(df.columns) > 1 else ""
                if _c:
                    pre_items.append({"cid": _c, "order_no": _o})
            if not pre_items:
                fleet_precheck_done = True
                return
            pre_res = precheck_and_claim_fleet_s2(
                pre_items,
                claim_fresh=True,
                check_other_extracted=(not _is_cloud_claimed_batch),
            )
            if not (isinstance(pre_res, dict) and pre_res.get("ok")):
                add_log(f"⚠️ Fleet Pre-Check skipped ({str((pre_res or {}).get('error') or 'offline/timeout')[:80]}) — will retry after login.")
                return
            fleet_precheck_done = True
            skip_en = pre_res.get("skip_enriched") if isinstance(pre_res.get("skip_enriched"), dict) else {}
            skip_cl = pre_res.get("skip_claimed") if isinstance(pre_res.get("skip_claimed"), dict) else {}
            fresh_claimed = pre_res.get("fresh_cids") if isinstance(pre_res.get("fresh_cids"), list) else []
            if fresh_claimed and not pre_res.get("fallback"):
                with state_lock:
                    cur_cl = list(state.get("cloud_claim_cids") or [])
                    seen_cl = set(cur_cl)
                    for fc in fresh_claimed:
                        if fc and fc not in seen_cl:
                            cur_cl.append(fc)
                            seen_cl.add(fc)
                    state["cloud_claim_cids"] = cur_cl

            filtered = []
            for _pi in pending_indices:
                _c = str(df.iloc[_pi, 0]).strip() if len(df.columns) > 0 else ""
                if _c and _c in skip_en:
                    skipped_fleet_dups += 1
                    skipped_fleet_enriched += 1
                    en_info = skip_en.get(_c) if isinstance(skip_en.get(_c), dict) else {}
                    t1_f = _normalize_malaysian_phone(en_info.get("tel1", "")) if _is_real_enriched_phone(en_info.get("tel1", "")) else ""
                    t2_f = _normalize_malaysian_phone(en_info.get("tel2", "")) if _is_real_enriched_phone(en_info.get("tel2", "")) else ""
                    # Sync already-enriched phone into local ledger (keeping df blank so we never re-push duplicates!)
                    if _is_owner_laptop() and _has_enriched_phone(t1_f, t2_f):
                        mark_row_enriched(
                            df.iloc[_pi, 0], df.iloc[_pi, 1], df.iloc[_pi, 2], df.iloc[_pi, 3], df.iloc[_pi, 4],
                            t1_f, t2_f, source_file=file_label,
                            row_date=(df.iloc[_pi, 7] if len(df.columns) > 7 else ""),
                            row_batch=(df.iloc[_pi, 8] if len(df.columns) > 8 else ""),
                        )
                    continue
                if _c and _c in skip_cl:
                    skipped_fleet_dups += 1
                    skipped_fleet_claimed += 1
                    continue
                filtered.append(_pi)

            pending_indices = filtered
            already_done = total_rows - len(pending_indices)
            current_done = already_done
            if skipped_fleet_dups > 0:
                add_log(
                    f"🧠 Fleet Pre-Check: Auto-skipped {skipped_fleet_dups} fleet duplicates "
                    f"({skipped_fleet_enriched} already enriched in fleet, {skipped_fleet_claimed} claimed/processed by another laptop). "
                    f"{len(pending_indices)} fresh row(s) claimed & ready."
                )
            else:
                add_log(f"🧠 Fleet Pre-Check: 0 fleet duplicates — {len(pending_indices)} fresh row(s) claimed for this laptop.")

        _apply_fleet_precheck_to_pending()
        current_done = already_done
        fleet_skip_log_bit = f", Auto-skipped {skipped_fleet_dups} fleet duplicates" if skipped_fleet_dups > 0 else ""
        add_log(f"Loaded Queue ({file_label}): {total_rows} total rows ({already_done} skipped/enriched{fleet_skip_log_bit}, {len(pending_indices)} pending).")
        emit_telemetry("started", "Running", file_label, current=already_done, total=total_rows, saved=0, current_item="", send_telegram=True, session_code=session_code)

        _hb_stop_event = threading.Event()
        _hb_metrics = {"current": already_done, "saved": 0, "current_item": ""}
        def _s2_heartbeat_and_cmd_worker():
            last_hb = time.time()
            while not _hb_stop_event.wait(4.0):
                try:
                    poll_remote_command(force=True)
                except Exception:
                    pass
                now_t = time.time()
                if (now_t - last_hb) >= 10.0:
                    last_hb = now_t
                    try:
                        with state_lock:
                            st_lbl = "Paused" if state.get("is_paused") else "Running"
                        rem_b = flush_pending_recent_ids()
                        emit_telemetry(
                            "heartbeat", st_lbl, file_label,
                            current=_hb_metrics["current"],
                            total=total_rows,
                            saved=_hb_metrics["saved"],
                            current_item=_hb_metrics["current_item"],
                            send_telegram=False,
                            session_code=session_code,
                            recent_ids=rem_b,
                        )
                    except Exception:
                        pass
        threading.Thread(target=_s2_heartbeat_and_cmd_worker, daemon=True).start()

        output_filename = build_s2_output_filename(src_files, total_rows, total_rows)
        output_filepath = temp_output_filepath

        with state_lock:
            state["current_output_file"] = temp_output_filepath
            state["current_df"] = df
            state["progress"] = {
                "current": already_done,
                "total": total_rows,
                "saved": saved_in_session,
                "enriched": already_done + saved_in_session,
                "skipped_fleet_dups": skipped_fleet_dups,
                "percent": int((already_done / max(1, total_rows)) * 100),
                "eta": "Waiting for e-Trust login...",
                "eta_seconds": None,
                "eta_finish_time": "",
                "eta_label": "calculating...",
            }

        if not pending_indices:
            fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True)
            if skipped_fleet_dups > 0:
                done_msg = f"Auto-skipped {skipped_fleet_dups} fleet duplicates — all rows in this queue are already enriched/claimed by the fleet (0 browser queries needed)."
                add_log(f"✅ {done_msg}")
                with state_lock:
                    state["status_mode"] = "completed"
                    state["status_alert"] = done_msg
                    state["is_running"] = False
            else:
                add_log(f"All rows in this queue are already enriched! Saved {fn_fin or 'S2 output'} ({cnt_fin} rows).")
                with state_lock:
                    state["is_running"] = False
            play_ding()
            return

        with sync_playwright() as p:
            _launch_headless = False
            _launch_args = [
                "--window-position=510,0",
                "--window-size=930,900",
                "--disable-dev-shm-usage",
                "--disable-gpu",
                "--disable-extensions",
                "--disable-background-networking",
                "--disable-renderer-backgrounding",
                "--disable-blink-features=AutomationControlled"
            ]
            _ctx_kwargs = {"no_viewport": True}
            browser = _launch_browser_with_fallback(
                p,
                headless=_launch_headless,
                slow_mo=50,
                args=_launch_args,
            )
            context = browser.new_context(**_ctx_kwargs)
            page = context.new_page()
            page.set_default_timeout(15000)
            page_crashed_event = threading.Event()
            try:
                page.on("crash", lambda *_: page_crashed_event.set())
            except Exception:
                pass

            # Universal native browser alert()/confirm()/prompt() auto-handler
            _native_dialog_lock = threading.Lock()
            _native_dialogs = []

            def _on_native_dialog(dialog):
                try:
                    dtype = str(getattr(dialog, "type", "") or "alert")
                    raw_msg = str(getattr(dialog, "message", "") or "")
                    clean_msg = _clean_screen_text(raw_msg) or f"Native {dtype} dialog"
                    with _native_dialog_lock:
                        _native_dialogs.append((time.time(), dtype, clean_msg))
                        if len(_native_dialogs) > 30:
                            del _native_dialogs[:-30]
                    low_m = clean_msg.lower()
                    if dtype == "confirm" and ("new customer" in low_m or "create a customer" in low_m):
                        add_log(f'Dismissed native {dtype} [Cancel]: "{clean_msg}"')
                        dialog.dismiss()
                    else:
                        add_log(f'Dismissed native {dtype} [OK]: "{clean_msg}"')
                        dialog.accept()
                except Exception:
                    try:
                        dialog.accept()
                    except Exception:
                        pass

            def _get_native_dialogs_since(since_ts):
                with _native_dialog_lock:
                    return [m for (ts, _dt, m) in _native_dialogs if ts >= since_ts]

            page.on("dialog", _on_native_dialog)
            page.goto("https://etrust.my.coway.com", wait_until="domcontentloaded", timeout=60000)

            add_log("Navigating to Sales -> Order -> eKey-in...")

            stage = 0
            last_action_time = 0.0

            while True:
                with state_lock:
                    if state["stop_requested"]:
                        raise InterruptedError("Stopped by user.")

                now = time.time()

                # Smart restart detection: If we are already on the eKey-in page or dashboard, skip sidebar clicking
                if has_visible_item(page, "NEW", sidebar_only=False) or is_nric_entry_popup_open(page):
                    add_log("eKey-in page ready.")
                    break

                if stage == 0:
                    if has_visible_item(page, "Order", sidebar_only=True):
                        stage = 1
                        continue
                    if has_visible_item(page, "Sales", sidebar_only=True) and (now - last_action_time > 3.0):
                        add_log("Clicking Sales...")
                        single_physical_click(page, "Sales", sidebar_only=True)
                        last_action_time = time.time()
                        time.sleep(1.5)
                        if has_visible_item(page, "Order", sidebar_only=True):
                            stage = 1

                elif stage == 1:
                    if has_visible_item(page, "eKey-in", sidebar_only=True):
                        stage = 2
                        continue
                    if has_visible_item(page, "Order", sidebar_only=True) and (now - last_action_time > 3.0):
                        add_log("Clicking Order...")
                        single_physical_click(page, "Order", sidebar_only=True)
                        last_action_time = time.time()
                        time.sleep(1.5)
                        if has_visible_item(page, "eKey-in", sidebar_only=True):
                            stage = 2

                elif stage == 2:
                    if has_visible_item(page, "NEW", sidebar_only=False):
                        break
                    if has_visible_item(page, "eKey-in", sidebar_only=True) and (now - last_action_time > 3.5):
                        add_log("Clicking eKey-in...")
                        single_physical_click(page, "eKey-in", sidebar_only=True)
                        last_action_time = time.time()
                        time.sleep(2.5)
                        if has_visible_item(page, "NEW", sidebar_only=False):
                            break

                time.sleep(0.5)

            batch_start_time = time.time()
            completed_in_session = 0
            add_log(f"Enrichment active (2-min stall watchdog & {MAX_CONSECUTIVE_SKIPS}-skip auto-stop enabled).")

            # Start 2-minute (120s) stall watchdog once enrichment loop begins
            last_progress_ts[0] = time.time()
            def _s2_stall_watchdog():
                while not watchdog_stop_event.wait(2.0):
                    with state_lock:
                        if not state["is_running"] or state["stop_requested"]:
                            return
                        paused = state["is_paused"]
                    if paused:
                        last_progress_ts[0] = time.time()
                        continue
                    if (time.time() - last_progress_ts[0]) >= STALL_WATCHDOG_SEC:
                        stall_triggered_event.set()
                        with state_lock:
                            state["stop_requested"] = True
                        return
            threading.Thread(target=_s2_stall_watchdog, daemon=True).start()

            def _check_s2_stall():
                if stall_triggered_event.is_set() or (time.time() - last_progress_ts[0]) >= STALL_WATCHDOG_SEC:
                    stall_triggered_event.set()
                    raise _S2StallWatchdogStop(
                        f"S2 stalled for >2 minutes (120s) without progress. "
                        f"Auto-stopped & saved partial Excel ({output_filename}) with {saved_in_session} enriched rows."
                    )

            def _check_s2_crash(row_lbl):
                if page_crashed_event.is_set() or _is_s2_page_crashed(page, page_crashed_event):
                    raise _S2TabCrashError(f"Browser tab crashed (Aw, Snap! / Frame detached) at {row_lbl}.")

            def _open_fresh_ekeyin_page(ctx, old_pg, crash_ev, dialog_cb, reason="periodic RAM recycle"):
                """Open a fresh Playwright page inside the SAME authenticated context (zero extra MFA OTP),
                close old/extra tabs to free Windows Chromium RAM, and re-navigate Sales -> Order -> eKey-in."""
                last_progress_ts[0] = time.time()
                add_log(f"♻️ [RAM Recycle] Reopening fresh e-Trust eKey-in tab ({reason}) — keeping session (no extra OTP)...")
                crash_ev.clear()
                last_err = None
                for _attempt in range(2):
                    new_pg = None
                    try:
                        new_pg = ctx.new_page()
                        new_pg.set_default_timeout(15000)
                        new_pg.on("dialog", dialog_cb)
                        try:
                            new_pg.on("crash", lambda *_: crash_ev.set())
                        except Exception:
                            pass
                        # Close old bloated page and any stray tabs to release Chromium renderer RAM
                        try:
                            for pg_item in list(ctx.pages):
                                if pg_item is not new_pg:
                                    try:
                                        pg_item.close()
                                    except Exception:
                                        pass
                        except Exception:
                            pass
                        if old_pg is not None and old_pg is not new_pg:
                            try:
                                if not old_pg.is_closed():
                                    old_pg.close()
                            except Exception:
                                pass
                        gc.collect()
                        last_progress_ts[0] = time.time()

                        new_pg.goto("https://etrust.my.coway.com/common/main.do", wait_until="domcontentloaded", timeout=45000)
                        nav_deadline = time.time() + 60.0
                        r_stage = 0
                        r_last_act = 0.0
                        nav_ready = False
                        while time.time() < nav_deadline:
                            with state_lock:
                                if state["stop_requested"]:
                                    raise InterruptedError("Stopped by user.")
                            if crash_ev.is_set() or _is_s2_page_crashed(new_pg, crash_ev):
                                raise _S2TabCrashError("Fresh eKey-in tab crashed during reload.")
                            if has_visible_item(new_pg, "NEW", sidebar_only=False) or is_nric_entry_popup_open(new_pg):
                                nav_ready = True
                                break
                            r_now = time.time()
                            if r_stage == 0:
                                if has_visible_item(new_pg, "Order", sidebar_only=True):
                                    r_stage = 1
                                    continue
                                if has_visible_item(new_pg, "Sales", sidebar_only=True) and (r_now - r_last_act > 2.5):
                                    single_physical_click(new_pg, "Sales", sidebar_only=True)
                                    r_last_act = time.time()
                                    time.sleep(1.2)
                                    if has_visible_item(new_pg, "Order", sidebar_only=True):
                                        r_stage = 1
                            elif r_stage == 1:
                                if has_visible_item(new_pg, "eKey-in", sidebar_only=True):
                                    r_stage = 2
                                    continue
                                if has_visible_item(new_pg, "Order", sidebar_only=True) and (r_now - r_last_act > 2.5):
                                    single_physical_click(new_pg, "Order", sidebar_only=True)
                                    r_last_act = time.time()
                                    time.sleep(1.2)
                                    if has_visible_item(new_pg, "eKey-in", sidebar_only=True):
                                        r_stage = 2
                            elif r_stage == 2:
                                if has_visible_item(new_pg, "NEW", sidebar_only=False):
                                    nav_ready = True
                                    break
                                if has_visible_item(new_pg, "eKey-in", sidebar_only=True) and (r_now - r_last_act > 3.0):
                                    single_physical_click(new_pg, "eKey-in", sidebar_only=True)
                                    r_last_act = time.time()
                                    time.sleep(2.0)
                                    if has_visible_item(new_pg, "NEW", sidebar_only=False):
                                        nav_ready = True
                                        break
                            time.sleep(0.5)
                        if not nav_ready:
                            raise RuntimeError("Timeout re-opening Sales -> Order -> eKey-in on fresh tab (check if e-Trust session expired).")
                        last_progress_ts[0] = time.time()
                        add_log("✅ [RAM Recycle] Fresh eKey-in tab ready (memory cleared)!")
                        return new_pg
                    except InterruptedError:
                        raise
                    except Exception as rec_e:
                        last_err = rec_e
                        old_pg = new_pg if new_pg is not None else old_pg
                        if _attempt == 0:
                            add_log(f"  ⚠️ S2 tab reopen attempt 1 failed ({str(rec_e)[:100]}), retrying once...")
                            time.sleep(1.2)
                raise _S2TabCrashError(f"Failed to reopen fresh eKey-in tab after 2 attempts: {last_err}")

            S2_PAGE_RECYCLE_EVERY = 175
            S2_MAX_TAB_CRASH_RECOVERIES = 6
            S2_MAX_CONSECUTIVE_CRASHES = 3
            rows_since_recycle = 0
            tab_crash_recoveries = 0
            consecutive_tab_crashes = 0

            def _recover_s2_tab_crash(row_lbl, err, row_idx=None, already_saved=False):
                nonlocal page, rows_since_recycle, tab_crash_recoveries, consecutive_tab_crashes
                if not already_saved and row_idx is not None:
                    df.iloc[row_idx, 5] = ""
                    df.iloc[row_idx, 6] = ""
                tab_crash_recoveries += 1
                consecutive_tab_crashes += 1
                if tab_crash_recoveries > S2_MAX_TAB_CRASH_RECOVERIES or consecutive_tab_crashes > S2_MAX_CONSECUTIVE_CRASHES:
                    raise _S2TabCrashError(
                        f"S2 browser tab crashed repeatedly ({tab_crash_recoveries}x, {consecutive_tab_crashes} consecutive) at {row_lbl}: {err}"
                    )
                note = "row already enriched" if already_saved else "row left Not Enriched for later resume"
                add_log(
                    f"🩹 [Auto-Recover #{tab_crash_recoveries}/{S2_MAX_TAB_CRASH_RECOVERIES}] "
                    f"Tab crash / Frame detached at {row_lbl} ({str(err)[:110]}) — "
                    f"reopening fresh eKey-in tab & continuing from next ID ({note})..."
                )
                page = _open_fresh_ekeyin_page(
                    context, page, page_crashed_event, _on_native_dialog,
                    reason=f"auto-recovery #{tab_crash_recoveries} after {row_lbl}",
                )
                rows_since_recycle = 0
                last_progress_ts[0] = time.time()

            consecutive_skips = 0
            last_skip_screen_msg = ""
            def _record_row_outcome(saved, skip_screen_msg="", row_id_lbl=""):
                nonlocal consecutive_skips, last_skip_screen_msg
                if saved:
                    consecutive_skips = 0
                    with state_lock:
                        if state.get("last_skip_message"):
                            state["last_skip_message"] = ""
                else:
                    clean_skip_msg = "" if _is_ignorable_etrust_helper_text(skip_screen_msg) else str(skip_screen_msg or "").strip()
                    if clean_skip_msg:
                        last_skip_screen_msg = clean_skip_msg
                        with state_lock:
                            state["last_skip_message"] = clean_skip_msg
                    if row_id_lbl and clean_skip_msg:
                        add_log(f'Skipped [{row_id_lbl}]: Screen message -> "{clean_skip_msg}"')
                    consecutive_skips += 1
                    if consecutive_skips >= MAX_CONSECUTIVE_SKIPS:
                        live_diag = capture_dom_screen_text(
                            page,
                            fallback_reason=last_skip_screen_msg or "No screen alert detected (page timeout)",
                            recent_texts=[last_skip_screen_msg] if last_skip_screen_msg else None,
                        )
                        last_skip_screen_msg = live_diag
                        with state_lock:
                            state["last_skip_message"] = live_diag
                        stop_banner = f'Auto-stopped after {MAX_CONSECUTIVE_SKIPS} consecutive skips — Last screen message: "{live_diag}"'
                        add_log(f"🛑 {stop_banner} (saving already-enriched progress...)")
                        play_alert_bell("Sosumi")
                        raise _S2SkipLimitStop(stop_banner)

            _s2_eta_samples = deque(maxlen=20)
            if not fleet_precheck_done and pending_indices:
                _apply_fleet_precheck_to_pending()
            midrun_skip_cids = set()
            last_midrun_fleet_check = time.time()
            MIDRUN_FLEET_REFRESH_SEC = 180.0
            for pos, idx in enumerate(pending_indices):
                row_saved_this_iter = False
                row_fleet_dup_skipped = False
                row_iter_ts = time.time()
                row_popup_texts = []
                row_skip_msg = ""
                _check_s2_stall()
                if not wait_if_remotely_paused(file_label, current_done, total_rows, saved_in_session, last_nric, session_code):
                    if stall_triggered_event.is_set():
                        _check_s2_stall()
                    raise InterruptedError("Stopped by remote command.")
                with state_lock:
                    if state["stop_requested"]:
                        if stall_triggered_event.is_set():
                            _check_s2_stall()
                        raise InterruptedError("Stopped by user.")

                # Periodic mid-batch Fleet Relay + local S3 skip-cache refresh (every 3 minutes)
                if (time.time() - last_midrun_fleet_check) >= MIDRUN_FLEET_REFRESH_SEC:
                    last_midrun_fleet_check = time.time()
                    try:
                        rem_check_items = []
                        for _rpi in pending_indices[pos:pos + 300]:
                            _rc = str(df.iloc[_rpi, 0]).strip() if len(df.columns) > 0 else ""
                            _ro = str(df.iloc[_rpi, 1]).strip() if len(df.columns) > 1 else ""
                            if _rc and _rc not in midrun_skip_cids:
                                rem_check_items.append({"cid": _rc, "order_no": _ro})
                        if rem_check_items:
                            mr_res = precheck_and_claim_fleet_s2(
                                rem_check_items,
                                claim_fresh=False,
                                check_other_extracted=(not _is_cloud_claimed_batch),
                            )
                            if isinstance(mr_res, dict) and mr_res.get("ok"):
                                newly_sk = set((mr_res.get("skip_enriched") or {}).keys()) | set((mr_res.get("skip_claimed") or {}).keys())
                                newly_sk -= midrun_skip_cids
                                if newly_sk:
                                    midrun_skip_cids.update(newly_sk)
                                    add_log(f"🧠 Mid-run Fleet Sync: detected {len(newly_sk)} newly enriched/claimed ID(s) on other laptop — will auto-skip.")
                    except Exception:
                        pass

                row_active_t0 = time.time()

                cid_val = str(df.iloc[idx, 0]).strip() if len(df.columns) > 0 else ""
                ord_val = str(df.iloc[idx, 1]).strip() if len(df.columns) > 1 else ""
                if cid_val and cid_val in midrun_skip_cids:
                    skipped_fleet_dups += 1
                    completed_in_session += 1
                    current_done = already_done + completed_in_session
                    add_log(f"🧠 Auto-skipped fleet duplicate [{cid_val}] (processed by another laptop mid-run).")
                    last_progress_ts[0] = time.time()
                    continue
                raw_nric = str(df.iloc[idx, 3]).strip()
                if raw_nric.endswith(".0"):
                    raw_nric = raw_nric[:-2]
                clean_nric = raw_nric.replace("-", "").strip()
                if clean_nric.isdigit() and len(clean_nric) < 12:
                    clean_nric = clean_nric.zfill(12)
                last_nric = clean_nric
                row_id_lbl = cid_val or clean_nric or f"Row {idx+1}"

                # Periodic browser tab recycling every 175 rows to prevent Windows Chromium RAM buildup / Aw, Snap!
                if rows_since_recycle >= S2_PAGE_RECYCLE_EVERY:
                    try:
                        page = _open_fresh_ekeyin_page(
                            context, page, page_crashed_event, _on_native_dialog,
                            reason=f"periodic RAM recycle after {rows_since_recycle} rows",
                        )
                        rows_since_recycle = 0
                    except (InterruptedError, _S2StallWatchdogStop, _S2SkipLimitStop):
                        raise
                    except Exception as _s2_rec_err:
                        if isinstance(_s2_rec_err, _S2TabCrashError) or _is_s2_crash_exception(_s2_rec_err) or page_crashed_event.is_set():
                            _recover_s2_tab_crash(row_id_lbl, _s2_rec_err, row_idx=idx, already_saved=False)
                            continue
                        raise

                rows_since_recycle += 1
                try:
                    _check_s2_crash(row_id_lbl)

                    # Clear any stray modal/overlay left on screen before starting this row
                    for dm in drain_etrust_modals(page, max_modals=3, allow_new_cancel=True, log_dismissals=True):
                        if dm.get("text"):
                            row_popup_texts.append(dm["text"])

                    if is_customer_contact_modal_open(page) or is_detail_window_open(page):
                        close_modals_and_return_to_ekeyin_page(page)

                    if not is_nric_entry_popup_open(page):
                        add_log("Clicking NEW...")
                        single_physical_click(page, "NEW", sidebar_only=False)
                        time.sleep(1.2)
                        for dm in drain_etrust_modals(page, max_modals=2, allow_new_cancel=True, log_dismissals=True):
                            if dm.get("text"):
                                row_popup_texts.append(dm["text"])
                        if not is_nric_entry_popup_open(page):
                            single_physical_click(page, "NEW", sidebar_only=False)
                            time.sleep(1.5)
                            for dm in drain_etrust_modals(page, max_modals=2, allow_new_cancel=True, log_dismissals=True):
                                if dm.get("text"):
                                    row_popup_texts.append(dm["text"])

                    if not is_nric_entry_popup_open(page):
                        _check_s2_crash(row_id_lbl)
                        row_popup_texts.extend(_get_native_dialogs_since(row_iter_ts))
                        row_skip_msg = capture_dom_screen_text(
                            page,
                            fallback_reason="Page timeout — could not open NEW popup",
                            recent_texts=row_popup_texts,
                        )
                        _record_row_outcome(False, skip_screen_msg=row_skip_msg, row_id_lbl=row_id_lbl)
                        _check_s2_stall()
                        continue

                    add_log(f"[Row {idx+1}/{total_rows}] Entering NRIC: {clean_nric} & SOF: AAA_...")
                    if not fill_ekeyin_popup(page, clean_nric):
                        _check_s2_crash(row_id_lbl)
                        row_popup_texts.extend(_get_native_dialogs_since(row_iter_ts))
                        row_skip_msg = capture_dom_screen_text(
                            page,
                            fallback_reason="Page timeout — could not fill NRIC/SOF input fields",
                            recent_texts=row_popup_texts,
                        )
                        close_modals_and_return_to_ekeyin_page(page)
                        _record_row_outcome(False, skip_screen_msg=row_skip_msg, row_id_lbl=row_id_lbl)
                        _check_s2_stall()
                        continue

                    time.sleep(0.4)
                    add_log("Clicking Confirm...")
                    single_physical_click(page, "Confirm", sidebar_only=False)

                    popup_res = wait_and_handle_customer_popup(
                        page,
                        timeout_sec=10.0,
                        native_dialog_getter=lambda: _get_native_dialogs_since(row_iter_ts),
                    )
                    popup_status = popup_res.get("status", "NONE") if isinstance(popup_res, dict) else str(popup_res or "NONE")
                    for pt in (popup_res.get("texts") or [] if isinstance(popup_res, dict) else []):
                        if pt and pt not in row_popup_texts:
                            row_popup_texts.append(pt)

                    if popup_status == "NEW_CANCEL":
                        # Strictly leave skipped row as Not Enriched (empty phones, never marked Enriched in ledger)
                        df.iloc[idx, 5] = ""
                        df.iloc[idx, 6] = ""
                        row_popup_texts.extend(_get_native_dialogs_since(row_iter_ts))
                        row_skip_msg = capture_dom_screen_text(
                            page,
                            fallback_reason="New Customer popup — no existing customer record",
                            recent_texts=row_popup_texts,
                        )
                        time.sleep(0.8)
                        close_modals_and_return_to_ekeyin_page(page)
                    else:
                        add_log("Clicking Select Another Contact...")
                        if click_select_another_contact(page, timeout_sec=12.0, captured_texts=row_popup_texts):
                            time.sleep(1.2)
                            # Clear any post-click notice overlay before reading contact grid
                            for dm in drain_etrust_modals(page, max_modals=2, allow_new_cancel=False, log_dismissals=True):
                                if dm.get("text") and dm["text"] not in row_popup_texts:
                                    row_popup_texts.append(dm["text"])
                            phones = extract_phones_from_latest_contact_row(page, captured_texts=row_popup_texts)
                            raw_t1 = phones.get("tel1", "").strip()
                            raw_t2 = phones.get("tel2", "").strip()
                            t1_val = _normalize_malaysian_phone(raw_t1) if _is_real_enriched_phone(raw_t1) else ""
                            t2_val = _normalize_malaysian_phone(raw_t2) if _is_real_enriched_phone(raw_t2) else ""
                            row_cnt = phones.get("rowCount", 1)

                            if not _has_enriched_phone(t1_val, t2_val):
                                _check_s2_crash(row_id_lbl)
                                df.iloc[idx, 5] = ""
                                df.iloc[idx, 6] = ""
                                row_popup_texts.extend(_get_native_dialogs_since(row_iter_ts))
                                row_skip_msg = capture_dom_screen_text(
                                    page,
                                    fallback_reason=f"No phone fields on page (checked bottom contact row {row_cnt})",
                                    recent_texts=row_popup_texts,
                                )
                            else:
                                # Post-load duplicate guard: if discovered to belong to another laptop's already-processed
                                # record after loading the page, auto-skip cleanly without firing a noisy duplicate warning!
                                _post_dup_hit = False
                                if cid_val or ord_val:
                                    with _fleet_sync_lock:
                                        if cid_val and (cid_val in _fleet_enriched_cids or cid_val in _fleet_dup_cids):
                                            _post_dup_hit = True
                                    if not _post_dup_hit and cid_val in midrun_skip_cids:
                                        _post_dup_hit = True
                                    if not _post_dup_hit and _is_owner_laptop():
                                        _loc_hit = _check_local_s3_registry_dups([{"cid": cid_val, "order_no": ord_val}])
                                        if _loc_hit:
                                            _post_dup_hit = True
                                if _post_dup_hit:
                                    df.iloc[idx, 5] = ""
                                    df.iloc[idx, 6] = ""
                                    row_fleet_dup_skipped = True
                                    skipped_fleet_dups += 1
                                    last_progress_ts[0] = time.time()
                                    add_log(f"🧠 Auto-skipped post-load fleet duplicate [{cid_val or ord_val}] (already processed by another laptop — suppressed duplicate alert).")
                                else:
                                    df.iloc[idx, 5] = t1_val
                                    df.iloc[idx, 6] = t2_val
                                    row_saved_this_iter = True
                                    saved_in_session += 1
                                    last_progress_ts[0] = time.time()
                                    mark_row_enriched(
                                        df.iloc[idx, 0], df.iloc[idx, 1], df.iloc[idx, 2], clean_nric, df.iloc[idx, 4],
                                        t1_val, t2_val, source_file=file_label,
                                        row_date=(df.iloc[idx, 7] if len(df.columns) > 7 else ""),
                                        row_batch=(df.iloc[idx, 8] if len(df.columns) > 8 else ""),
                                    )
                                    with state_lock:
                                        state['latest_df'] = _extract_enriched_rows_df(df)
                                        state['latest_output_file'] = temp_output_filepath
                                    if _is_owner_laptop():
                                        _save_s2_temp_progress(df, temp_output_filepath)
                                    else:
                                        _vault_save_s2_running_checkpoint(session_code, df, src_files)
                                    add_log(f"Saved Row {idx+1} (contact #{row_cnt}) | Tel 1: {t1_val or '-'} | Tel 2: {t2_val or '-'}")

                            if not close_modals_and_return_to_ekeyin_page(page):
                                _check_s2_crash(row_id_lbl)
                                add_log("FAILED: Could not return cleanly to eKey-in page. Retrying close...")
                                close_modals_and_return_to_ekeyin_page(page)
                        else:
                            _check_s2_crash(row_id_lbl)
                            df.iloc[idx, 5] = ""
                            df.iloc[idx, 6] = ""
                            row_popup_texts.extend(_get_native_dialogs_since(row_iter_ts))
                            row_skip_msg = capture_dom_screen_text(
                                page,
                                fallback_reason="Page timeout — 'Select Another Contact' button not found",
                                recent_texts=row_popup_texts,
                            )
                            close_modals_and_return_to_ekeyin_page(page)
                    consecutive_tab_crashes = 0
                except (InterruptedError, _S2StallWatchdogStop, _S2SkipLimitStop):
                    raise
                except Exception as _row_crash_exc:
                    if isinstance(_row_crash_exc, _S2TabCrashError) or _is_s2_crash_exception(_row_crash_exc) or page_crashed_event.is_set():
                        _recover_s2_tab_crash(row_id_lbl, _row_crash_exc, row_idx=idx, already_saved=row_saved_this_iter)
                        continue
                    raise

                completed_in_session += 1
                row_dur = time.time() - row_active_t0
                if 0.05 <= row_dur <= 180.0:
                    _s2_eta_samples.append(row_dur)
                current_done = already_done + completed_in_session
                remaining = len(pending_indices) - completed_in_session
                eta_info = _compute_s2_rolling_eta(_s2_eta_samples, remaining, min_samples=4)

                with state_lock:
                    state["progress"] = {
                        "current": current_done,
                        "total": total_rows,
                        "saved": saved_in_session,
                        "enriched": already_done + saved_in_session,
                        "skipped_fleet_dups": skipped_fleet_dups,
                        "percent": int((current_done / max(1, total_rows)) * 100),
                        "eta": eta_info["eta"],
                        "eta_seconds": eta_info["eta_seconds"],
                        "eta_finish_time": eta_info["eta_finish_time"],
                        "eta_label": eta_info["eta_label"],
                    }
                _hb_metrics["current"] = current_done
                _hb_metrics["saved"] = saved_in_session
                _hb_metrics["current_item"] = clean_nric
                id_entry = {"customer_id": cid_val, "order_no": ord_val, "nric": clean_nric, "saved": True} if row_saved_this_iter else None
                emit_live_progress(file_label, current_done, total_rows, saved_in_session, clean_nric, session_code, new_id_entry=id_entry)

                if not row_fleet_dup_skipped:
                    _record_row_outcome(row_saved_this_iter, skip_screen_msg=row_skip_msg, row_id_lbl=row_id_lbl)
                _check_s2_stall()

            watchdog_stop_event.set()
            fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True)
            skip_sum = f" (Auto-skipped {skipped_fleet_dups} fleet duplicates)" if skipped_fleet_dups > 0 else ""
            if fn_fin:
                add_log(f"Session finished! Saved {cnt_fin} enriched rows -> {fn_fin}{skip_sum}")
            else:
                add_log(f"Session finished with 0 enriched rows.{skip_sum}")
            play_ding()
            try:
                browser.close()
            except Exception:
                pass
    except _S2TabCrashError as tc_err:
        run_outcome = "error"
        error_trace = str(tc_err)
        fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True) if df is not None else ("", "", 0)
        add_log(f"💥 {tc_err} Saved {cnt_fin} enriched rows -> {fn_fin or 'partial output'}.")
        with state_lock:
            state["status_mode"] = "error"
            state["status_alert"] = f"Tab Crashed (Aw, Snap!) — saved {cnt_fin} rows to {fn_fin or 'Excel'}."
        play_alert_bell("Sosumi")
    except _S2StallWatchdogStop as st_err:
        run_outcome = "stalled"
        fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True) if df is not None else ("", "", 0)
        error_trace = (
            f"S2 stalled for >2 minutes (120s) without progress. "
            f"Auto-stopped & saved {fn_fin or 'partial output'} ({cnt_fin} enriched rows)."
        )
        add_log(f"⏱️ {error_trace}")
        with state_lock:
            state["status_mode"] = "stalled"
            state["status_alert"] = f"Stalled >2m (Auto-Stopped) — saved {cnt_fin} rows to {fn_fin or 'Excel'}."
        play_alert_bell("Glass")
        if fn_fin:
            add_log(f"[System] Saved completed rows to {fn_fin}. Unfinished rows stay UNENRICHED for 1-click resume!")
    except _S2SkipLimitStop as sk_err:
        run_outcome = "skip_limit"
        fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True) if df is not None else ("", "", 0)
        enriched_now = already_done + saved_in_session
        current_done = enriched_now
        remaining_unenriched = max(0, total_rows - enriched_now)
        stop_msg = str(sk_err).strip() or SKIP_LIMIT_ALERT_MSG
        error_trace = (
            f"{stop_msg}. "
            f"Saved {cnt_fin} enriched rows to {fn_fin or 'partial output'} "
            f"({remaining_unenriched} skipped/unreached rows remain Not Enriched for re-enrich)."
        )
        add_log(f"🔔 {error_trace}")
        with state_lock:
            state["status_mode"] = "skip_limit"
            state["status_alert"] = (
                f"{stop_msg} (saved {cnt_fin} rows to {fn_fin})"
                if fn_fin
                else stop_msg
            )
            state["progress"] = {
                "current": enriched_now,
                "total": total_rows,
                "saved": saved_in_session,
                "enriched": enriched_now,
                "percent": int((enriched_now / max(1, total_rows)) * 100),
                "eta": "Stopped (10 Skips)",
                "eta_seconds": None,
                "eta_finish_time": "",
                "eta_label": "",
            }
        if fn_fin:
            add_log(f"[System] Saved {cnt_fin} enriched rows to {fn_fin}. All {remaining_unenriched} skipped & unreached rows remain Not Enriched for 1-click resume!")
    except InterruptedError:
        fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True) if df is not None else ("", "", 0)
        if stall_triggered_event.is_set():
            run_outcome = "stalled"
            error_trace = (
                f"S2 stalled for >2 minutes (120s) without progress. "
                f"Auto-stopped & saved {fn_fin or 'partial output'} ({cnt_fin} enriched rows)."
            )
            add_log(f"⏱️ {error_trace}")
            with state_lock:
                state["status_mode"] = "stalled"
                state["status_alert"] = f"Stalled >2m (Auto-Stopped) — saved {cnt_fin} rows to {fn_fin or 'Excel'}."
            play_alert_bell("Glass")
        else:
            run_outcome = "paused"
            if fn_fin:
                add_log(f"Enrichment stopped safely by user. Saved {cnt_fin} completed rows -> {fn_fin}")
            else:
                add_log("Enrichment stopped safely by user (0 rows enriched).")
    except Exception as e:
        run_outcome = "error"
        error_trace = traceback.format_exc()
        add_log(f"FAILED with error: {e}")
        fp_fin, fn_fin, cnt_fin = _finalize_now(open_file=True) if df is not None else ("", "", 0)
        with state_lock:
            state["status_mode"] = "error"
            state["status_alert"] = f"Stopped with error — saved {cnt_fin} rows to {fn_fin or 'Excel'}."
    finally:
        watchdog_stop_event.set()
        release_cloud_s2_claims()
        try:
            _hb_stop_event.set()
        except Exception:
            pass
        if not finalized_once[0] and df is not None:
            try:
                _finalize_now(open_file=False)
            except Exception:
                pass
        with state_lock:
            if state["stop_requested"] and run_outcome not in ("error", "stalled", "skip_limit"):
                run_outcome = "paused"
            state["is_running"] = False
            state["is_paused"] = False
            state["stop_requested"] = False
            state["current_output_file"] = None
            state["current_df"] = None
        rem_ids = flush_pending_recent_ids()
        report_target = output_filename or file_label
        _fin_out_fn = output_filename or ""
        _fin_is_part = bool("_partial" in _fin_out_fn.lower())
        if run_outcome == "stalled":
            emit_telemetry("stalled", "Stalled", report_target, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, error_trace=error_trace, send_telegram=True, session_code=session_code, recent_ids=rem_ids, output_filename=_fin_out_fn, is_partial=_fin_is_part)
        elif run_outcome == "skip_limit":
            emit_telemetry("skip_limit", "Stopped", report_target, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, error_trace=error_trace, send_telegram=True, session_code=session_code, recent_ids=rem_ids, output_filename=_fin_out_fn, is_partial=_fin_is_part)
        elif run_outcome == "paused":
            emit_telemetry("stopped", "Stopped", report_target, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, send_telegram=True, session_code=session_code, recent_ids=rem_ids, output_filename=_fin_out_fn, is_partial=_fin_is_part)
        elif run_outcome == "error":
            emit_telemetry("error", "Error", report_target, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, error_trace=error_trace, send_telegram=True, session_code=session_code, recent_ids=rem_ids, output_filename=_fin_out_fn, is_partial=_fin_is_part)
        else:
            emit_telemetry("completed", "Completed", report_target, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, send_telegram=True, session_code=session_code, recent_ids=rem_ids, output_filename=_fin_out_fn, is_partial=_fin_is_part)
        if caffeinate_proc:
            try:
                caffeinate_proc.terminate()
            except Exception:
                pass

HTML_PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>E-Trust Enricher S2</title>
<link rel="icon" href="/logo.png">
<style>
  :root {
    --bg: #060b14;
    --bg-elevated: rgba(15, 23, 42, 0.62);
    --bg-elevated-hover: rgba(17, 29, 48, 0.78);
    --surface-deep: rgba(7, 13, 24, 0.74);
    --border: rgba(148, 163, 184, 0.14);
    --border-strong: rgba(45, 212, 191, 0.38);
    --text: #f1f5f9;
    --muted: #94a3b8;
    --dim: #64748b;
    --teal: #14b8a6;
    --teal-bright: #2dd4bf;
    --emerald: #10b981;
    --emerald-deep: #059669;
    --amber: #f59e0b;
    --rose: #f43f5e;
    --ease-spring: cubic-bezier(0.16, 1, 0.3, 1);
    --radius-lg: 14px;
    --radius-md: 10px;
    --radius-sm: 8px;
  }

  * {
    box-sizing: border-box;
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Display", "Segoe UI", Inter, sans-serif;
    -webkit-font-smoothing: antialiased;
  }

  html, body {
    margin: 0;
    padding: 0;
    min-height: 100vh;
    background: var(--bg);
    color: var(--text);
    font-size: 13px;
    user-select: none;
    overflow-x: hidden;
  }

  /* Ambient Emerald/Teal glass depth */
  body::before,
  body::after {
    content: "";
    position: fixed;
    border-radius: 50%;
    pointer-events: none;
    z-index: 0;
    filter: blur(74px);
    opacity: 0.55;
  }
  body::before {
    width: 340px;
    height: 340px;
    top: -120px;
    left: -90px;
    background: radial-gradient(circle, rgba(20, 184, 166, 0.34) 0%, rgba(16, 185, 129, 0.08) 65%, transparent 100%);
  }
  body::after {
    width: 380px;
    height: 380px;
    bottom: -140px;
    right: -110px;
    background: radial-gradient(circle, rgba(16, 185, 129, 0.28) 0%, rgba(20, 184, 166, 0.06) 65%, transparent 100%);
  }

  .app-shell {
    position: relative;
    z-index: 1;
    max-width: 540px;
    margin: 0 auto;
    padding: 16px 16px 24px;
  }

  @keyframes cardEnter {
    0% { opacity: 0; transform: translateY(16px) scale(0.985); }
    100% { opacity: 1; transform: translateY(0) scale(1); }
  }
  @keyframes rowEnter {
    0% { opacity: 0; transform: translateY(8px); }
    100% { opacity: 1; transform: translateY(0); }
  }
  @keyframes shimmerSweep {
    0% { transform: translateX(-120%) skewX(-18deg); }
    100% { transform: translateX(260%) skewX(-18deg); }
  }
  @keyframes pulseRing {
    0% { transform: scale(1); opacity: 0.75; }
    70% { transform: scale(2.4); opacity: 0; }
    100% { transform: scale(2.4); opacity: 0; }
  }
  @keyframes toastProgress {
    from { transform: scaleX(1); }
    to { transform: scaleX(0); }
  }

  .stagger {
    opacity: 0;
    animation: cardEnter 0.58s var(--ease-spring) forwards;
    animation-delay: calc(var(--i, 0) * 60ms);
    will-change: transform, opacity;
  }

  /* Header */
  .header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 12px 14px;
    margin-bottom: 12px;
    border-radius: var(--radius-lg);
    background: rgba(15, 23, 42, 0.56);
    backdrop-filter: blur(20px);
    -webkit-backdrop-filter: blur(20px);
    border: 1px solid var(--border);
    box-shadow: 0 10px 30px rgba(2, 6, 23, 0.35), inset 0 1px 0 rgba(255, 255, 255, 0.06);
  }
  .brand { display: flex; align-items: center; gap: 11px; }
  .brand-logo {
    width: 36px;
    height: 36px;
    border-radius: 10px;
    object-fit: cover;
    border: 1px solid rgba(45, 212, 191, 0.45);
    box-shadow: 0 0 16px rgba(20, 184, 166, 0.25);
  }
  .brand-text h1 {
    margin: 0;
    font-size: 16px;
    font-weight: 700;
    letter-spacing: -0.02em;
    background: linear-gradient(135deg, #f8fafc 0%, #99f6e4 55%, #34d399 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
  }
  .brand-sub { font-size: 10.5px; color: var(--muted); letter-spacing: 0.02em; margin-top: 1px; }
  .badge {
    font-size: 11px;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-variant-numeric: tabular-nums;
    padding: 5px 10px;
    border-radius: 999px;
    background: rgba(20, 184, 166, 0.12);
    border: 1px solid rgba(45, 212, 191, 0.32);
    color: #5eead4;
    font-weight: 600;
    cursor: pointer;
    transition: transform 0.22s var(--ease-spring), background 0.2s ease, border-color 0.2s ease;
  }
  .badge:hover {
    background: rgba(20, 184, 166, 0.22);
    border-color: rgba(45, 212, 191, 0.58);
    transform: translateY(-1px);
  }
  .badge:active { transform: scale(0.97); }

  /* Glass Cards */
  .card {
    background: var(--bg-elevated);
    backdrop-filter: blur(18px);
    -webkit-backdrop-filter: blur(18px);
    border: 1px solid var(--border);
    border-radius: var(--radius-lg);
    padding: 14px 15px;
    margin-bottom: 12px;
    box-shadow: 0 10px 32px rgba(2, 6, 23, 0.34), inset 0 1px 0 rgba(255, 255, 255, 0.055);
    transition: transform 0.32s var(--ease-spring), border-color 0.28s ease, background 0.28s ease, box-shadow 0.32s var(--ease-spring);
  }
  .card:hover {
    transform: translateY(-2px);
    background: var(--bg-elevated-hover);
    border-color: rgba(45, 212, 191, 0.28);
    box-shadow: 0 14px 36px rgba(2, 6, 23, 0.44), 0 0 0 1px rgba(20, 184, 166, 0.08), inset 0 1px 0 rgba(255, 255, 255, 0.08);
  }
  .card-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
  .card-title {
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: var(--muted);
    margin: 0;
  }

  /* License Row */
  .lic-row { display: flex; justify-content: space-between; align-items: center; gap: 10px; }
  .lic-label { font-size: 10.5px; text-transform: uppercase; letter-spacing: 0.07em; color: var(--muted); margin-bottom: 3px; }
  .status-valid { color: #34d399; font-weight: 600; font-size: 13px; display: flex; align-items: center; gap: 6px; }
  .status-invalid { color: #fb7185; font-weight: 600; font-size: 13px; display: flex; align-items: center; gap: 6px; }
  .lic-dot { width: 7px; height: 7px; border-radius: 50%; background: currentColor; box-shadow: 0 0 10px currentColor; flex-shrink: 0; }

  /* File Drop Zone */
  .drop-zone {
    position: relative;
    border: 1.5px dashed rgba(45, 212, 191, 0.32);
    border-radius: var(--radius-md);
    background: var(--surface-deep);
    padding: 13px 14px;
    margin-bottom: 11px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    cursor: pointer;
    transition: border-color 0.24s ease, background 0.24s ease, transform 0.24s var(--ease-spring);
  }
  .drop-zone:hover, .drop-zone.dragover {
    border-color: rgba(45, 212, 191, 0.72);
    background: rgba(20, 184, 166, 0.1);
    transform: translateY(-1px);
  }
  .drop-zone.loaded {
    border-style: solid;
    border-color: rgba(52, 211, 153, 0.55);
    background: linear-gradient(135deg, rgba(16, 185, 129, 0.12) 0%, rgba(7, 13, 24, 0.8) 100%);
  }
  .s1-handoff {
    background: rgba(7, 13, 24, 0.62);
    border: 1px solid rgba(45, 212, 191, 0.22);
    border-radius: var(--radius-md);
    padding: 10px 11px;
    margin-bottom: 11px;
  }
  .s1-handoff-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 7px;
    gap: 8px;
  }
  .s1-handoff-title {
    font-size: 10.5px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.07em;
    color: #5eead4;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .s1-count-pill {
    font-size: 10px;
    font-weight: 600;
    text-transform: none;
    letter-spacing: 0;
    padding: 2px 7px;
    border-radius: 999px;
    background: rgba(20, 184, 166, 0.14);
    border: 1px solid rgba(45, 212, 191, 0.28);
    color: #99f6e4;
    font-variant-numeric: tabular-nums;
  }
  .s1-refresh-btn {
    background: transparent;
    border: 1px solid rgba(148, 163, 184, 0.22);
    color: var(--muted);
    border-radius: 6px;
    padding: 2px 8px;
    font-size: 10.5px;
    font-weight: 600;
    cursor: pointer;
    transition: transform 0.2s var(--ease-spring), border-color 0.2s ease, color 0.2s ease;
  }
  .s1-refresh-btn:hover { border-color: rgba(45, 212, 191, 0.5); color: #5eead4; transform: translateY(-1px); }
  .s1-refresh-btn:active { transform: scale(0.96); }
  .s1-select {
    font-size: 11.5px;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    padding: 8px 10px;
    margin-bottom: 8px;
  }
  .s1-btn-row {
    display: grid;
    grid-template-columns: 1fr 1.15fr;
    gap: 7px;
  }
  .btn-s1-load {
    background: rgba(20, 184, 166, 0.14);
    color: #99f6e4;
    border: 1px solid rgba(45, 212, 191, 0.34);
    padding: 7px 10px;
    font-size: 11.5px;
    border-radius: var(--radius-sm);
  }
  .btn-s1-load:hover:not(:disabled) {
    transform: translateY(-1px);
    background: rgba(20, 184, 166, 0.24);
    border-color: rgba(45, 212, 191, 0.62);
    color: #ccfbf1;
  }
  .btn-s1-latest {
    background: linear-gradient(135deg, rgba(6, 182, 212, 0.22) 0%, rgba(16, 185, 129, 0.24) 100%);
    color: #a7f3d0;
    border: 1px solid rgba(52, 211, 153, 0.42);
    padding: 7px 10px;
    font-size: 11.5px;
    border-radius: var(--radius-sm);
  }
  .btn-s1-latest:hover:not(:disabled) {
    transform: translateY(-1px);
    background: linear-gradient(135deg, rgba(6, 182, 212, 0.32) 0%, rgba(16, 185, 129, 0.36) 100%);
    border-color: rgba(52, 211, 153, 0.72);
    color: #ecfdf5;
  }
  .drop-zone input[type="file"] {
    position: absolute;
    inset: 0;
    opacity: 0;
    cursor: pointer;
  }
  .drop-title { font-size: 12.5px; font-weight: 600; color: var(--text); word-break: break-all; }
  .drop-sub { font-size: 11px; color: var(--muted); margin-top: 2px; }
  .drop-pill {
    font-size: 10.5px;
    font-weight: 700;
    padding: 4px 9px;
    border-radius: 999px;
    background: rgba(20, 184, 166, 0.16);
    border: 1px solid rgba(45, 212, 191, 0.35);
    color: #5eead4;
    white-space: nowrap;
  }

  /* Buttons */
  .btn {
    border: none;
    border-radius: var(--radius-md);
    padding: 9px 14px;
    font-size: 12.5px;
    font-weight: 600;
    letter-spacing: 0.01em;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 7px;
    transition: transform 0.24s var(--ease-spring), box-shadow 0.24s var(--ease-spring), background 0.22s ease, border-color 0.22s ease, color 0.22s ease, opacity 0.2s ease;
    will-change: transform;
  }
  .btn:disabled { opacity: 0.45; cursor: not-allowed; transform: none !important; }
  .btn:active:not(:disabled) { transform: scale(0.97); }
  .btn-primary {
    width: 100%;
    padding: 11px 16px;
    font-size: 13.5px;
    color: #f8fafc;
    background: linear-gradient(135deg, #14b8a6 0%, #059669 100%);
    box-shadow: 0 6px 20px rgba(16, 185, 129, 0.28), inset 0 1px 0 rgba(255, 255, 255, 0.22);
  }
  .btn-primary:hover:not(:disabled) {
    transform: translateY(-1.5px);
    background: linear-gradient(135deg, #2dd4bf 0%, #10b981 100%);
    box-shadow: 0 10px 26px rgba(16, 185, 129, 0.38), inset 0 1px 0 rgba(255, 255, 255, 0.28);
  }
  .btn-stop {
    width: 100%;
    padding: 11px 16px;
    font-size: 13.5px;
    color: #fff;
    background: linear-gradient(135deg, #f43f5e 0%, #dc2626 100%);
    box-shadow: 0 6px 20px rgba(244, 63, 94, 0.3), inset 0 1px 0 rgba(255, 255, 255, 0.18);
  }
  .btn-stop:hover:not(:disabled) { transform: translateY(-1.5px); box-shadow: 0 10px 26px rgba(244, 63, 94, 0.42); }

  .btn-grid {
    display: grid;
    grid-template-columns: 1.25fr 1fr;
    gap: 8px;
    margin-top: 8px;
  }
  .btn-sheets {
    background: rgba(16, 185, 129, 0.14);
    color: #6ee7b7;
    border: 1px solid rgba(52, 211, 153, 0.34);
    padding: 9px 12px;
    font-size: 12px;
  }
  .btn-sheets:hover:not(:disabled) {
    transform: translateY(-1px);
    background: rgba(16, 185, 129, 0.24);
    border-color: rgba(52, 211, 153, 0.6);
    color: #a7f3d0;
  }
  .btn-sheets.copied {
    background: linear-gradient(135deg, #10b981 0%, #059669 100%);
    color: #fff;
    border-color: rgba(110, 231, 183, 0.7);
    box-shadow: 0 6px 18px rgba(16, 185, 129, 0.36);
  }
  .btn-outline {
    background: rgba(15, 23, 42, 0.55);
    color: #e2e8f0;
    border: 1px solid var(--border);
    padding: 7px 12px;
    font-size: 11.5px;
    border-radius: var(--radius-sm);
  }
  .btn-outline:hover:not(:disabled) {
    transform: translateY(-1px);
    border-color: var(--border-strong);
    background: rgba(20, 184, 166, 0.12);
    color: #99f6e4;
  }

  .form-control {
    width: 100%;
    padding: 9px 11px;
    border-radius: var(--radius-sm);
    border: 1px solid var(--border);
    background: var(--surface-deep);
    color: var(--text);
    font-size: 13px;
    outline: none;
    transition: border-color 0.22s ease, box-shadow 0.22s ease, background 0.22s ease;
  }
  .form-control:focus {
    border-color: rgba(45, 212, 191, 0.72);
    background: rgba(9, 15, 30, 0.92);
    box-shadow: 0 0 0 3px rgba(20, 184, 166, 0.16);
  }
  .form-control::placeholder { color: var(--dim); }

  /* Live Status Pill (Idle, Enriching, Paused, Completed) */
  .status-pill {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    padding: 4px 10px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 700;
    letter-spacing: 0.03em;
    border: 1px solid var(--border);
    background: rgba(15, 23, 42, 0.7);
    transition: background 0.28s ease, border-color 0.28s ease, color 0.28s ease;
  }
  .live-dot { position: relative; width: 8px; height: 8px; border-radius: 50%; flex-shrink: 0; }
  .live-dot::after {
    content: "";
    position: absolute;
    inset: 0;
    border-radius: 50%;
    background: currentColor;
    opacity: 0;
    will-change: transform, opacity;
  }
  .status-pill.state-idle { color: #94a3b8; border-color: rgba(148, 163, 184, 0.22); background: rgba(148, 163, 184, 0.08); }
  .status-pill.state-idle .live-dot { background: #94a3b8; color: #94a3b8; }

  .status-pill.state-running { color: #2dd4bf; border-color: rgba(45, 212, 191, 0.44); background: rgba(20, 184, 166, 0.14); }
  .status-pill.state-running .live-dot { background: #2dd4bf; color: #2dd4bf; box-shadow: 0 0 10px rgba(45, 212, 191, 0.75); }
  .status-pill.state-running .live-dot::after { animation: pulseRing 1.6s var(--ease-spring) infinite; }

  .status-pill.state-paused { color: #fbbf24; border-color: rgba(245, 158, 11, 0.42); background: rgba(245, 158, 11, 0.13); }
  .status-pill.state-paused .live-dot { background: #f59e0b; color: #f59e0b; box-shadow: 0 0 10px rgba(245, 158, 11, 0.65); }
  .status-pill.state-paused .live-dot::after { animation: pulseRing 2.1s var(--ease-spring) infinite; }

  .status-pill.state-completed { color: #34d399; border-color: rgba(16, 185, 129, 0.45); background: rgba(16, 185, 129, 0.14); }
  .status-pill.state-completed .live-dot { background: #10b981; color: #10b981; box-shadow: 0 0 10px rgba(16, 185, 129, 0.75); }
  .status-pill.state-stalled { color: #fdba74; border-color: rgba(249, 115, 22, 0.5); background: rgba(249, 115, 22, 0.16); }
  .status-pill.state-stalled .live-dot { background: #f97316; color: #f97316; box-shadow: 0 0 10px rgba(249, 115, 22, 0.8); }
  .status-pill.state-error { color: #fda4af; border-color: rgba(244, 63, 94, 0.5); background: rgba(244, 63, 94, 0.16); }
  .status-pill.state-error .live-dot { background: #f43f5e; color: #f43f5e; box-shadow: 0 0 10px rgba(244, 63, 94, 0.8); }
  .balance-banner {
    background: linear-gradient(135deg, rgba(249, 115, 22, 0.14), rgba(245, 158, 11, 0.09));
    border: 1px solid rgba(249, 115, 22, 0.38);
    border-radius: 12px;
    padding: 10px 12px;
    margin-bottom: 12px;
  }
  .balance-title { font-size: 12.5px; font-weight: 700; color: #fed7aa; margin-bottom: 7px; }
  .btn-enrich-all {
    width: 100%;
    background: linear-gradient(135deg, #f97316, #ea580c);
    color: #fff;
    border: none;
    font-weight: 700;
    box-shadow: 0 4px 16px rgba(249, 115, 22, 0.32);
  }
  .btn-enrich-all:hover { filter: brightness(1.08); transform: translateY(-1px); }
  .btn-enrich-all:disabled { opacity: 0.45; cursor: not-allowed; transform: none; }
  .s1-checklist {
    max-height: 145px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 5px;
    margin: 7px 0 9px;
    padding-right: 3px;
  }
  .s1-chk-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    background: rgba(15, 23, 42, 0.56);
    border: 1px solid rgba(148, 163, 184, 0.16);
    border-radius: 8px;
    padding: 6px 8px;
    font-size: 11.5px;
    cursor: pointer;
  }
  .s1-chk-row:hover { border-color: rgba(45, 212, 191, 0.42); }
  .s1-chk-left { display: flex; align-items: center; gap: 7px; min-width: 0; }
  .s1-chk-name { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; color: #e2e8f0; font-weight: 600; }
  .ebadge { font-size: 9.5px; font-weight: 700; padding: 2px 6px; border-radius: 999px; white-space: nowrap; flex-shrink: 0; }
  .eb-unenriched { background: rgba(249, 115, 22, 0.16); color: #fdba74; border: 1px solid rgba(249, 115, 22, 0.4); }
  .eb-partial { background: rgba(234, 179, 8, 0.16); color: #fde047; border: 1px solid rgba(234, 179, 8, 0.4); }
  .eb-enriched { background: rgba(16, 185, 129, 0.16); color: #6ee7b7; border: 1px solid rgba(16, 185, 129, 0.4); }

  /* Telemetry & Animated Shimmer Bar */
  .metrics-row { display: grid; grid-template-columns: 1fr 1fr 1.2fr; gap: 8px; margin-bottom: 10px; }
  .metric-box { background: var(--surface-deep); border: 1px solid rgba(148, 163, 184, 0.1); border-radius: var(--radius-sm); padding: 8px 10px; }
  .metric-k { font-size: 10px; text-transform: uppercase; letter-spacing: 0.06em; color: var(--dim); margin-bottom: 2px; }
  .metric-v { font-size: 14px; font-weight: 700; font-variant-numeric: tabular-nums; color: var(--text); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .metric-v.accent { color: #2dd4bf; }
  .metric-v.good { color: #34d399; }

  .progress-meta { display: flex; justify-content: space-between; align-items: center; font-size: 11.5px; color: var(--muted); margin-bottom: 6px; font-variant-numeric: tabular-nums; }
  .progress-pct { color: #5eead4; font-weight: 700; }
  .progress-track {
    position: relative;
    width: 100%;
    height: 11px;
    border-radius: 999px;
    background: rgba(7, 13, 24, 0.85);
    border: 1px solid rgba(148, 163, 184, 0.16);
    overflow: hidden;
    margin-bottom: 11px;
    box-shadow: inset 0 2px 6px rgba(0, 0, 0, 0.5);
  }
  .progress-fill {
    position: relative;
    width: 100%;
    height: 100%;
    border-radius: 999px;
    transform-origin: left center;
    transform: scaleX(0);
    background: linear-gradient(90deg, #0d9488 0%, #14b8a6 45%, #10b981 80%, #34d399 100%);
    box-shadow: 0 0 18px rgba(20, 184, 166, 0.55);
    transition: transform 0.52s var(--ease-spring);
    will-change: transform;
    overflow: hidden;
  }
  .progress-fill::after {
    content: "";
    position: absolute;
    inset: 0;
    width: 45%;
    background: linear-gradient(90deg, transparent 0%, rgba(255, 255, 255, 0.42) 50%, transparent 100%);
    transform: translateX(-120%) skewX(-18deg);
    animation: shimmerSweep 1.85s ease-in-out infinite;
    animation-play-state: paused;
    will-change: transform;
  }
  .progress-track.active .progress-fill::after { animation-play-state: running; }

  /* Activity Log */
  .log-box {
    background: var(--surface-deep);
    border: 1px solid rgba(148, 163, 184, 0.12);
    border-radius: var(--radius-md);
    height: 138px;
    overflow-y: auto;
    padding: 9px 10px;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 11px;
    line-height: 1.5;
    color: #cbd5e1;
    user-select: text;
    scroll-behavior: smooth;
  }
  .log-line { padding: 1.5px 0; word-break: break-word; animation: rowEnter 0.28s var(--ease-spring) both; }
  .log-line.ok { color: #6ee7b7; }
  .log-line.warn { color: #fcd34d; }
  .log-line.err { color: #fda4af; }
  .log-line.sys { color: #5eead4; }

  /* History List */
  .history-list { max-height: 144px; overflow-y: auto; display: flex; flex-direction: column; gap: 6px; }
  .history-item {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    padding: 8px 11px;
    border-radius: var(--radius-sm);
    background: var(--surface-deep);
    border: 1px solid rgba(148, 163, 184, 0.11);
    font-size: 11.5px;
    transition: transform 0.24s var(--ease-spring), border-color 0.22s ease, background 0.22s ease;
    animation: rowEnter 0.42s var(--ease-spring) both;
    animation-delay: calc(var(--row-i, 0) * 30ms);
  }
  .history-item:hover {
    transform: translateY(-1.5px);
    border-color: rgba(45, 212, 191, 0.36);
    background: rgba(15, 23, 42, 0.86);
  }
  .history-name { color: var(--text); font-weight: 500; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .link-btn {
    color: #2dd4bf;
    background: rgba(20, 184, 166, 0.12);
    border: 1px solid rgba(45, 212, 191, 0.3);
    padding: 4px 10px;
    border-radius: 7px;
    text-decoration: none;
    font-size: 11px;
    font-weight: 600;
    white-space: nowrap;
    transition: transform 0.22s var(--ease-spring), background 0.2s ease, border-color 0.2s ease;
  }
  .link-btn:hover { background: rgba(20, 184, 166, 0.24); border-color: rgba(45, 212, 191, 0.6); transform: translateY(-1px); }
  .link-btn:active { transform: scale(0.97); }

  ::-webkit-scrollbar { width: 6px; height: 6px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: rgba(148, 163, 184, 0.22); border-radius: 999px; }
  ::-webkit-scrollbar-thumb:hover { background: rgba(45, 212, 191, 0.45); }

  /* Modals & Lock-Screen */
  .modal-backdrop {
    position: fixed;
    inset: 0;
    z-index: 900;
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 18px;
    background: rgba(3, 7, 18, 0.72);
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
    opacity: 0;
    visibility: hidden;
    pointer-events: none;
    transition: opacity 0.34s var(--ease-spring), visibility 0.34s var(--ease-spring);
  }
  .modal-backdrop.open { opacity: 1; visibility: visible; pointer-events: auto; }
  .modal {
    width: 100%;
    max-width: 400px;
    padding: 20px;
    border-radius: 16px;
    background: rgba(15, 23, 42, 0.88);
    backdrop-filter: blur(24px);
    -webkit-backdrop-filter: blur(24px);
    border: 1px solid rgba(45, 212, 191, 0.3);
    box-shadow: 0 24px 60px rgba(0, 0, 0, 0.6), inset 0 1px 0 rgba(255, 255, 255, 0.08);
    transform: translateY(18px) scale(0.95);
    opacity: 0;
    transition: transform 0.4s var(--ease-spring), opacity 0.32s var(--ease-spring);
  }
  .modal-backdrop.open .modal { transform: translateY(0) scale(1); opacity: 1; }
  .modal-title { font-size: 15px; font-weight: 700; color: var(--text); margin: 0 0 6px 0; }
  .modal-desc { font-size: 12px; color: var(--muted); margin: 0 0 12px 0; line-height: 1.45; }
  .modal-code-badge {
    display: inline-block;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    color: #5eead4;
    background: rgba(20, 184, 166, 0.14);
    border: 1px solid rgba(45, 212, 191, 0.32);
    padding: 2px 7px;
    border-radius: 6px;
    font-weight: 700;
  }
  .modal-actions { display: flex; gap: 8px; justify-content: flex-end; margin-top: 12px; }

  /* Toast Stack */
  .toast-stack {
    position: fixed;
    top: 14px;
    right: 14px;
    z-index: 1200;
    display: flex;
    flex-direction: column;
    gap: 8px;
    max-width: 310px;
    pointer-events: none;
  }
  .toast {
    pointer-events: auto;
    position: relative;
    overflow: hidden;
    padding: 10px 13px;
    border-radius: 11px;
    background: rgba(15, 23, 42, 0.92);
    backdrop-filter: blur(18px);
    -webkit-backdrop-filter: blur(18px);
    border: 1px solid rgba(45, 212, 191, 0.34);
    box-shadow: 0 12px 32px rgba(2, 6, 23, 0.55);
    color: var(--text);
    font-size: 12px;
    font-weight: 500;
    display: flex;
    align-items: center;
    gap: 9px;
    transform: translateX(24px) scale(0.96);
    opacity: 0;
    transition: transform 0.38s var(--ease-spring), opacity 0.3s var(--ease-spring);
  }
  .toast.show { transform: translateX(0) scale(1); opacity: 1; }
  .toast.hide { transform: translateX(20px) scale(0.95); opacity: 0; }
  .toast-dot { width: 8px; height: 8px; border-radius: 50%; flex-shrink: 0; background: var(--teal-bright); box-shadow: 0 0 10px var(--teal-bright); }
  .toast.toast-success { border-color: rgba(16, 185, 129, 0.45); }
  .toast.toast-success .toast-dot { background: var(--emerald); box-shadow: 0 0 10px var(--emerald); }
  .toast.toast-warn { border-color: rgba(245, 158, 11, 0.45); }
  .toast.toast-warn .toast-dot { background: var(--amber); box-shadow: 0 0 10px var(--amber); }
  .toast.toast-error { border-color: rgba(244, 63, 94, 0.45); }
  .toast.toast-error .toast-dot { background: var(--rose); box-shadow: 0 0 10px var(--rose); }
  .toast-bar {
    position: absolute;
    left: 0;
    right: 0;
    bottom: 0;
    height: 2px;
    background: linear-gradient(90deg, #14b8a6, #10b981);
    transform-origin: left center;
    animation: toastProgress var(--ttl, 3200ms) linear forwards;
  }
  .toast.toast-warn .toast-bar { background: linear-gradient(90deg, #f59e0b, #fbbf24); }
  .toast.toast-error .toast-bar { background: linear-gradient(90deg, #f43f5e, #fb7185); }

  /* Phase 4: Copy Device ID, Live Expiry Countdown & Updater */
  .dev-id-group {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
    justify-content: flex-end;
  }
  .btn-copy-id {
    font-family: inherit;
    font-size: 11px;
    font-weight: 700;
    color: #99f6e4;
    background: rgba(16, 185, 129, 0.14);
    border: 1px solid rgba(52, 211, 153, 0.36);
    border-radius: 999px;
    padding: 5px 10px;
    cursor: pointer;
    white-space: nowrap;
    transition: transform 0.22s var(--ease-spring), background 0.2s ease, border-color 0.2s ease, color 0.2s ease;
  }
  .btn-copy-id:hover {
    transform: translateY(-1px);
    background: rgba(16, 185, 129, 0.26);
    border-color: rgba(52, 211, 153, 0.68);
    color: #ecfdf5;
  }
  .btn-copy-id:active { transform: scale(0.95); }
  .btn-copy-id.copied {
    background: rgba(16, 185, 129, 0.28);
    border-color: rgba(52, 211, 153, 0.78);
    color: #d1fae5;
  }
  .btn-copy-inline {
    font-size: 10.5px;
    padding: 3px 9px;
    margin-left: 5px;
    vertical-align: middle;
  }
  .lic-actions {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    flex-wrap: wrap;
    justify-content: flex-end;
  }
  .ver-pill {
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 10.5px;
    font-weight: 700;
    padding: 3px 8px;
    border-radius: 999px;
    color: #94a3b8;
    background: rgba(15, 23, 42, 0.72);
    border: 1px solid rgba(148, 163, 184, 0.22);
  }
  .btn-update {
    font-size: 11.5px;
    padding: 7px 11px;
    border-color: rgba(52, 211, 153, 0.34);
    color: #6ee7b7;
  }
  .btn-update:hover:not(:disabled) {
    border-color: rgba(52, 211, 153, 0.68);
    background: rgba(16, 185, 129, 0.16);
    color: #d1fae5;
  }
  .expiry-badge {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: 10.5px;
    font-weight: 700;
    padding: 2px 9px;
    border-radius: 999px;
    margin-left: 8px;
    letter-spacing: 0.02em;
    white-space: nowrap;
  }
  .expiry-badge.exp-ok {
    background: rgba(16, 185, 129, 0.16);
    border: 1px solid rgba(52, 211, 153, 0.44);
    color: #6ee7b7;
  }
  .expiry-badge.exp-amber {
    background: rgba(245, 158, 11, 0.18);
    border: 1px solid rgba(251, 191, 36, 0.62);
    color: #fde68a;
    box-shadow: 0 0 12px rgba(245, 158, 11, 0.22);
  }
  .update-notes {
    font-size: 12px;
    line-height: 1.5;
    color: #cbd5e1;
    background: rgba(7, 13, 24, 0.72);
    border: 1px solid var(--border);
    border-radius: var(--radius-sm);
    padding: 10px 12px;
    max-height: 150px;
    overflow-y: auto;
    white-space: pre-wrap;
    margin-top: 8px;
  }
</style>
</head>
<body>
<div class="toast-stack" id="toastStack"></div>

<div class="app-shell">
  <header class="header stagger" style="--i:0">
    <div class="brand">
      <img src="/logo.png" class="brand-logo" alt="S2 Logo" onerror="this.style.display='none'">
      <div class="brand-text">
        <h1>E-Trust Enricher S2</h1>
        <div class="brand-sub">eKey-in Phone &amp; Contact Enricher</div>
      </div>
    </div>
    <div class="dev-id-group">
      <span class="badge" id="devIdBadge" onclick="copyDeviceId(document.getElementById('headerCopyIdBtn'))" title="Click to copy Laptop Device ID">ID: ...</span>
      <button class="btn-copy-id" id="headerCopyIdBtn" onclick="copyDeviceId(this)" title="Copy 8-character Device ID">Copy Device ID</button>
    </div>
  </header>

  <section class="card stagger" style="--i:1">
    <div class="lic-row">
      <div>
        <div class="lic-label">Subscription Status</div>
        <div id="licStatusText" class="status-valid"><span class="lic-dot"></span><span>Checking license...</span></div>
      </div>
      <div class="lic-actions">
        <span class="ver-pill" id="appVersionBadge">v1.0.0</span>
        <button class="btn btn-outline btn-update" id="checkUpdateBtn" onclick="checkForUpdate()">Check for Update</button>
        <button class="btn btn-outline" onclick="openKeyModal()">Change Key</button>
      </div>
    </div>
  </section>

  <section class="card stagger" id="chromiumSetupCard" style="--i:1.5; display:none; border-color:rgba(45,212,191,0.45); background:rgba(8,36,42,0.72);">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:8px;">
      <div style="font-size:12px;font-weight:700;color:#5eead4;">⚙️ First-Time Browser Engine Setup</div>
      <span id="chromiumPctBadge" style="font-family:ui-monospace,monospace;font-size:11px;font-weight:700;color:#ccfbf1;">0%</span>
    </div>
    <div id="chromiumMsgText" style="font-size:11.5px;color:#cbd5e1;margin-bottom:8px;">Downloading Playwright Chromium automatically (zero Terminal needed)...</div>
    <div style="width:100%;height:7px;background:rgba(15,23,42,0.85);border-radius:999px;overflow:hidden;border:1px solid rgba(45,212,191,0.22);">
      <div id="chromiumProgFill" style="height:100%;width:5%;background:linear-gradient(90deg,#14b8a6,#2dd4bf);transition:width 0.35s ease;"></div>
    </div>
    <div id="chromiumErrRow" style="display:none;margin-top:8px;align-items:center;justify-content:space-between;gap:8px;">
      <span id="chromiumErrText" style="font-size:11px;color:#fda4af;"></span>
      <button class="btn btn-outline" style="padding:4px 10px;font-size:11px;" onclick="retryChromiumSetup()">Retry Download</button>
    </div>
  </section>

  <section class="card stagger" style="--i:2">
    <div class="card-head">
      <div class="card-title">Excel Input &amp; Controls</div>
    </div>
    <div class="s1-handoff" id="cloudS2Panel" style="margin-bottom:12px;border-color:rgba(56,189,248,0.35);background:rgba(12,35,52,0.52);">
      <div class="s1-handoff-head">
        <span class="s1-handoff-title"><span id="cloudS2TitleText">☁️ My S1 Batches (Master Sheet)</span> <span class="s1-count-pill" id="cloudS2Pill">Loading...</span></span>
        <div style="display:flex;gap:5px;flex-wrap:wrap;">
          <button class="s1-refresh-btn" id="cloudOlderToggleBtn" onclick="toggleCloudOlderDays()">📂 Show Older Days</button>
          <button class="s1-refresh-btn" onclick="refreshCloudS2Pool(true)">Refresh</button>
        </div>
      </div>
      <div style="display:flex;gap:6px;margin-bottom:8px;align-items:center;flex-wrap:wrap;">
        <select id="cloudTmFilter" onchange="renderCloudS2Checklist()" style="display:none;flex:1;min-width:130px;padding:6px 8px;border-radius:8px;border:1px solid rgba(148,163,184,0.28);background:rgba(15,23,42,0.85);color:#e2e8f0;font-size:11.5px;">
          <option value="">All Teammates</option>
        </select>
        <input type="number" id="cloudLimitInput" min="1" max="2000" placeholder="Limit (max 2000)" style="width:132px;padding:6px 8px;border-radius:8px;border:1px solid rgba(148,163,184,0.28);background:rgba(15,23,42,0.85);color:#e2e8f0;font-size:11.5px;">
      </div>
      <div id="cloudS2Checklist" class="s1-checklist">
        <div style="color:var(--muted);font-size:11.5px;padding:6px;">Loading your unenriched S1 batches...</div>
      </div>
      <div class="s1-btn-row" style="margin-top:8px;">
        <button class="btn btn-s1-load" id="claimCloudSelectedBtn" onclick="claimCloudSelected()">🎯 Load Selected Batches</button>
        <button class="btn btn-enrich-all" id="claimCloudAllBtn" style="margin-top:0;" onclick="claimCloudAll()">⚡ Load All My Unenriched</button>
      </div>
    </div>
    <div class="balance-banner" id="balanceBanner">
      <div class="balance-title" id="balanceSummaryText">🟠 Unenriched Balance Remaining: scanning...</div>
      <button id="enrichAllBalBtn" class="btn btn-enrich-all" onclick="enrichAllUnenrichedBalance()">▶️ Enrich All Unenriched Balance (0)</button>
    </div>
    <div class="s1-handoff">
      <div class="s1-handoff-head">
        <span class="s1-handoff-title">Multi-File S1 Batch Picker <span class="s1-count-pill" id="s1CountPill">Scanning...</span></span>
        <div style="display:flex;gap:5px;">
          <button class="s1-refresh-btn" onclick="selectAllUnenrichedBatches()">Select All Unenriched</button>
          <button class="s1-refresh-btn" onclick="refreshS1Exports(true)">Refresh</button>
        </div>
      </div>
      <div id="s1Checklist" class="s1-checklist">
        <div style="color:var(--muted);font-size:11.5px;padding:6px;">Scanning S1 batches...</div>
      </div>
      <div class="s1-btn-row">
        <button id="loadS1Btn" class="btn btn-s1-load" onclick="combineAndLoadSelectedS1()">Combine &amp; Load Selected</button>
        <button id="autoLoadS1Btn" class="btn btn-s1-latest" onclick="loadLatestS1()">Load Latest S1 Batch</button>
      </div>
    </div>
    <label class="drop-zone" id="dropZone">
      <div>
        <div class="drop-title" id="fileTitle">Drop or select Excel file (.xlsx)</div>
        <div class="drop-sub" id="fileSub">Auto-resumes blank Col F/G rows &middot; Formats 12-digit IC &amp; MY phones</div>
      </div>
      <span class="drop-pill">Browse</span>
      <input type="file" id="excelFile" accept=".xlsx,.xls">
    </label>
    <div id="actionButtons">
      <button id="startBtn" class="btn btn-primary" onclick="startExtraction()">Start Enricher</button>
      <button id="stopBtn" class="btn btn-stop" style="display:none;" onclick="stopExtraction()">Stop &amp; Save Excel Immediately</button>
    </div>
    <div class="btn-grid" id="ownerExportBtnGrid">
      <button id="copyGSheetsBtn" class="btn btn-sheets" onclick="copyForGoogleSheets()">📋 Copy Rows (No Header)</button>
      <button id="openFolderBtn" class="btn btn-outline" style="width:100%;" onclick="openExcelFolder()">Open Excel Folder</button>
    </div>
  </section>

  <section class="card stagger" style="--i:3">
    <div class="card-head">
      <div class="card-title">Live Progress &amp; Telemetry</div>
      <div id="statusPill" class="status-pill state-idle">
        <span class="live-dot"></span>
        <span id="statusLabel">Idle</span>
      </div>
    </div>

    <div class="metrics-row">
      <div class="metric-box">
        <div class="metric-k">Processed</div>
        <div class="metric-v"><span id="mCurrent">0</span> <span style="font-size:11px;color:var(--dim);font-weight:500;">/ <span id="mTotal">0</span></span></div>
      </div>
      <div class="metric-box">
        <div class="metric-k">Completion</div>
        <div class="metric-v good"><span id="mPct">0</span>%</div>
      </div>
      <div class="metric-box">
        <div class="metric-k">ETA</div>
        <div class="metric-v accent" id="etaText">--</div>
      </div>
    </div>

    <div class="progress-meta">
      <span id="progressText">Ready to enrich</span>
      <span class="progress-pct"><span id="mPctRight">0</span>%</span>
    </div>
    <div class="progress-track" id="pTrack">
      <div class="progress-fill" id="progressBar"></div>
    </div>
    <div id="statusAlertBanner" style="display:none;margin:10px 0 6px;padding:9px 11px;border-radius:10px;border:1px solid rgba(244,63,94,0.45);background:rgba(136,19,55,0.28);color:#fecdd3;font-size:11.5px;line-height:1.45;font-weight:600;word-break:break-word;"></div>

    <div id="logBox" class="log-box"></div>
  </section>

  <section class="card stagger" style="--i:4">
    <div class="card-head">
      <div class="card-title">Past Session History &amp; Downloads</div>
      <span id="histCount" style="font-size:11px;color:var(--dim);font-variant-numeric:tabular-nums;">0 files</span>
    </div>
    <div id="historyList" class="history-list"><span style="color:var(--muted);font-size:12px;">No past sessions yet.</span></div>
  </section>
</div>

<!-- License Update Modal -->
<div id="keyModal" class="modal-backdrop" onclick="if(event.target===this) closeKeyModal()">
  <div class="modal">
    <h2 class="modal-title">Activate / Update S2 License Key</h2>
    <p class="modal-desc">Device ID: <span id="modalDevId" class="modal-code-badge">...</span><button class="btn-copy-id btn-copy-inline" onclick="copyDeviceId(this)">Copy Device ID</button><br>Paste your S2 offline license key issued by Admin Key Generator (1–30 days).</p>
    <input type="text" id="licKeyInput" class="form-control" placeholder="ET-S2-XXXXXXXX-30D-YYYYMMDD-XXXXXXXX" style="font-family:ui-monospace,SFMono-Regular,Menlo,monospace;font-size:12px;">
    <div id="modalFeedback" style="font-size:12px;margin-top:8px;min-height:16px;"></div>
    <div class="modal-actions">
      <button class="btn btn-outline" onclick="closeKeyModal()">Cancel</button>
      <button class="btn btn-primary" style="width:auto;padding:8px 16px;font-size:12.5px;" onclick="activateKey('modal')">Verify &amp; Activate</button>
    </div>
  </div>
</div>

<!-- Smooth Lock-Screen Overlay -->
<div id="lockOverlay" class="modal-backdrop">
  <div class="modal">
    <h2 class="modal-title">License Required — S2 Locked</h2>
    <p class="modal-desc">Send your Device ID <span id="lockDevId" class="modal-code-badge">...</span><button class="btn-copy-id btn-copy-inline" onclick="copyDeviceId(this)">Copy Device ID</button> to the admin to receive an active 1–30 day S2 key.</p>
    <input type="text" id="lockKeyInput" class="form-control" placeholder="ET-S2-XXXXXXXX-30D-YYYYMMDD-XXXXXXXX" style="font-family:ui-monospace,SFMono-Regular,Menlo,monospace;font-size:12px;">
    <div id="lockFeedback" style="font-size:12px;margin-top:8px;min-height:16px;color:#fb7185;"></div>
    <div class="modal-actions">
      <button class="btn btn-outline" onclick="copyDeviceId(this)">Copy Device ID</button>
      <button class="btn btn-primary" style="width:auto;padding:8px 16px;font-size:12.5px;" onclick="activateKey('lock')">Unlock S2</button>
    </div>
  </div>
</div>

<!-- 1-Click Auto-Updater Modal -->
<div id="updateModal" class="modal-backdrop" onclick="if(event.target===this) closeUpdateModal()">
  <div class="modal">
    <h2 class="modal-title">Software Update Available</h2>
    <p class="modal-desc" id="updateModalDesc">A new version of E-Trust Enricher S2 is ready to install. Your license, telemetry config, and Excel exports will be preserved.</p>
    <div id="updateNotesBox" class="update-notes" style="display:none;"></div>
    <div id="updateFeedback" style="font-size:12px;margin-top:8px;min-height:16px;"></div>
    <div class="modal-actions">
      <button class="btn btn-outline" onclick="closeUpdateModal()">Later</button>
      <button class="btn btn-primary" id="applyUpdateBtn" style="width:auto;padding:8px 16px;font-size:12.5px;" onclick="applyPendingUpdate()">Download &amp; Restart</button>
    </div>
  </div>
</div>

<script>
let currentDeviceId = '';
let renderedLogCount = 0;
let lastHistorySig = '';
let lastStatusKey = '';
const counterState = { current: 0, total: 0, pct: 0 };
const counterRaf = {};

const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('excelFile');
fileInput.addEventListener('change', () => {
  if (fileInput.files.length > 0) {
    dropZone.classList.add('loaded');
    document.getElementById('fileTitle').textContent = fileInput.files[0].name;
    document.getElementById('fileSub').textContent = 'Ready — click Start Enricher to upload & enrich';
    showToast(`Selected: ${fileInput.files[0].name}`, 'info', 2400);
  }
});

let lastS1Sig = '';
let cachedS1Batches = [];
let selectedBatchPaths = new Set();

async function refreshS1Exports(manual = false) {
  try {
    const res = await fetch(manual ? '/api/enrichment_summary?sync=1' : '/api/enrichment_summary');
    const data = await res.json();
    const files = (data && data.batches) ? data.batches : [];
    cachedS1Batches = files;
    const unRows = Number(data.total_unenriched_rows || 0);
    const unBatches = Number(data.batches_with_unenriched || 0);
    document.getElementById('s1CountPill').textContent = `${files.length} found`;
    document.getElementById('balanceSummaryText').textContent = unRows > 0
      ? `🟠 Unenriched Balance Remaining: ${unRows} numbers across ${unBatches} batch${unBatches === 1 ? '' : 'es'}`
      : `🟢 All S1 Batches 100% Enriched! (${data.total_enriched_rows || 0} enriched total)`;
    const balBtn = document.getElementById('enrichAllBalBtn');
    if (balBtn) {
      balBtn.textContent = unRows > 0
        ? `▶️ Enrich All Unenriched Balance (${unRows})`
        : '🟢 No Unenriched Balance Remaining';
      balBtn.disabled = unRows <= 0;
    }

    const sig = JSON.stringify(files.map(f => f.path + ':' + f.mtime + ':' + f.enriched_rows + ':' + (f.fleet_dup_rows || 0) + ':' + f.unenriched_rows + ':' + f.total_rows));
    const listEl = document.getElementById('s1Checklist');
    if (sig !== lastS1Sig) {
      lastS1Sig = sig;
      if (!files.length) {
        listEl.innerHTML = '<div style="color:var(--muted);font-size:11.5px;padding:6px;">No S1 batch exports found yet.</div>';
      } else {
        listEl.innerHTML = files.map((f, idx) => {
          const st = String(f.status || 'UNENRICHED').toUpperCase();
          const bCls = st === 'ENRICHED' ? 'eb-enriched' : (st === 'PARTIAL' ? 'eb-partial' : 'eb-unenriched');
          const chk = selectedBatchPaths.has(f.path) ? 'checked' : '';
          return `
            <label class="s1-chk-row">
              <span class="s1-chk-left">
                <input type="checkbox" class="s1-batch-cb" data-path="${escapeHtml(f.path)}" ${chk} onchange="toggleBatchCheck(this)">
                <span class="s1-chk-name" title="${escapeHtml(f.filename)}">${escapeHtml(f.filename)}</span>
              </span>
              <span class="ebadge ${bCls}">${escapeHtml(f.badge || '🟠 UNENRICHED')}</span>
            </label>
          `;
        }).join('');
      }
    }
    if (manual) {
      showToast(`Scanned ${files.length} S1 batches · ${unRows} unenriched remaining.`, 'info', 2400);
    }
  } catch (e) {}
}

function toggleBatchCheck(cb) {
  const p = cb.dataset.path;
  if (!p) return;
  if (cb.checked) selectedBatchPaths.add(p);
  else selectedBatchPaths.delete(p);
}

function selectAllUnenrichedBatches() {
  selectedBatchPaths.clear();
  cachedS1Batches.forEach(f => {
    if (Number(f.unenriched_rows || 0) > 0) selectedBatchPaths.add(f.path);
  });
  document.querySelectorAll('.s1-batch-cb').forEach(cb => {
    cb.checked = selectedBatchPaths.has(cb.dataset.path);
  });
  showToast(`Selected ${selectedBatchPaths.size} unenriched batch(es).`, 'info', 2200);
}

async function combineAndLoadSelectedS1() {
  const paths = Array.from(selectedBatchPaths);
  if (!paths.length) {
    showToast('Check at least one S1 batch file first (or click Select All Unenriched).', 'warn', 2800);
    return;
  }
  try {
    const res = await fetch('/api/queue_unenriched', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ paths })
    });
    const out = await res.json();
    if (!res.ok || !out.ok) {
      showToast(out.error || 'No unenriched rows in selected batches.', 'warn', 3000);
      return;
    }
    fileInput.value = '';
    dropZone.classList.add('loaded');
    document.getElementById('fileTitle').textContent = out.label;
    document.getElementById('fileSub').textContent =
      `Combined ${out.batch_count} batch(es) · ${out.pending_rows} unenriched rows → ${out.expected_output || 'S2 Excel'}`;
    showToast(`Combined ${out.pending_rows} unenriched rows across ${out.batch_count} batch(es)!`, 'success', 3400);
    fetchStatus();
  } catch (e) {
    showToast('Failed to combine selected batches.', 'error', 2800);
  }
}

async function enrichAllUnenrichedBalance() {
  try {
    const qRes = await fetch('/api/queue_unenriched', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ all: true })
    });
    const qOut = await qRes.json();
    if (!qRes.ok || !qOut.ok || Number(qOut.pending_rows || 0) <= 0) {
      showToast(qOut.error || 'No unenriched balance remaining!', 'info', 2800);
      return;
    }
    fileInput.value = '';
    dropZone.classList.add('loaded');
    document.getElementById('fileTitle').textContent = qOut.label;
    document.getElementById('fileSub').textContent =
      `Auto-queued ${qOut.pending_rows} unenriched rows across ${qOut.batch_count} batch(es) → ${qOut.expected_output || 'S2 Excel'}`;
    const stRes = await fetch('/api/start', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
    const stOut = await stRes.json();
    if (!stOut.ok) {
      showToast(stOut.error || 'Could not start enrichment.', 'error', 3200);
    } else {
      showToast(`Started enriching ${qOut.pending_rows} unenriched rows → ${qOut.expected_output || 'S2 Excel'}!`, 'success', 3600);
    }
    fetchStatus();
  } catch (e) {
    showToast('Failed to start unenriched balance enrichment.', 'error', 3000);
  }
}

async function _loadS1Payload(payload) {
  try {
    const res = await fetch('/api/load_s1', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const out = await res.json();
    if (!res.ok || !out.ok) {
      showToast(out.error || 'Could not load S1 export.', 'error', 3200);
      return;
    }
    fileInput.value = '';
    dropZone.classList.add('loaded');
    document.getElementById('fileTitle').textContent = out.filename;
    document.getElementById('fileSub').textContent =
      `Loaded from S1 · ${out.total_rows} rows (${out.pending_rows} ready to enrich) — click Start Enricher`;
    showToast(`Loaded ${out.filename} — ${out.total_rows} rows (${out.pending_rows} ready to enrich)!`, 'success', 3600);
    fetchStatus();
  } catch (e) {
    showToast('Failed to load S1 export.', 'error', 3000);
  }
}

async function loadLatestS1() {
  await _loadS1Payload({ latest: true });
}
['dragenter', 'dragover'].forEach(evt => {
  dropZone.addEventListener(evt, e => { e.preventDefault(); dropZone.classList.add('dragover'); });
});
['dragleave', 'drop'].forEach(evt => {
  dropZone.addEventListener(evt, e => { e.preventDefault(); dropZone.classList.remove('dragover'); });
});
dropZone.addEventListener('drop', e => {
  if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
    fileInput.files = e.dataTransfer.files;
    fileInput.dispatchEvent(new Event('change'));
  }
});
document.addEventListener('keydown', e => { if (e.key === 'Escape') closeKeyModal(); });

function showToast(msg, type = 'info', duration = 3200) {
  const stack = document.getElementById('toastStack');
  const el = document.createElement('div');
  el.className = `toast toast-${type}`;
  el.style.setProperty('--ttl', duration + 'ms');
  el.innerHTML = `<span class="toast-dot"></span><span>${escapeHtml(msg)}</span><div class="toast-bar"></div>`;
  stack.appendChild(el);
  requestAnimationFrame(() => el.classList.add('show'));
  setTimeout(() => {
    el.classList.remove('show');
    el.classList.add('hide');
    setTimeout(() => el.remove(), 340);
  }, duration);
}

function animateCounter(key, elIds, target) {
  const from = counterState[key] ?? 0;
  const to = Number(target) || 0;
  const ids = Array.isArray(elIds) ? elIds : [elIds];
  if (Math.abs(to - from) < 0.001) {
    ids.forEach(id => { const el = document.getElementById(id); if (el) el.textContent = String(Math.round(to)); });
    return;
  }
  if (counterRaf[key]) cancelAnimationFrame(counterRaf[key]);
  const start = performance.now();
  const dur = 360;
  function step(now) {
    const t = Math.min(1, (now - start) / dur);
    const eased = 1 - Math.pow(1 - t, 3);
    const val = from + (to - from) * eased;
    counterState[key] = val;
    ids.forEach(id => { const el = document.getElementById(id); if (el) el.textContent = String(Math.round(val)); });
    if (t < 1) {
      counterRaf[key] = requestAnimationFrame(step);
    } else {
      counterState[key] = to;
      ids.forEach(id => { const el = document.getElementById(id); if (el) el.textContent = String(Math.round(to)); });
    }
  }
  counterRaf[key] = requestAnimationFrame(step);
}

function updateLiveStatusPill(data) {
  const pill = document.getElementById('statusPill');
  const label = document.getElementById('statusLabel');
  const track = document.getElementById('pTrack');
  const p = data.progress || { current: 0, total: 0 };

  let mode = 'idle';
  let text = 'Idle';
  if (data.is_running && (data.stop_requested || data.is_paused)) {
    mode = 'paused';
    text = 'Paused';
  } else if (data.is_running) {
    mode = 'running';
    text = 'Enriching';
  } else if (data.status_mode === 'stalled') {
    mode = 'stalled';
    text = 'Stalled (Stopped)';
  } else if (data.status_mode === 'skip_limit') {
    mode = 'error';
    text = 'Stopped (10 Skips)';
  } else if (data.status_mode === 'error') {
    mode = 'error';
    text = 'Error';
  } else if (p.total > 0 && p.current >= p.total) {
    mode = 'completed';
    text = 'Completed';
  } else if (p.total > 0 && p.current > 0 && p.current < p.total) {
    mode = 'paused';
    text = 'Paused';
  }

  pill.className = `status-pill state-${mode}`;
  label.textContent = text;
  track.classList.toggle('active', mode === 'running');

  if (lastStatusKey === 'running' && mode === 'completed') {
    showToast('Enrichment completed! Formatted Excel saved.', 'success', 4000);
  } else if (lastStatusKey === 'running' && mode === 'stalled') {
    showToast(data.status_alert || 'S2 stalled >2 min — auto-stopped & saved partial Excel.', 'warn', 5500);
  } else if (lastStatusKey === 'running' && mode === 'error') {
    showToast(data.status_alert || 'Auto-stopped after 10 consecutive skips — check for blocking pop-up', 'error', 6500);
  }
  lastStatusKey = mode;
}

function classifyLog(line) {
  if (line.includes('Saved Row') || line.includes('Session finished')) return 'ok';
  if (line.includes('FAILED') || line.includes('🛑')) return 'err';
  if (line.includes('⚠️') || line.includes('⏱️') || line.includes('🔔') || line.includes('Stopped') || line.includes('Skipped [') || line.includes('Dismissed pop-up') || line.includes('Dismissed native') || line.includes('New Customer')) return 'warn';
  if (line.includes('[System]')) return 'sys';
  return '';
}

function syncLogs(logs) {
  const logBox = document.getElementById('logBox');
  const list = Array.isArray(logs) ? logs : [];
  const wasAtBottom = (logBox.scrollHeight - logBox.scrollTop - logBox.clientHeight) < 35;

  if (list.length < renderedLogCount) {
    logBox.innerHTML = '';
    renderedLogCount = 0;
  }
  if (list.length > renderedLogCount) {
    const frag = document.createDocumentFragment();
    for (let i = renderedLogCount; i < list.length; i++) {
      const div = document.createElement('div');
      const cls = classifyLog(list[i]);
      div.className = cls ? `log-line ${cls}` : 'log-line';
      div.textContent = list[i];
      frag.appendChild(div);
    }
    logBox.appendChild(frag);
    renderedLogCount = list.length;
    if (wasAtBottom) logBox.scrollTop = logBox.scrollHeight;
  }
}

let isOwnerLaptop = false;
let cloudS2Data = null;
let cloudShowOlder = false;
let cloudSelectedKeys = new Set();

function isEffectiveCloudOwner() {
  return Boolean(isOwnerLaptop) && (!cloudS2Data || cloudS2Data.is_owner !== false);
}

function applyCloudS2ScopeUI() {
  const effOwner = isEffectiveCloudOwner();
  const titleEl = document.getElementById('cloudS2TitleText');
  const sel = document.getElementById('cloudTmFilter');
  const btnSel = document.getElementById('claimCloudSelectedBtn');
  const btnAll = document.getElementById('claimCloudAllBtn');
  if (titleEl) {
    titleEl.textContent = effOwner ? '☁️ Shared Master Sheet Pool' : '☁️ My S1 Batches (Master Sheet)';
  }
  if (sel) {
    if (effOwner) {
      sel.style.display = '';
    } else {
      sel.style.display = 'none';
      sel.value = '';
      sel.innerHTML = '';
    }
  }
  if (btnSel) {
    btnSel.textContent = effOwner ? '🎯 Claim & Load Selected' : '🎯 Load Selected Batches';
  }
  if (btnAll) {
    btnAll.textContent = effOwner ? '⚡ Claim All Unenriched' : '⚡ Load All My Unenriched';
  }
}

async function refreshCloudS2Pool(showToastMsg = false) {
  const pill = document.getElementById('cloudS2Pill');
  const box = document.getElementById('cloudS2Checklist');
  if (pill) pill.textContent = 'Syncing...';
  try {
    const res = await fetch('/api/cloud_s2/summary');
    const d = await res.json();
    if (!d.ok) {
      if (pill) pill.textContent = 'Offline';
      if (box) box.innerHTML = `<div style="color:#fda4af;font-size:11.5px;padding:6px;">${escapeHtml(d.error || 'Could not reach Cloud Relay')}</div>`;
      return;
    }
    cloudS2Data = d;
    applyCloudS2ScopeUI();
    const effOwner = isEffectiveCloudOwner();
    const sel = document.getElementById('cloudTmFilter');
    if (sel && effOwner) {
      const prev = sel.value;
      const tms = Array.isArray(d.teammates) ? d.teammates : [];
      sel.innerHTML = `<option value="">All Teammates (${d.total_unenriched_rows || 0} rows)</option>` +
        tms.map(t => `<option value="${escapeHtml(t.teammate_name)}">${escapeHtml(t.teammate_name)} (${t.unenriched_rows} left · ${t.today_rows} today)</option>`).join('');
      if ([...sel.options].some(o => o.value === prev)) sel.value = prev;
    }
    const lockedNote = (effOwner && d.active_claimed_by_others > 0) ? ` · 🔒 ${d.active_claimed_by_others} locked` : '';
    if (pill) pill.textContent = `${d.total_unenriched_rows || 0} left (${d.today_unenriched_rows || 0} today)${lockedNote}`;
    renderCloudS2Checklist();
    if (showToastMsg) {
      showToast(
        effOwner
          ? `Master Sheet Pool: ${d.total_unenriched_rows || 0} unclaimed unenriched rows.`
          : `My S1 Batches: ${d.total_unenriched_rows || 0} unenriched rows ready.`,
        'info',
        2800
      );
    }
  } catch (e) {
    if (pill) pill.textContent = 'Error';
  }
}

function toggleCloudOlderDays() {
  cloudShowOlder = !cloudShowOlder;
  const btn = document.getElementById('cloudOlderToggleBtn');
  if (btn) btn.textContent = cloudShowOlder ? '📅 Show Today Only' : '📂 Show Older Days';
  renderCloudS2Checklist();
}

function toggleCloudBatchKey(bk, checked) {
  if (checked) cloudSelectedKeys.add(bk);
  else cloudSelectedKeys.delete(bk);
}

function renderCloudS2Checklist() {
  const box = document.getElementById('cloudS2Checklist');
  if (!box || !cloudS2Data) return;
  const effOwner = isEffectiveCloudOwner();
  const tmFilter = effOwner ? (document.getElementById('cloudTmFilter')?.value || '').trim().toLowerCase() : '';
  const allBatches = Array.isArray(cloudS2Data.batches) ? cloudS2Data.batches : [];
  const filtered = allBatches.filter(b => {
    if (!cloudShowOlder && !b.is_today) return false;
    if (effOwner && tmFilter && String(b.teammate_name || '').toLowerCase() !== tmFilter) return false;
    return Number(b.unenriched_rows || 0) > 0;
  });
  if (!filtered.length) {
    const olderCnt = allBatches.filter(b => !b.is_today && Number(b.unenriched_rows || 0) > 0).length;
    box.innerHTML = `<div style="color:var(--muted);font-size:11.5px;padding:6px;">${
      !cloudShowOlder && olderCnt > 0
        ? (effOwner
            ? `No unenriched batches from today. Click <b>📂 Show Older Days</b> (${olderCnt} older batch${olderCnt === 1 ? '' : 'es'}).`
            : `No unenriched S1 batches of yours from today. Click <b>📂 Show Older Days</b> (${olderCnt} older batch${olderCnt === 1 ? '' : 'es'}).`)
        : (effOwner
            ? '🟢 0 unclaimed unenriched batches matching this filter.'
            : '🟢 0 unenriched S1 batches of yours remaining.')
    }</div>`;
    return;
  }
  box.innerHTML = filtered.map(b => {
    const chk = cloudSelectedKeys.has(b.batch_key) ? 'checked' : '';
    const lk = (effOwner && b.claimed_by_others > 0) ? ` · 🔒${b.claimed_by_others}` : '';
    const tmPart = (effOwner && b.teammate_name) ? ` · ${escapeHtml(b.teammate_name)}` : '';
    return `
      <label class="s1-check-row" style="cursor:pointer;">
        <input type="checkbox" ${chk} onchange="toggleCloudBatchKey('${escapeHtml(b.batch_key)}', this.checked)">
        <span class="s1-check-fn" title="${escapeHtml(b.batch_key)}">
          <b>${escapeHtml(b.batch_label)}</b>${tmPart} <span style="color:var(--dim);">(${escapeHtml(b.date || '')})</span>
        </span>
        <span class="s1-badge s1-badge-un">${b.unenriched_rows} left${lk}</span>
      </label>
    `;
  }).join('');
}

async function claimCloudSelected() {
  const effOwner = isEffectiveCloudOwner();
  const keys = Array.from(cloudSelectedKeys);
  const tm = effOwner ? (document.getElementById('cloudTmFilter')?.value || '').trim() : '';
  const limRaw = parseInt(document.getElementById('cloudLimitInput')?.value || '0', 10);
  if (!keys.length && !tm) {
    showToast(
      effOwner
        ? 'Select at least 1 batch or choose a teammate filter first.'
        : 'Select at least 1 of your batches first.',
      'error',
      3200
    );
    return;
  }
  await _doCloudClaim({ batch_keys: keys, teammate_name: tm, today_only: !cloudShowOlder && !keys.length, limit: limRaw > 0 ? Math.min(2000, limRaw) : 2000 });
}

async function claimCloudAll() {
  const effOwner = isEffectiveCloudOwner();
  const tm = effOwner ? (document.getElementById('cloudTmFilter')?.value || '').trim() : '';
  const limRaw = parseInt(document.getElementById('cloudLimitInput')?.value || '0', 10);
  await _doCloudClaim({ batch_keys: [], teammate_name: tm, today_only: !cloudShowOlder, limit: limRaw > 0 ? Math.min(2000, limRaw) : 2000 });
}

async function _doCloudClaim(body) {
  try {
    showToast('Claiming unenriched rows from EXTRACTED CD MASTER...', 'info', 2500);
    const res = await fetch('/api/cloud_s2/claim_and_queue', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
    });
    const out = await res.json();
    if (!res.ok || !out.ok) {
      showToast(out.error || 'Failed claiming cloud rows.', 'error', 4200);
      return;
    }
    const ft = document.getElementById('fileTitle');
    const fs = document.getElementById('fileSub');
    const lockMin = Math.max(1, Math.round((Number(out.ttl_sec) || 2700) / 60));
    if (ft) ft.textContent = out.label || 'Cloud S2 Queue Ready';
    if (fs) fs.textContent = `Claimed ${out.claimed_count} rows (locked ${lockMin}m) -> click Start Enricher!`;
    showToast(`Claimed ${out.claimed_count} rows — ready to click Start Enricher!`, 'success', 3800);
    refreshCloudS2Pool(false);
    fetchStatus();
  } catch (e) {
    showToast('Could not contact local S2 claim endpoint.', 'error', 3600);
  }
}

async function requestVaultUnlock(vaultId, btnEl) {
  if (!vaultId) return;
  if (btnEl) { btnEl.disabled = true; btnEl.textContent = 'Requesting...'; }
  try {
    const res = await fetch('/api/vault/request_unlock', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ vault_id: vaultId }),
    });
    const d = await res.json();
    if (d.ok) {
      showToast('Unlock request sent to Admin! Waiting for approval...', 'info', 4000);
      lastHistorySig = '';
      fetchStatus();
    } else {
      showToast(d.error || 'Failed to request unlock.', 'error', 4000);
      if (btnEl) { btnEl.disabled = false; btnEl.textContent = '🔒 Request Access'; }
    }
  } catch (e) {
    showToast('Network error sending unlock request.', 'error', 4000);
    if (btnEl) { btnEl.disabled = false; btnEl.textContent = '🔒 Request Access'; }
  }
}

function renderHistory(files, vaultBatches) {
  const box = document.getElementById('historyList');
  if (!isOwnerLaptop) {
    const vlist = Array.isArray(vaultBatches) ? vaultBatches : [];
    document.getElementById('histCount').textContent = `${vlist.length} vault batch${vlist.length === 1 ? '' : 'es'}`;
    const sig = 'V:' + JSON.stringify(vlist);
    if (sig === lastHistorySig) return;
    lastHistorySig = sig;
    if (!vlist.length) {
      box.innerHTML = '<span style="color:var(--muted);font-size:12px;">🔒 Teammate Vault Mode — enriched batches sync directly to Master Sheet &amp; Admin Vault.</span>';
      return;
    }
    box.innerHTML = vlist.map((v, idx) => {
      const ust = String(v.unlock_status || 'locked').toLowerCase();
      let btnHtml = `<button class="link-btn" onclick="requestVaultUnlock('${escapeHtml(v.vault_id)}', this)">🔒 Request Access</button>`;
      if (ust === 'pending') {
        btnHtml = `<span style="font-size:11px;color:#fbbf24;font-weight:600;">⏳ Pending Approval</span>`;
      } else if (ust === 'approved') {
        btnHtml = `<a class="link-btn" style="border-color:rgba(16,185,129,0.5);color:#6ee7b7;" href="/api/vault/download_unlocked?vault_id=${encodeURIComponent(v.vault_id)}" target="_blank">✅ Download Excel</a>`;
      } else if (ust === 'denied') {
        btnHtml = `<button class="link-btn" onclick="requestVaultUnlock('${escapeHtml(v.vault_id)}', this)">❌ Denied · Request Again</button>`;
      }
      return `
        <div class="history-item" style="--row-i:${Math.min(idx, 10)}">
          <span class="history-name" title="${escapeHtml(v.filename)}">🔒 ${escapeHtml(v.filename)} (${v.row_count || 0} rows)</span>
          ${btnHtml}
        </div>
      `;
    }).join('');
    return;
  }
  const list = Array.isArray(files) ? files : [];
  document.getElementById('histCount').textContent = `${list.length} file${list.length === 1 ? '' : 's'}`;
  const sig = JSON.stringify(list);
  if (sig === lastHistorySig) return;
  lastHistorySig = sig;

  if (!list.length) {
    box.innerHTML = '<span style="color:var(--muted);font-size:12px;">No past sessions yet.</span>';
    return;
  }
  box.innerHTML = list.map((fn, idx) => `
    <div class="history-item" style="--row-i:${Math.min(idx, 10)}">
      <span class="history-name" title="${escapeHtml(fn)}">${escapeHtml(fn)}</span>
      <a class="link-btn" href="/api/download?file=${encodeURIComponent(fn)}" target="_blank">Download</a>
    </div>
  `).join('');
}

let pendingUpdateInfo = null;

async function copyDeviceId(btnEl) {
  if (!currentDeviceId) return;
  let copied = false;
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(currentDeviceId);
      copied = true;
    }
  } catch (e) {}
  if (!copied) {
    try {
      const ta = document.createElement('textarea');
      ta.value = currentDeviceId;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      copied = document.execCommand('copy');
      ta.remove();
    } catch (e2) {}
  }
  if (copied) {
    showToast(`Copied ✓ — ${currentDeviceId}`, 'success', 2200);
    if (btnEl) {
      const orig = btnEl.dataset.origLabel || btnEl.textContent;
      btnEl.dataset.origLabel = orig;
      btnEl.textContent = 'Copied ✓';
      btnEl.classList.add('copied');
      clearTimeout(btnEl._copyTimer);
      btnEl._copyTimer = setTimeout(() => {
        btnEl.textContent = orig;
        btnEl.classList.remove('copied');
      }, 1600);
    }
  } else {
    showToast(`Device ID: ${currentDeviceId}`, 'info', 2600);
  }
}

function closeUpdateModal() {
  document.getElementById('updateModal').classList.remove('open');
}

async function checkForUpdate() {
  const btn = document.getElementById('checkUpdateBtn');
  if (btn) { btn.disabled = true; btn.textContent = 'Checking...'; }
  try {
    let res;
    try {
      res = await fetch('/api/check_update', { cache: 'no-store' });
    } catch (netErr) {
      showToast('Local server offline — please quit and reopen the app.', 'error', 5000);
      return;
    }
    let rawText = '';
    try {
      rawText = await res.text();
    } catch (readErr) {
      showToast('Local server offline — please quit and reopen the app.', 'error', 5000);
      return;
    }
    let data = null;
    try {
      data = rawText ? JSON.parse(rawText) : null;
    } catch (parseErr) {
      showToast(`Update check failed (HTTP ${res.status}) — unexpected local server response.`, 'error', 5000);
      return;
    }
    if (!res.ok || !data || !data.ok) {
      const errMsg = (data && data.error)
        ? data.error
        : `Remote update check failed (HTTP ${res.status}).`;
      showToast(errMsg, 'error', 5400);
      return;
    }
    if (data.update_available) {
      pendingUpdateInfo = data;
      const descEl = document.getElementById('updateModalDesc');
      if (descEl) {
        descEl.textContent =
          `Update v${data.current_version} → v${data.latest_version} is ready. Your license.txt, telemetry_config.json, and Excel_Files/ stay untouched.`;
      }
      const notesEl = document.getElementById('updateNotesBox');
      if (notesEl) {
        if (data.notes) {
          notesEl.textContent = data.notes;
          notesEl.style.display = 'block';
        } else {
          notesEl.style.display = 'none';
        }
      }
      const fbEl = document.getElementById('updateFeedback');
      if (fbEl) fbEl.textContent = '';
      const applyBtn = document.getElementById('applyUpdateBtn');
      if (applyBtn) {
        applyBtn.disabled = false;
        applyBtn.textContent = 'Download & Restart';
      }
      const modalEl = document.getElementById('updateModal');
      if (modalEl) modalEl.classList.add('open');
      showToast(`Update v${data.latest_version} available!`, 'info', 3400);
    } else {
      showToast(data.message || `Up to date (v${data.current_version}).`, 'success', 3400);
    }
  } catch (e) {
    showToast(`Update check error: ${(e && e.message) ? e.message : 'unexpected UI error.'}`, 'error', 5000);
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = 'Check for Update'; }
  }
}

async function applyPendingUpdate() {
  if (!pendingUpdateInfo || !pendingUpdateInfo.download_url) return;
  const btn = document.getElementById('applyUpdateBtn');
  const fb = document.getElementById('updateFeedback');
  if (btn) { btn.disabled = true; btn.textContent = 'Updating...'; }
  if (fb) {
    fb.style.color = '#6ee7b7';
    fb.textContent = 'Downloading & verifying new S2 engine...';
  }
  try {
    let res;
    try {
      res = await fetch('/api/apply_update', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ download_url: pendingUpdateInfo.download_url, version: pendingUpdateInfo.latest_version })
      });
    } catch (netErr) {
      const msg = 'Local server offline — please quit and reopen the app.';
      if (fb) { fb.style.color = '#fb7185'; fb.textContent = msg; }
      showToast(msg, 'error', 5000);
      if (btn) { btn.disabled = false; btn.textContent = 'Download & Restart'; }
      return;
    }
    const rawText = await res.text();
    let out = null;
    try { out = rawText ? JSON.parse(rawText) : null; } catch (e) {}
    if (out && out.ok) {
      if (fb) { fb.style.color = '#34d399'; fb.textContent = out.message || 'Updated! Restarting S2...'; }
      showToast(out.message || 'Update installed — restarting S2...', 'success', 4000);
      setTimeout(() => { window.location.reload(); }, 2800);
    } else {
      const errMsg = (out && out.error) ? out.error : `Update failed (HTTP ${res.status}).`;
      if (fb) { fb.style.color = '#fb7185'; fb.textContent = errMsg; }
      showToast(errMsg, 'error', 5000);
      if (btn) { btn.disabled = false; btn.textContent = 'Download & Restart'; }
    }
  } catch (e) {
    const msg = `Update error: ${(e && e.message) ? e.message : 'unexpected failure.'}`;
    if (fb) { fb.style.color = '#fb7185'; fb.textContent = msg; }
    showToast(msg, 'error', 5000);
    if (btn) { btn.disabled = false; btn.textContent = 'Download & Restart'; }
  }
}

async function fetchStatus() {
  try {
    const res = await fetch('/api/status');
    const data = await res.json();

    currentDeviceId = data.license.device_id || '';
    document.getElementById('devIdBadge').textContent = 'ID: ' + currentDeviceId;
    document.getElementById('modalDevId').textContent = currentDeviceId;
    document.getElementById('lockDevId').textContent = currentDeviceId;
    if (data.version) {
      document.getElementById('appVersionBadge').textContent = 'v' + String(data.version).replace(/^v/i, '');
    }

    const licEl = document.getElementById('licStatusText');
    licEl.className = data.license.valid ? 'status-valid' : 'status-invalid';
    if (data.license.valid && data.license.is_owner) {
      licEl.innerHTML = `<span class="lic-dot"></span><span>• Lifetime (Unlimited)</span>`;
    } else if (data.license.valid) {
      const dLeft = Number(data.license.days_left ?? 0);
      const expText = dLeft <= 0 ? 'Expires today' : (dLeft === 1 ? 'Expires in 1 day' : `Expires in ${dLeft} days`);
      const expCls = dLeft <= 3 ? 'exp-amber' : 'exp-ok';
      licEl.innerHTML = `<span class="lic-dot"></span><span>${escapeHtml(data.license.status)}</span><span class="expiry-badge ${expCls}">${escapeHtml(expText)}</span>`;
    } else {
      licEl.innerHTML = `<span class="lic-dot"></span><span>${escapeHtml(data.license.status)}</span>`;
    }

    const lockOverlay = document.getElementById('lockOverlay');
    if (!data.license.valid) {
      lockOverlay.classList.add('open');
      document.getElementById('lockFeedback').textContent = data.license.status || 'Active license required.';
    } else {
      lockOverlay.classList.remove('open');
    }

    const startBtn = document.getElementById('startBtn'), stopBtn = document.getElementById('stopBtn');
    if (data.is_running) {
      startBtn.style.display = 'none';
      stopBtn.style.display = 'inline-flex';
    } else {
      startBtn.style.display = 'inline-flex';
      stopBtn.style.display = 'none';
      const cs = data.chromium_setup || { ready: true };
      const csCard = document.getElementById('chromiumSetupCard');
      if (csCard) {
        if (cs.ready) {
          csCard.style.display = 'none';
        } else {
          csCard.style.display = 'block';
          const pct = Math.max(5, Math.min(100, Number(cs.percent || 0)));
          document.getElementById('chromiumPctBadge').textContent = cs.installing ? `${pct}%` : 'Action Needed';
          document.getElementById('chromiumMsgText').textContent = cs.message || 'Downloading browser engine...';
          document.getElementById('chromiumProgFill').style.width = `${pct}%`;
          const errRow = document.getElementById('chromiumErrRow');
          if (cs.error && !cs.installing) {
            errRow.style.display = 'flex';
            document.getElementById('chromiumErrText').textContent = cs.error;
          } else {
            errRow.style.display = 'none';
          }
        }
      }
      startBtn.disabled = !data.license.valid || !cs.ready;
      startBtn.textContent = cs.ready ? 'Start Enrichment' : 'Setting up Browser Engine...';
    }

    const p = data.progress || { current: 0, total: 0, percent: 0, eta: '--' };
    animateCounter('current', 'mCurrent', p.current || 0);
    animateCounter('total', 'mTotal', p.total || 0);
    animateCounter('pct', ['mPct', 'mPctRight'], p.percent || 0);
    document.getElementById('etaText').textContent = p.eta === 'Waiting to start...' ? '--' : (p.eta || '--');
    document.getElementById('progressText').textContent = (!data.is_running && data.status_alert)
      ? data.status_alert
      : (p.total > 0 ? `${p.current} of ${p.total} rows processed` : 'Ready to enrich');
    const alertBanner = document.getElementById('statusAlertBanner');
    if (alertBanner) {
      if (!data.is_running && data.status_alert) {
        alertBanner.style.display = 'block';
        alertBanner.textContent = '🛑 ' + data.status_alert;
      } else {
        alertBanner.style.display = 'none';
        alertBanner.textContent = '';
      }
    }
    const frac = Math.max(0, Math.min(1, (Number(p.percent) || 0) / 100));
    document.getElementById('progressBar').style.transform = `scaleX(${frac})`;

    isOwnerLaptop = Boolean(data.is_owner_laptop);
    applyCloudS2ScopeUI();
    const ownerGrid = document.getElementById('ownerExportBtnGrid');
    if (ownerGrid) ownerGrid.style.display = isOwnerLaptop ? '' : 'none';
    updateLiveStatusPill(data);
    syncLogs(data.logs || []);
    renderHistory(data.history || [], data.vault_batches || []);
    if (!cloudS2Data && !window._cloudS2InitStarted) {
      window._cloudS2InitStarted = true;
      refreshCloudS2Pool(false);
    }
  } catch (e) {}
}

function openKeyModal() {
  document.getElementById('modalFeedback').textContent = '';
  document.getElementById('licKeyInput').value = '';
  document.getElementById('keyModal').classList.add('open');
  setTimeout(() => document.getElementById('licKeyInput').focus(), 140);
}
function closeKeyModal() {
  document.getElementById('keyModal').classList.remove('open');
}

async function activateKey(source = 'modal') {
  const inputId = source === 'lock' ? 'lockKeyInput' : 'licKeyInput';
  const fbId = source === 'lock' ? 'lockFeedback' : 'modalFeedback';
  const key = document.getElementById(inputId).value.trim();
  const fb = document.getElementById(fbId);
  if (!key) {
    fb.style.color = '#fbbf24';
    fb.textContent = 'Please paste an S2 license key first.';
    return;
  }
  const res = await fetch('/api/activate', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ key })
  });
  const out = await res.json();
  if (out.valid) {
    fb.style.color = '#34d399';
    fb.textContent = 'Verified: ' + out.status;
    showToast('S2 license verified!', 'success', 3000);
    setTimeout(() => { closeKeyModal(); fetchStatus(); }, 650);
  } else {
    fb.style.color = '#fb7185';
    fb.textContent = out.status || 'Invalid license key.';
    showToast(out.status || 'Invalid license key.', 'error', 3200);
  }
}

async function retryChromiumSetup() {
  try {
    await fetch('/api/install_chromium', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
    showToast('Retrying automatic browser engine download...', 'info', 2800);
    fetchStatus();
  } catch (e) {}
}

async function startExtraction() {
  if (fileInput.files.length > 0) {
    const formData = new FormData();
    formData.append('file', fileInput.files[0]);
    const upRes = await fetch('/api/upload', { method: 'POST', body: formData });
    const upOut = await upRes.json();
    if (!upOut.ok) {
      showToast(upOut.error || 'Excel upload failed.', 'error', 3200);
      return;
    }
  }
  const stRes = await fetch('/api/start', { method: 'POST' });
  const stOut = await stRes.json();
  if (!stOut.ok) {
    showToast(stOut.error || 'Please choose an Excel file first.', 'warn', 3200);
  } else {
    showToast('Enricher started — waiting for e-Trust login.', 'info', 3000);
  }
  fetchStatus();
}

async function stopExtraction() {
  await fetch('/api/stop', { method: 'POST' });
  showToast('Stopped & saved enriched Excel!', 'warn', 3200);
  fetchStatus();
}

async function copyForGoogleSheets() {
  const btn = document.getElementById('copyGSheetsBtn');
  const orig = 'Copy Rows for Google Sheets';
  try {
    const res = await fetch('/api/copy_gsheets');
    const data = await res.json();
    if (!res.ok || !data.ok) {
      showToast(data.error || 'No rows available to copy yet.', 'warn', 3000);
      return;
    }
    await navigator.clipboard.writeText(data.tsv);
    btn.classList.add('copied');
    btn.textContent = `Copied ${data.count} Rows ✓`;
    showToast(`Copied ${data.count} formatted rows for Google Sheets!`, 'success', 3000);
    setTimeout(() => {
      btn.classList.remove('copied');
      btn.textContent = orig;
    }, 2200);
  } catch (e) {
    showToast('Could not write to clipboard.', 'error', 3000);
  }
}

async function openExcelFolder() {
  await fetch('/api/open_folder', { method: 'POST' });
  showToast('Opened S2 Excel_Files folder.', 'info', 2200);
}

function escapeHtml(str) {
  return String(str || '').replace(/[&<>'"]/g, t => ({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[t]));
}

fetchStatus();
refreshS1Exports(false);
setInterval(fetchStatus, 1000);
setInterval(() => refreshS1Exports(false), 4000);
</script>
</body>
</html>
"""

class ThreadedHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True

class RequestHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args): pass
    def _send_json(self, data, status=200):
        raw = json.dumps(data, ensure_ascii=False, default=str).encode("utf-8")
        try:
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(parsed.query)
        if parsed.path == "/":
            raw = HTML_PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        elif parsed.path == "/logo.png":
            lp = _resource_path("s2_icon.jpg.jpeg")
            if os.path.exists(lp):
                with open(lp, "rb") as f:
                    raw = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "image/jpeg")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
            else:
                self.send_error(404)
        elif parsed.path == "/api/copy_gsheets":
            if not _is_owner_laptop():
                self._send_json({"ok": False, "error": "Protected Teammate Vault — use Request Access for Admin approval."}, 403)
                return
            target_df = None
            req_file = os.path.basename((qs.get("file", [""])[0] or "").strip())
            req_fp = _find_s2_excel_path(req_file) if req_file else ""
            if req_fp and os.path.isfile(req_fp):
                target_df = pd.read_excel(req_fp, dtype=str).fillna("")
            else:
                with state_lock:
                    if state.get("current_df") is not None:
                        target_df = state["current_df"].copy()
                    elif state.get("latest_df") is not None:
                        target_df = state["latest_df"].copy()
            if target_df is None:
                hist = _list_s2_output_files()
                if hist:
                    target_df = pd.read_excel(hist[0][2], dtype=str).fillna("")
            if target_df is None:
                self._send_json({"ok": False, "error": "No extracted rows available yet."}, 404)
                return
            target_df = ensure_seven_columns(target_df, source_filename=req_file)
            lines = []
            for row_vals in target_df.itertuples(index=False):
                out_cells = []
                for idx_c, raw_v in enumerate(row_vals[:9]):
                    v = "" if raw_v is None else str(raw_v).strip()
                    if v.lower() in ("nan", "none"):
                        v = ""
                    if idx_c == 3 and v:
                        v = "'" + _normalize_malaysian_ic(v)
                    elif idx_c in (5, 6) and v:
                        v = "'" + _normalize_malaysian_phone(v)
                    elif idx_c in (0, 1) and v and v.isdigit():
                        v = "'" + v
                    out_cells.append(v.replace("\t", " ").replace("\r", " ").replace("\n", " "))
                lines.append("\t".join(out_cells))
            self._send_json({"ok": True, "tsv": "\n".join(lines), "count": len(lines)})
        elif parsed.path == "/health":
            self._send_json({
                "ok": True,
                "app": "S2",
                "port": PORT,
                "is_running": state["is_running"],
                "cache_ready": _s1_cache_ready[0],
            })
        elif parsed.path == "/api/s1_exports":
            self._send_json({"ok": True, "files": list_s1_exports()})
        elif parsed.path == "/api/enrichment_summary":
            if (qs.get("sync", ["0"])[0] or "").strip() in ("1", "true", "yes"):
                threading.Thread(target=sync_fleet_enriched_sets_once, args=(True,), daemon=True).start()
            self._send_json(compute_enrichment_summary())
        elif parsed.path == "/api/cloud_s2/summary":
            self._send_json(fetch_cloud_s2_summary())
        elif parsed.path == "/api/vault/batches":
            self._send_json({"ok": True, "is_owner_laptop": _is_owner_laptop(), "batches": _load_vault_index().get("batches") or []})
        elif parsed.path == "/api/vault/download_unlocked":
            vid = (qs.get("vault_id", [""])[0] or "").strip()
            xbytes, fn_out, err = _vault_decrypt_approved_xlsx(vid)
            if err or not xbytes:
                self._send_json({"ok": False, "error": err or "Unlock not approved."}, 403)
                return
            os.makedirs(UNLOCKED_EXPORTS_DIR, exist_ok=True)
            try:
                with open(os.path.join(UNLOCKED_EXPORTS_DIR, fn_out), "wb") as uf:
                    uf.write(xbytes)
            except Exception:
                pass
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{urllib.parse.quote(fn_out)}")
            self.send_header("Content-Length", str(len(xbytes)))
            self.end_headers()
            self.wfile.write(xbytes)
        elif parsed.path == "/api/status":
            history_files = [item[1] for item in _list_s2_output_files()]
            _status_payload = {
                "is_running": state["is_running"],
                "is_paused": state["is_paused"],
                "stop_requested": state["stop_requested"],
                "status_mode": state.get("status_mode", ""),
                "status_alert": state.get("status_alert", ""),
                "last_skip_message": "" if _is_ignorable_etrust_helper_text(state.get("last_skip_message", "")) else state.get("last_skip_message", ""),
                "logs": list(state["logs"]),
                "progress": state["progress"],
                "enriched_count": int((state.get("progress") or {}).get("enriched") or (state.get("progress") or {}).get("saved") or 0),
                "saved_count": int((state.get("progress") or {}).get("saved") or 0),
                "license": verify_license(),
                "chromium_setup": dict(chromium_setup_state),
                "is_frozen": _IS_FROZEN,
                "is_owner_laptop": _is_owner_laptop(),
                "vault_batches": [] if _is_owner_laptop() else (_load_vault_index().get("batches") or []),
                "history": history_files,
                "uploaded_name": state.get("display_filename") or "",
                "version": _load_version_info().get("version", "1.0.0"),
            }
            self._send_json(_status_payload)
        elif parsed.path == "/api/check_update":
            try:
                res = check_for_update()
                if not isinstance(res, dict):
                    res = {"ok": False, "error_code": "server_error", "error": "Unexpected update check response format."}
                self._send_json(res, 200)
            except Exception as e:
                self._send_json({"ok": False, "error_code": "server_error", "error": f"Update check internal error: {e}"}, 200)
        elif parsed.path == "/api/download":
            if not _is_owner_laptop():
                self._send_json({"ok": False, "error": "Protected Teammate Vault — use Request Access for Admin approval."}, 403)
                return
            filename = qs.get("file", [""])[0]
            safe_fn = os.path.basename(filename)
            filepath = _find_s2_excel_path(safe_fn)
            if filepath and os.path.exists(filepath):
                with open(filepath, "rb") as f:
                    content = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{urllib.parse.quote(safe_fn)}")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self.wfile.write(content)
            else:
                self.send_error(404)
        else:
            self.send_error(404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/activate":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            key_str = body.get("key", "").strip().upper()
            res = verify_license(key_str)
            if res["valid"]:
                if DEVICE_ID not in OWNER_WHITELIST:
                    with open(LICENSE_FILE, "w", encoding="utf-8") as f:
                        f.write(key_str)
                emit_telemetry(
                    "license_activated",
                    "Online",
                    f"License Activated ({res.get('expiry', 'Active')})",
                    send_telegram=True,
                )
            self._send_json(res)
        elif parsed.path == "/api/queue_unenriched":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            sel_paths = body.get("paths") or body.get("filenames") or None
            if body.get("all"):
                sel_paths = None
            comb_df, matched_files = build_combined_unenriched_df(selected_paths=sel_paths)
            pending_n = len(comb_df)
            if pending_n <= 0:
                self._send_json({"ok": False, "error": "No unenriched rows remaining in selection."}, 404)
                return
            label = (
                matched_files[0]
                if len(matched_files) == 1
                else f"Combined {len(matched_files)} Batches ({pending_n} unenriched)"
            )
            expected_out = build_s2_output_filename(matched_files, pending_n, pending_n)
            with state_lock:
                state["queued_df"] = comb_df
                state["queued_label"] = label
                state["queued_filenames"] = list(matched_files)
                state["uploaded_filename"] = None
                state["display_filename"] = label
            add_log(f"Queued {pending_n} unenriched rows across {len(matched_files)} batch(es) -> {expected_out}")
            self._send_json({
                "ok": True,
                "label": label,
                "expected_output": expected_out,
                "total_rows": pending_n,
                "pending_rows": pending_n,
                "batch_count": len(matched_files),
                "filenames": matched_files,
            })
        elif parsed.path == "/api/load_s1":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            target_path = None
            if body.get("latest"):
                exports = list_s1_exports(limit=1)
                if not exports:
                    self._send_json({"ok": False, "error": "No S1 batch exports found."}, 404)
                    return
                target_path = exports[0]["path"]
            else:
                cand = (body.get("path") or "").strip()
                if not _is_allowed_s1_path(cand):
                    self._send_json({"ok": False, "error": "Invalid or unavailable S1 export path."}, 400)
                    return
                target_path = os.path.realpath(cand)
            try:
                total_rows, pending_rows, already_done = _count_excel_rows_readonly(target_path)
            except Exception as e:
                self._send_json({"ok": False, "error": f"Failed to read S1 Excel: {e}"}, 500)
                return
            fn = os.path.basename(target_path)
            with state_lock:
                state["queued_df"] = None
                state["queued_label"] = ""
                state["queued_filenames"] = []
                state["uploaded_filename"] = target_path
                state["display_filename"] = fn
            add_log(f"Loaded S1 export: {fn} ({total_rows} rows, {pending_rows} ready to enrich).")
            self._send_json({
                "ok": True,
                "filename": fn,
                "path": target_path,
                "total_rows": total_rows,
                "pending_rows": pending_rows,
                "already_done": already_done,
            })
        elif parsed.path == "/api/upload":
            content_type = self.headers.get("Content-Type", "")
            length = int(self.headers.get("Content-Length", 0))
            if "multipart/form-data" in content_type and length > 0:
                raw_body = self.rfile.read(length)
                msg = BytesParser(policy=email_default).parsebytes(
                    b"Content-Type: " + content_type.encode("utf-8") + b"\r\n\r\n" + raw_body
                )
                for part in msg.iter_parts():
                    fn = part.get_filename()
                    if fn:
                        safe_fn = os.path.basename(fn)
                        filepath = os.path.join(EXCEL_DIR, safe_fn)
                        with open(filepath, "wb") as f:
                            f.write(part.get_payload(decode=True))
                        with state_lock:
                            state["queued_df"] = None
                            state["queued_label"] = ""
                            state["queued_filenames"] = []
                            state["uploaded_filename"] = filepath
                            state["display_filename"] = safe_fn
                        add_log(f"Uploaded Excel sheet: {safe_fn}")
                        self._send_json({"ok": True, "filename": safe_fn})
                        return
            self._send_json({"ok": False, "error": "Invalid upload"}, 400)
        elif parsed.path == "/api/start":
            if not verify_license()["valid"]:
                self._send_json({"ok": False, "error": "Active subscription required."}, 403)
                return
            with state_lock:
                if state["is_running"]:
                    self._send_json({"ok": False, "error": "Already running."})
                    return
                q_df = state.get("queued_df")
                q_lbl = str(state.get("queued_label") or "")
                q_files = list(state.get("queued_filenames") or [])
                up_fn = state.get("uploaded_filename")
                if q_df is None and (not up_fn or not os.path.exists(up_fn)):
                    self._send_json({"ok": False, "error": "Please choose Excel file or click Enrich All Unenriched Balance."}, 400)
                    return
                state["is_running"] = True
                state["stop_requested"] = False
            if q_df is not None:
                threading.Thread(target=extraction_worker, kwargs={"queued_df": q_df.copy(), "queue_label": q_lbl, "source_filenames": q_files}, daemon=True).start()
            else:
                threading.Thread(target=extraction_worker, kwargs={"filepath": up_fn}, daemon=True).start()
            self._send_json({"ok": True})
        elif parsed.path == "/api/stop":
            play_ding()
            with state_lock:
                state["stop_requested"] = True
            add_log("Stop requested — finalizing partial S2 Excel output...")
            self._send_json({"ok": True})
        elif parsed.path == "/api/cloud_s2/claim_and_queue":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            tm_arg = str(body.get("teammate_name") or body.get("teammate") or "").strip()
            if "today_only" in body:
                to_arg = bool(body.get("today_only"))
            elif "include_older" in body:
                to_arg = not bool(body.get("include_older"))
            else:
                to_arg = False
            raw_lim = int(body.get("limit") or 0)
            lim_arg = 2000 if raw_lim <= 0 else min(2000, raw_lim)
            res = claim_and_queue_cloud_s2(
                batch_keys=body.get("batch_keys") or None,
                teammate_name=tm_arg,
                today_only=to_arg,
                limit=lim_arg,
            )
            self._send_json(res, 200 if res.get("ok") else 400)
        elif parsed.path == "/api/cloud_s2/release":
            release_cloud_s2_claims()
            self._send_json({"ok": True})
        elif parsed.path == "/api/vault/request_unlock":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            res = _vault_request_unlock(str(body.get("vault_id") or "").strip())
            self._send_json(res, 200 if res.get("ok") else 400)
        elif parsed.path == "/api/open_folder":
            if not _is_owner_laptop():
                self._send_json({"ok": False, "error": "Protected Teammate Vault — use Request Access for Admin approval."}, 403)
                return
            os.makedirs(EXTRACTED_EXCEL_DIR, exist_ok=True)
            open_path_os(EXTRACTED_EXCEL_DIR)
            self._send_json({"ok": True})
        elif parsed.path == "/api/install_chromium":
            _ensure_playwright_chromium_async()
            self._send_json({"ok": True, "chromium_setup": dict(chromium_setup_state)})
        elif parsed.path == "/api/apply_update":
            try:
                length = int(self.headers.get("Content-Length", 0))
                body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
                res = apply_engine_update(body.get("download_url", ""), body.get("version", ""))
                if not isinstance(res, dict):
                    res = {"ok": False, "error": "Unexpected update response format."}
                self._send_json(res, 200 if res.get("ok") else 400)
            except Exception as e:
                self._send_json({"ok": False, "error": f"Failed to apply update: {e}"}, 500)
        else:
            self.send_error(404)

def _is_port_listening_local(port):
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(0.35)
    try:
        return s.connect_ex(("127.0.0.1", int(port))) == 0
    finally:
        s.close()

def _open_standalone_ui_window(port):
    url = f"http://127.0.0.1:{port}"
    prof = os.path.join(BASE_DIR, ".app_ui_profile")
    try:
        os.makedirs(prof, exist_ok=True)
    except Exception:
        pass
    try:
        if sys.platform == "darwin":
            for bpath in (
                "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            ):
                if os.path.exists(bpath):
                    subprocess.Popen(
                        [bpath, f"--app={url}", f"--user-data-dir={prof}", "--window-size=560,790", "--window-position=600,40", "--no-first-run"],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                    )
                    return
            subprocess.Popen(["open", url])
            return
        elif sys.platform.startswith("win"):
            pf86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
            pf = os.environ.get("PROGRAMFILES", r"C:\Program Files")
            lad = os.environ.get("LOCALAPPDATA", "")
            for bpath in (
                os.path.join(pf86, "Microsoft", "Edge", "Application", "msedge.exe"),
                os.path.join(pf, "Microsoft", "Edge", "Application", "msedge.exe"),
                os.path.join(lad, "Microsoft", "Edge", "Application", "msedge.exe"),
                os.path.join(pf, "Google", "Chrome", "Application", "chrome.exe"),
                os.path.join(pf86, "Google", "Chrome", "Application", "chrome.exe"),
                os.path.join(lad, "Google", "Chrome", "Application", "chrome.exe"),
            ):
                if bpath and os.path.exists(bpath):
                    subprocess.Popen(
                        [bpath, f"--app={url}", f"--user-data-dir={prof}", "--window-size=560,800", "--window-position=600,30", "--no-first-run", "--no-default-browser-check"],
                        creationflags=0x08000000,
                    )
                    return
            webbrowser.open(url)
            return
        webbrowser.open(url)
    except Exception:
        try:
            webbrowser.open(url)
        except Exception:
            pass

def run_app():
    _seed_frozen_defaults()
    _start_vault_recovery_daemon()
    _start_windows_keep_awake_daemon()
    _ensure_playwright_chromium_async()
    if _IS_FROZEN and _is_port_listening_local(PORT):
        _open_standalone_ui_window(PORT)
        return
    threading.Thread(target=_warm_s1_caches_background, daemon=True).start()
    threading.Thread(target=_fleet_enriched_sync_background_loop, daemon=True).start()
    server = ThreadedHTTPServer(("127.0.0.1", PORT), RequestHandler)
    _active_http_server[0] = server
    print(f"Enricher Server running on http://127.0.0.1:{PORT}", flush=True)
    if _IS_FROZEN:
        def _launch_ui():
            time.sleep(0.45)
            _open_standalone_ui_window(PORT)
        threading.Thread(target=_launch_ui, daemon=True).start()
    try:
        _lic_st = verify_license()
        _open_lbl = f"App Opened ({'Unlocked' if _lic_st.get('valid') else 'Locked — Waiting Key'})"
        emit_telemetry(
            "app_opened",
            "Online",
            _open_lbl,
            send_telegram=(_IS_FROZEN or DEVICE_ID not in OWNER_WHITELIST),
        )
    except Exception:
        pass
    server.serve_forever()

if __name__ == "__main__":
    run_app()
