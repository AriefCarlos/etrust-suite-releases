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

PORT = 8765
_IS_FROZEN = bool(getattr(sys, "frozen", False))
BUNDLE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
BASE_DIR = (os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "ETrust_Suite", "ETrust_Extractor_S1") if sys.platform.startswith("win") else os.path.expanduser("~/ETrust_Suite/ETrust_Extractor_S1")) if _IS_FROZEN else os.path.dirname(os.path.abspath(__file__))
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
LICENSE_FILE = os.path.join(BASE_DIR, "license.txt")
HISTORY_FILE = os.path.join(BASE_DIR, "session_history.json")
DAILY_COUNTER_FILE = os.path.join(BASE_DIR, "daily_batch_counter.json")
LOCAL_ID_REGISTRY_FILE = os.path.join(BASE_DIR, "local_id_registry.json")
VERSION_FILE = os.path.join(BASE_DIR, "version.json")
BACKUPS_DIR = os.path.join(BASE_DIR, "BACKUPS")

def _unify_s1_excel_exports_once():
    """Copy existing historical S1 .xlsx exports into Desktop/ETrust_Extracted_Excel without deleting originals."""
    import shutil
    try:
        os.makedirs(EXTRACTED_EXCEL_DIR, exist_ok=True)
    except Exception:
        return
    for src_dir, only_prefixed in ((EXCEL_DIR, False), (DESKTOP_DIR, True)):
        if not os.path.isdir(src_dir):
            continue
        if os.path.realpath(src_dir) == os.path.realpath(EXTRACTED_EXCEL_DIR):
            continue
        try:
            for fn in os.listdir(src_dir):
                if not fn.lower().endswith(".xlsx") or fn.startswith("~$") or fn.startswith("S1_running_"):
                    continue
                if only_prefixed and not (fn.startswith("S1_") or fn.startswith("Batch")):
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

def _find_s1_excel_path(filename):
    safe_fn = os.path.basename(str(filename or "").strip())
    if not safe_fn:
        return ""
    for d in (EXTRACTED_EXCEL_DIR, EXCEL_DIR):
        cand = os.path.join(d, safe_fn)
        if os.path.isfile(cand):
            return cand
    return ""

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
        _unify_s1_excel_exports_once()
    if not _IS_FROZEN:
        return
    # Never overwrite license.txt or Excel_Files; seed/merge bundled telemetry_config.json
    # so teammate upgrades automatically inherit live Cloud Relay + Telegram config.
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
APP_CODE = "S1"
MASTER_SECRET = b"ETRUST_SUITE_V1_OFFLINE_HMAC_SECRET_2026_EC32F10E"
S1_APP_SALT = b"APP_SALT::ETRUST_EXTRACTOR_S1::PORT_8765"

os.makedirs(EXCEL_DIR, exist_ok=True)

state = {
    "is_running": False,
    "is_paused": False,
    "stop_requested": False,
    "status_mode": "",
    "status_alert": "",
    "logs": ["[System] E-trust Extractor S1 Ready. Enter starting ID and click Start."],
    "last_id": 0,
    "history": [],
    "current_records": [],
    "latest_records": [],
    "latest_filename": "",
    "duplicate_summary": None,
    "bypass_request": None,
}
state_lock = threading.Lock()
_totals_cache = {"ts": 0.0, "data": None}
state["progress"] = {
    "current": 0,
    "checked": 0,
    "total": 0,
    "target_saved": 0,
    "target_mode": "saved",
    "saved": 0,
    "percent": 0.0,
    "eta": "--:--",
    "eta_seconds": None,
    "eta_finish_time": "",
    "eta_label": "",
    "skipped_global_checked": 0,
    "fleet_skipped": 0,
    "leased_by_others": 0,
    "consecutive_empty": 0,
    "dead_zone_limit": 2000,
    "end_id_ceiling": 0,
    "chunk_num": 0,
    "force_recheck": False,
}
_loop_t0 = [None]
_eta_samples = deque(maxlen=20)
_save_eta_samples = deque(maxlen=15)
_last_save_ts_for_eta = [None]
DEFAULT_DEAD_ZONE_LIMIT = 2000
S1_SLIDING_WINDOW_SPAN = 10000
S1_MAX_CONSECUTIVE_EMPTY_WINDOWS = 25
_MYT_TZ = timezone(timedelta(hours=8))
_telemetry_lock = threading.Lock()
_last_live_emit = [0.0]
_last_cmd_poll = [0.0]
_pending_recent_ids = []
STALL_WATCHDOG_SEC = 120.0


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

def play_ding():
    wav_path = _resource_path("oven_ding.wav")
    if not os.path.exists(wav_path):
        wav_path = _resource_path("oven_ding.wav")
    try:
        if sys.platform == "darwin":
            subprocess.Popen(["afplay", wav_path])
        elif sys.platform.startswith("win"):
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
        elif sys.platform.startswith("win"):
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        else:
            play_ding()
    except Exception:
        play_ding()

def _compute_rolling_eta(samples, remaining, min_samples=4):
    """Compute rolling ETA from the last 15-20 active item durations (excluding instant auto-skips)."""
    rem = max(0, int(remaining or 0))
    if rem <= 0:
        return {"eta_seconds": 0, "eta_finish_time": "", "eta_label": "", "eta": "0s"}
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
    eta_ui = f"{eta_sec // 60}m {eta_sec % 60:02d}s" if eta_sec >= 60 else f"{eta_sec}s"
    return {
        "eta_seconds": eta_sec,
        "eta_finish_time": fin_hhmm,
        "eta_label": eta_lbl,
        "eta": eta_ui,
    }


def update_prog(
    done_idx,
    total,
    saved,
    skipped_global=None,
    leased_others=None,
    chunk_num=None,
    force_recheck=None,
    item_duration=None,
    saved_event=False,
    consecutive_empty=None,
    dead_zone_limit=None,
    end_id_ceiling=None,
):
    now_t = time.time()
    if done_idx <= 0 or _loop_t0[0] is None:
        _loop_t0[0] = now_t
        if done_idx <= 0:
            _eta_samples.clear()
            _save_eta_samples.clear()
            _last_save_ts_for_eta[0] = now_t
    if item_duration is not None:
        try:
            d_val = float(item_duration)
            if 0.05 <= d_val <= 180.0:
                _eta_samples.append(d_val)
        except Exception:
            pass
    if saved_event:
        if _last_save_ts_for_eta[0] is not None:
            dt_save = now_t - _last_save_ts_for_eta[0]
            if 0.15 <= dt_save <= 600.0:
                _save_eta_samples.append(dt_save)
        _last_save_ts_for_eta[0] = now_t

    tgt_saved = max(0, int(total or 0))
    sav_i = max(0, int(saved or 0))
    chk_i = max(0, int(done_idx or 0))
    pct = min(100.0, round((sav_i / float(tgt_saved)) * 100.0, 1)) if tgt_saved > 0 else 0.0
    rem_saves = max(0, tgt_saved - sav_i)
    if len(_save_eta_samples) >= 3:
        eta_info = _compute_rolling_eta(_save_eta_samples, rem_saves, min_samples=3)
    elif sav_i >= 3 and chk_i > 0 and len(_eta_samples) >= 4:
        avg_chk = sum(_eta_samples) / float(len(_eta_samples))
        save_rate = max(0.02, sav_i / float(chk_i))
        est_per_save = min(600.0, avg_chk / save_rate)
        eta_info = _compute_rolling_eta([est_per_save] * 4, rem_saves, min_samples=4)
    else:
        eta_info = _compute_rolling_eta([], rem_saves, min_samples=3)

    with state_lock:
        prev = state.get("progress") or {}
        sk_val = int(prev.get("skipped_global_checked", 0) if skipped_global is None else skipped_global)
        state["progress"] = {
            "current": chk_i,
            "checked": chk_i,
            "total": tgt_saved,
            "target_saved": tgt_saved,
            "target_mode": "saved",
            "saved": sav_i,
            "percent": pct,
            "eta": eta_info["eta"],
            "eta_seconds": eta_info["eta_seconds"],
            "eta_finish_time": eta_info["eta_finish_time"],
            "eta_label": eta_info["eta_label"],
            "skipped_global_checked": sk_val,
            "fleet_skipped": sk_val,
            "leased_by_others": int(prev.get("leased_by_others", 0) if leased_others is None else leased_others),
            "consecutive_empty": int(prev.get("consecutive_empty", 0) if consecutive_empty is None else consecutive_empty),
            "dead_zone_limit": int(prev.get("dead_zone_limit", DEFAULT_DEAD_ZONE_LIMIT) if dead_zone_limit is None else dead_zone_limit),
            "end_id_ceiling": int(prev.get("end_id_ceiling", 0) if end_id_ceiling is None else end_id_ceiling),
            "chunk_num": int(prev.get("chunk_num", 0) if chunk_num is None else chunk_num),
            "force_recheck": bool(prev.get("force_recheck", False) if force_recheck is None else force_recheck),
        }


def add_log(msg):
    timestamp = datetime.now().strftime("%H:%M:%S")
    entry = f"[{timestamp}] {msg}"
    print(entry, flush=True)
    with state_lock:
        state["logs"].append(entry)
        if len(state["logs"]) > 400:
            state["logs"] = state["logs"][-400:]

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
                "User-Agent": f"ETrust-S1-Updater/{cur_ver}",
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
        s1_obj = manifest.get("s1") if isinstance(manifest.get("s1"), dict) else {}
        latest = str(s1_obj.get("version") or manifest.get("s1_version") or manifest.get("version") or manifest.get("tag_name") or cur_ver).strip().lstrip("vV")
        rel_url = str(manifest.get("release_url") or "https://github.com/AriefCarlos/etrust-suite-releases/releases/latest").strip()
        if _IS_FROZEN:
            if sys.platform.startswith("win"):
                dl_url = str(s1_obj.get("win_zip_url") or manifest.get("s1_win_zip_url") or rel_url).strip()
            else:
                dl_url = str(s1_obj.get("mac_zip_url") or manifest.get("s1_mac_zip_url") or rel_url).strip()
        else:
            dl_url = str(s1_obj.get("url") or manifest.get("s1_url") or manifest.get("download_url") or "").strip()
            if not dl_url and isinstance(manifest.get("assets"), list):
                for asset in manifest["assets"]:
                    aname = str(asset.get("name") or "").lower()
                    if aname.endswith(".py") and ("extractor" in aname or "s1" in aname):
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
        req = urllib.request.Request(dl_url, headers={"User-Agent": "ETrust-S1-Updater/1.0"}, method="GET")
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
        tmp_dir = tempfile.mkdtemp(prefix="etrust_s1_upd_")
        zip_path = os.path.join(tmp_dir, "update.zip")
        with open(zip_path, "wb") as f:
            f.write(zip_bytes)

        if sys.platform.startswith("win"):
            with zipfile.ZipFile(zip_path, "r") as zf:
                exe_member = next((n for n in zf.namelist() if n.lower().endswith("etrust_s1_extractor.exe")), None)
                if not exe_member:
                    return {"ok": False, "error": "Downloaded zip did not contain ETrust_S1_Extractor.exe."}
                new_exe = os.path.join(tmp_dir, "ETrust_S1_Extractor.exe")
                with zf.open(exe_member) as src, open(new_exe, "wb") as dst:
                    shutil.copyfileobj(src, dst)
            cur_exe = os.path.abspath(sys.executable)
            bat_path = os.path.join(tmp_dir, "apply_s1_update.bat")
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
            return {"ok": True, "version": target_ver or info["version"], "message": f"Updating ETrust_S1_Extractor.exe to v{target_ver}..."}

        # macOS compiled .app self-update
        ext_dir = os.path.join(tmp_dir, "extracted")
        os.makedirs(ext_dir, exist_ok=True)
        subprocess.run(["ditto", "-x", "-k", zip_path, ext_dir], check=True)
        new_app = ""
        for root_d, dirs, _ in os.walk(ext_dir):
            for d in dirs:
                if d == "ETrust_S1_Extractor.app":
                    new_app = os.path.join(root_d, d)
                    break
            if new_app:
                break
        if not new_app:
            return {"ok": False, "error": "Downloaded Mac zip did not contain ETrust_S1_Extractor.app."}
        cur_app = os.path.abspath(sys.executable)
        while cur_app != "/" and not cur_app.endswith(".app"):
            cur_app = os.path.dirname(cur_app)
        if not cur_app.endswith(".app"):
            return {"ok": False, "error": "Could not locate active .app bundle path."}
        # If launched from read-only macOS AppTranslocation, install updated .app cleanly into Desktop
        target_app = cur_app
        if "/AppTranslocation/" in cur_app or not os.access(os.path.dirname(cur_app), os.W_OK):
            target_app = os.path.expanduser("~/Desktop/ETrust_S1_Extractor.app")
        sh_path = os.path.join(tmp_dir, "apply_s1_update.sh")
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
        return {"ok": True, "version": target_ver or info["version"], "message": f"Updating ETrust_S1_Extractor.app to v{target_ver}..."}
    except Exception as e:
        return {"ok": False, "error": f"Failed to install downloaded update package: {e}"}

def apply_engine_update(download_url="", new_version=""):
    with state_lock:
        if state["is_running"]:
            return {"ok": False, "error": "Cannot apply update while an extraction is running. Stop or wait for completion first."}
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
        req = urllib.request.Request(dl_url, headers={"User-Agent": "ETrust-S1-Updater/1.0"}, method="GET")
        ssl_ctx = _build_ssl_context()
        open_kw = {"timeout": 15.0}
        if ssl_ctx is not None:
            open_kw["context"] = ssl_ctx
        with urllib.request.urlopen(req, **open_kw) as resp:
            raw_bytes = resp.read()
        new_src = raw_bytes.decode("utf-8")
        if len(new_src) < 1000 or 'APP_CODE = "S1"' not in new_src:
            return {"ok": False, "error": "Downloaded file failed S1 integrity verification."}
        target_script = os.path.abspath(__file__)
        compile(new_src, target_script, "exec")
        os.makedirs(BACKUPS_DIR, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        bak_path = os.path.join(BACKUPS_DIR, f"extractor_pre_update_{ts}.py.bak")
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
        add_log(f"🔄 Updated S1 engine to v{info['version']}. Restarting safely (license, telemetry & Excel preserved)...")
        def _restart_later():
            time.sleep(0.9)
            try:
                if _active_http_server[0] is not None:
                    _active_http_server[0].server_close()
            except Exception:
                pass
            os.execv(sys.executable, [sys.executable, target_script])
        threading.Thread(target=_restart_later, daemon=True).start()
        return {"ok": True, "version": info["version"], "message": f"Updated to v{info['version']} — restarting S1..."}
    except SyntaxError as se:
        return {"ok": False, "error": f"Update rejected (syntax check failed): {se}"}
    except Exception as e:
        _, err_msg = _classify_update_error(e, action="Update install")
        return {"ok": False, "error": err_msg}

_telemetry_err_ts = {}
_client_dup_notified = {}
_ssl_ctx_default = _build_ssl_context()
_http_opener = (
    urllib.request.build_opener(
        urllib.request.HTTPRedirectHandler(),
        urllib.request.HTTPSHandler(context=_ssl_ctx_default),
    )
    if _ssl_ctx_default is not None
    else urllib.request.build_opener(urllib.request.HTTPRedirectHandler())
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
    # 1. Local S3 registry (on owner MacBook)
    reg_path = os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/device_names.json")
    if os.path.exists(reg_path):
        try:
            with open(reg_path, "r", encoding="utf-8") as f:
                reg = json.load(f)
            if isinstance(reg, dict) and reg.get(did):
                return str(reg[did]).strip()
        except Exception:
            pass
    # 2. Local cached profile resolved from S3 / Cloud Relay
    prof_path = os.path.join(BASE_DIR, "teammate_profile.json")
    if os.path.exists(prof_path):
        try:
            with open(prof_path, "r", encoding="utf-8") as f:
                prof = json.load(f)
            if isinstance(prof, dict) and prof.get(did):
                return str(prof[did]).strip()
        except Exception:
            pass
    # 3. Embedded device_names map in telemetry_config.json (seeded by S3 packager)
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
                    "User-Agent": "ETrust-S1-Telemetry/1.3.2",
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
            # Handle explicit 301/302/303/307/308 redirect from Google Apps Script if opener didn't follow
            if he.code in (301, 302, 303, 307, 308):
                loc = he.headers.get("Location")
                if loc:
                    try:
                        req2 = urllib.request.Request(loc, headers={"User-Agent": "ETrust-S1-Telemetry/1.3.2"}, method="GET")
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
                "User-Agent": "ETrust-S1-Telemetry/1.3.2",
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
    """Immediately send direct Telegram duplicate warning when Cloud Relay detects row-level duplicate on a remote teammate."""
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
        f"📊 <b>Duplicates Found:</b> <b>{cnt}</b> customer ID(s)",
        f"🧑‍🤝‍🧑 <b>Originally Extracted By:</b> {orig_str}",
    ]
    if sample_str:
        lines.append(f"🔎 <b>Sample Duplicate IDs:</b> {sample_str}{extra}")
    if sess:
        lines.append(f"🏷️ <b>Session:</b> <code>{_html.escape(sess)}</code>")
    lines.append(f"🕒 <i>{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</i>")
    _send_direct_telegram_html("\n".join(lines), cfg=cfg)

def _parse_range_from_target(target_str):
    m = re.search(r"(\d{4,})\s*(?:→|->|to|-)\s*(\d{4,})", str(target_str or ""))
    if not m:
        return 0, 0
    a, b = int(m.group(1)), int(m.group(2))
    return (min(a, b), max(a, b))

def _check_prestart_range_overlap(start_num, end_num, session_code=""):
    """Check requested Start ID -> End ID against S3/Cloud Relay batches, active fleet sessions, and saved IDs.
    Immediately sends a 🚨 DUPLICATE RANGE WARNING to Telegram if any overlap is found.
    Returns (has_overlap, overlaps_list).
    """
    overlaps = []
    try:
        cfg = _load_telemetry_config()
        if not cfg.get("enabled", True):
            return False, []
        my_name = _resolve_teammate_name(DEVICE_ID) or "Unregistered"
        s3_local_ok = False
        local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
        s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
        res_local = _post_json_safe(
            f"{s3_base}/api/check_range_overlap",
            {
                "device_id": DEVICE_ID,
                "teammate_name": my_name,
                "app": APP_CODE,
                "session_code": session_code,
                "range_start": int(start_num),
                "range_end": int(end_num),
                "notify_telegram": True,
            },
            timeout=3.0,
        )
        if isinstance(res_local, dict) and res_local.get("ok"):
            s3_local_ok = True
            ov = res_local.get("overlaps") or []
            if ov:
                add_log(f"⚠️ Pre-start duplicate range warning: {len(ov)} overlap(s) detected by S3.")
                return True, ov

        # Remote teammate path (or secondary cloud check): query Cloud Relay fleet + batches + registry
        cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
        if cloud_url.startswith(("http://", "https://")):
            sep = "&" if "?" in cloud_url else "?"
            cd = _get_json_safe(f"{cloud_url}{sep}action=fleet", timeout=10.0, log_errors=True, label="RangeCheck")
            if isinstance(cd, dict) and cd.get("ok"):
                dn_map = dict(cfg.get("device_names") or {})
                if isinstance(cd.get("device_names"), dict):
                    dn_map.update(cd["device_names"])
                def _nm(did_val, fallback):
                    d_u = str(did_val or "").strip().upper()
                    return str(dn_map.get(d_u) or fallback or d_u or "Teammate").strip()

                # 1. Check logged batches
                for b in (cd.get("batches") or []):
                    if not isinstance(b, dict):
                        continue
                    if session_code and str(b.get("session_code") or "") == session_code:
                        continue
                    bs = int(b.get("actual_start_id") or 0)
                    be = int(b.get("actual_end_id") or 0)
                    if bs > 0 and be >= bs and max(start_num, bs) <= min(end_num, be):
                        ov_s, ov_e = max(start_num, bs), min(end_num, be)
                        overlaps.append({
                            "source": "Previous Batch",
                            "overlap_start": ov_s,
                            "overlap_end": ov_e,
                            "owner_name": _nm(b.get("device_id"), b.get("teammate_name") or b.get("first_name")),
                            "owner_device_id": str(b.get("device_id") or "").upper(),
                            "detail": str(b.get("final_filename") or f"Batch {b.get('batch_num', '')}"),
                        })

                # 2. Check active / recent fleet sessions
                now_ts = time.time()
                for frow in (cd.get("fleet") or []):
                    if not isinstance(frow, dict):
                        continue
                    if str(frow.get("app") or "S1").upper() != "S1":
                        continue
                    if session_code and str(frow.get("session_code") or "") == session_code:
                        continue
                    st = str(frow.get("status") or "").lower()
                    l_ts = float(frow.get("last_seen_ts") or 0)
                    if st not in ("running", "paused", "started", "completed", "stopped", "crashed") or (now_ts - l_ts) > 86400:
                        continue
                    fs = int(frow.get("range_start") or 0)
                    fe = int(frow.get("range_end") or 0)
                    if not (fs > 0 and fe >= fs):
                        fs, fe = _parse_range_from_target(frow.get("target") or frow.get("target_desc") or "")
                    if fs > 0 and fe >= fs and max(start_num, fs) <= min(end_num, fe):
                        ov_s, ov_e = max(start_num, fs), min(end_num, fe)
                        overlaps.append({
                            "source": f"Fleet Session ({frow.get('status', '')})",
                            "overlap_start": ov_s,
                            "overlap_end": ov_e,
                            "owner_name": _nm(frow.get("device_id"), frow.get("teammate_name")),
                            "owner_device_id": str(frow.get("device_id") or "").upper(),
                            "detail": str(frow.get("session_code") or frow.get("target") or ""),
                        })

                # 3. Check saved IDs in Cloud extracted_registry
                reg_hits_by_owner = {}
                for rk, rrec in (cd.get("extracted_registry") or {}).items():
                    if not isinstance(rrec, dict) or rrec.get("saved") is False:
                        continue
                    parts = str(rk).split(":", 2)
                    if len(parts) == 3 and parts[0] == "S1" and parts[1].upper() in ("ID", "CID") and parts[2].isdigit():
                        cid_i = int(parts[2])
                        if start_num <= cid_i <= end_num:
                            if session_code and str(rrec.get("session_code") or "") == session_code:
                                continue
                            odid = str(rrec.get("device_id") or "").upper()
                            onm = _nm(odid, rrec.get("teammate_name"))
                            reg_hits_by_owner.setdefault((odid, onm), []).append(cid_i)
                for (odid, onm), cids in reg_hits_by_owner.items():
                    overlaps.append({
                        "source": "Saved IDs Registry",
                        "overlap_start": min(cids),
                        "overlap_end": max(cids),
                        "owner_name": onm,
                        "owner_device_id": odid,
                        "detail": f"{len(cids)} saved ID(s)",
                    })

        if overlaps and not s3_local_ok:
            # Deduplicate overlap summary lines
            seen_ov = set()
            uniq_ov = []
            for o in overlaps:
                k = (o["overlap_start"], o["overlap_end"], o["owner_device_id"], o["source"])
                if k not in seen_ov:
                    seen_ov.add(k)
                    uniq_ov.append(o)
            ov_min = min(o["overlap_start"] for o in uniq_ov)
            ov_max = max(o["overlap_end"] for o in uniq_ov)
            ov_lines = []
            for o in uniq_ov[:6]:
                od = f" (<code>{_html.escape(o['owner_device_id'])}</code>)" if o["owner_device_id"] else ""
                ov_lines.append(
                    f"  • <code>{o['overlap_start']} → {o['overlap_end']}</code> — "
                    f"<b>{_html.escape(o['owner_name'])}</b>{od} [{_html.escape(o['source'])}: {_html.escape(o['detail'])}]"
                )
            msg = "\n".join([
                "🚨 <b>DUPLICATE RANGE WARNING</b>",
                f"👤 <b>Overlapping Teammate:</b> {_html.escape(my_name)} (<code>{_html.escape(DEVICE_ID)}</code> · <b>S1</b>)",
                f"🎯 <b>Requested Range:</b> <code>{start_num} → {end_num}</code> ({end_num - start_num + 1} IDs)",
                f"📐 <b>Overlapping Range:</b> <code>{ov_min} → {ov_max}</code>",
                "🧑‍🤝‍🧑 <b>Already Extracted / Active By:</b>",
                *ov_lines,
                f"🏷️ <b>Session:</b> <code>{_html.escape(session_code)}</code>",
                f"🕒 <i>{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</i>",
            ])
            _send_direct_telegram_html(msg, cfg=cfg)
            add_log(f"⚠️ Pre-start duplicate range warning sent ({ov_min} → {ov_max}).")
            return True, uniq_ov
        return bool(overlaps), overlaps
    except Exception as e:
        _log_telemetry_error("RangeCheck", e)
        return False, []

def _format_telegram_html(payload):
    ev = str(payload.get("event") or "").lower()
    badge_map = {
        "app_opened": "🟢 <b>App Opened</b>",
        "license_activated": "🔑 <b>License Activated</b>",
        "started": "🚀 <b>Extraction Started</b>",
        "paused": "⏸️ <b>Paused</b>",
        "resumed": "▶️ <b>Resumed</b>",
        "stopped": "🛑 <b>Stopped</b>",
        "completed": "✅ <b>Batch Completed &amp; Excel Saved</b>",
        "dead_zone": "🛑 <b>Dead-Zone Safety Stop — Auto-Stopped</b>",
        "crashed": "💥 <b>Tab Crashed (Aw, Snap!)</b>",
        "stalled": "⏱️ <b>Stalled (&gt;2 min) — Auto-Stopped</b>",
        "error": "🚨 <b>Error / Bug Alert</b>",
    }
    header = badge_map.get(ev, f"ℹ️ <b>{_html.escape(ev.title())}</b>")
    name = payload.get("teammate_name") or "Unregistered"
    _ltag = ""
    lines = [
        f"{_ltag}{header} — <b>E-Trust {_html.escape(payload.get('app', 'S1'))}</b>",
        f"👤 <b>Teammate:</b> {_html.escape(name)} (<code>{_html.escape(payload.get('device_id', ''))}</code>)",
    ]
    if payload.get("app_version"):
        lines.append(f"📦 <b>Version:</b> <code>v{_html.escape(str(payload.get('app_version')))}</code>")
    if payload.get("session_code"):
        lines.append(f"🏷️ <b>Session:</b> <code>{_html.escape(payload.get('session_code', ''))}</code>")
    if payload.get("batch_num"):
        lines.append(f"🔢 <b>Batch:</b> <code>Batch{payload.get('batch_num')}</code>")
    if payload.get("target"):
        lbl_t = "🎯 <b>Range:</b>" if ev not in ("app_opened", "license_activated") else "ℹ️ <b>Status:</b>"
        lines.append(f"{lbl_t} <code>{_html.escape(str(payload.get('target')))}</code>")
    if ev not in ("app_opened", "license_activated"):
        _sav = int(payload.get("saved", 0) or 0)
        _tgt = int(payload.get("target_saved") or payload.get("total", 0) or 0)
        _chk = int(payload.get("current", 0) or 0)
        _fsk = int(payload.get("fleet_skipped", payload.get("skipped_global_checked", 0)) or 0)
        _pct = min(100.0, round((_sav / float(_tgt)) * 100.0, 1)) if _tgt > 0 else 0.0
        lines.append(
            f"📊 <b>Saved:</b> <b>{_sav:,} / {_tgt:,}</b> ({_pct:.1f}%) | "
            f"<b>Checked:</b> {_chk:,} | <b>Fleet Skipped:</b> {_fsk:,}"
        )
    out_fn = (payload.get("output_filename") or "").strip()
    if out_fn:
        lines.append(f"📄 <b>Excel Saved:</b> <code>{_html.escape(out_fn)}</code>")
    last_saved = payload.get("last_extracted_id")
    cur_item = payload.get("current_item")
    if ev not in ("app_opened", "license_activated"):
        if last_saved:
            lines.append(f"💾 <b>Last Extracted ID:</b> <code>{_html.escape(str(last_saved))}</code>")
        elif cur_item:
            lines.append(f"🔎 <b>Current ID:</b> <code>{_html.escape(str(cur_item))}</code>")
    err = (payload.get("error") or "").strip()
    if err:
        snippet = err[-750:] if len(err) > 750 else err
        lbl = "📌 <b>Alert Details:</b>" if ev in ("stalled", "crashed", "dead_zone") else "🧨 <b>Error Trace:</b>"
        lines.append(f"{lbl}\n<pre>{_html.escape(snippet)}</pre>")
    lines.append(f"🕒 <i>{_html.escape(payload.get('timestamp', ''))}</i>")
    return "\n".join(lines)

def emit_telemetry(
    event,
    status,
    target_label,
    current=0,
    total=0,
    saved=0,
    current_item="",
    error_trace="",
    send_telegram=True,
    session_code="",
    recent_ids=None,
    last_extracted_id="",
    range_start=None,
    range_end=None,
    batch_num=None,
    output_filename="",
    batch_entry=None,
    range_warned=False,
    auto_skip_mode=True,
    bypass_request=None,
    existing_batches=None,
):
    batch_copy = list(recent_ids) if recent_ids else []
    b_entry_copy = dict(batch_entry) if isinstance(batch_entry, dict) else None
    byp_copy = dict(bypass_request) if isinstance(bypass_request, dict) else None
    ex_bat_copy = list(existing_batches) if isinstance(existing_batches, list) else None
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
                "current": int(current or 0),
                "processed_count": int(current or 0),
                "total": int(total or 0),
                "total_target": int(total or 0),
                "target_saved": int(total or 0),
                "target_mode": "saved",
                "saved": int(saved or 0),
                "saved_count": int(saved or 0),
                "skipped_global_checked": int(_p_snap.get("skipped_global_checked") or 0),
                "fleet_skipped": int(_p_snap.get("skipped_global_checked") or 0),
                "consecutive_empty": int(_p_snap.get("consecutive_empty") or 0),
                "dead_zone_limit": int(_p_snap.get("dead_zone_limit") or DEFAULT_DEAD_ZONE_LIMIT),
                "end_id_ceiling": int(_p_snap.get("end_id_ceiling") or 0),
                "current_id": str(current_item or ""),
                "current_item": str(current_item or ""),
                "last_extracted_id": str(last_extracted_id or ""),
                "output_filename": str(output_filename or ""),
                "eta_seconds": _p_snap.get("eta_seconds") if _is_active_ev else None,
                "eta_finish_time": str(_p_snap.get("eta_finish_time") or "") if _is_active_ev else "",
                "eta_label": str(_p_snap.get("eta_label") or "") if _is_active_ev else "",
                "recent_ids": batch_copy,
                "error": str(error_trace or ""),
                "auto_skip_mode": bool(auto_skip_mode),
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "timestamp_utc": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
            }
            if range_start is not None:
                payload["range_start"] = int(range_start)
            if range_end is not None:
                payload["range_end"] = int(range_end)
            if batch_num is not None:
                payload["batch_num"] = int(batch_num)
            if b_entry_copy is not None:
                payload["batch_entry"] = b_entry_copy
            if byp_copy is not None:
                payload["bypass_request"] = byp_copy
            if ex_bat_copy is not None:
                payload["existing_batches"] = ex_bat_copy
            if range_warned:
                payload["range_warned"] = True

            # 1. Direct Telegram notification first so owner is notified immediately even if MacBook is asleep
            tg_sent = False
            _want_tg = bool(send_telegram and cfg.get("telegram_enabled", True))
            if _want_tg:
                tg_sent = _send_direct_telegram_html(_format_telegram_html(payload), cfg=cfg)
            payload["direct_tg_sent"] = bool(tg_sent)

            # 2. Local S3 (127.0.0.1:8777 when running on Owner MacBook)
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

            # 3. Google Apps Script Cloud Relay (with 302 redirect handling, 15s timeout & retry)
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
                    if resp2.get("duplicate_alert") and not local_s3_ok and not auto_skip_mode:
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

def compute_s1_signature(device_id, duration_token, expiry_ymd):
    canonical_payload = f"{APP_CODE}|{device_id}|{duration_token}|{expiry_ymd}".encode("utf-8")
    digest = hmac.new(MASTER_SECRET + b"::" + S1_APP_SALT, canonical_payload, hashlib.sha256).hexdigest().upper()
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
            "status": "No Active Subscription",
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
            "status": "Invalid Key Format (Expected ET-S1-...)",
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

    expected_sig = compute_s1_signature(key_dev_id, str(days_int), expiry_ymd)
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

def load_history():
    with state_lock:
        if os.path.exists(HISTORY_FILE):
            try:
                with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    state["last_id"] = int(data.get("last_id", 0) or 0)
                    state["history"] = data.get("history", [])
            except Exception:
                pass

def save_history_record(start_num, end_num, count_found, filename, batch_num=0, date_str=""):
    with state_lock:
        state["last_id"] = int(end_num)
        now_dt = datetime.now()
        d_str = date_str or now_dt.strftime("%Y-%m-%d")
        record = {
            "timestamp": now_dt.strftime("%Y-%m-%d %H:%M"),
            "date": d_str,
            "batch_num": int(batch_num or 0),
            "start_id": int(start_num),
            "end_id": int(end_num),
            "records_found": int(count_found),
            "filename": filename if count_found > 0 else ""
        }
        state["history"].insert(0, record)
        state["history"] = state["history"][:80]
        payload = {"last_id": state["last_id"], "history": state["history"]}
        try:
            with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=2, ensure_ascii=False)
        except Exception:
            pass
    _totals_cache["ts"] = 0.0

load_history()

def _resolve_first_name():
    full = _resolve_teammate_name(DEVICE_ID)
    if not full:
        cfg = _load_telemetry_config()
        full = str(cfg.get("teammate_name") or cfg.get("first_name") or "").strip()
    tok = (full.split()[0] if full.split() else "").strip()
    cleaned = re.sub(r"[^A-Za-z0-9]", "", tok)
    if not cleaned:
        return "Arief" if DEVICE_ID in OWNER_WHITELIST else "Agent"
    return cleaned[0].upper() + cleaned[1:] if len(cleaned) > 1 else cleaned.upper()

def _local_next_global_batch_num():
    """Continuous non-resetting global Batch counter fallback (never resets at midnight)."""
    data = {}
    if os.path.exists(DAILY_COUNTER_FILE):
        try:
            with open(DAILY_COUNTER_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                data = raw
        except Exception:
            pass
    best = int(data.get("global_batch_seq") or 0)
    # Seed from highest Batch<N> across existing local files and history
    for _bdir in (EXTRACTED_EXCEL_DIR, EXCEL_DIR):
        if os.path.isdir(_bdir):
            try:
                for fn in os.listdir(_bdir):
                    if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                        continue
                    mb = re.search(r"Batch(\d+)", fn, flags=re.IGNORECASE)
                    if mb:
                        best = max(best, int(mb.group(1)))
            except Exception:
                pass
    with state_lock:
        for h in state.get("history", []):
            best = max(best, int(h.get("batch_num") or 0))
            mb = re.search(r"Batch(\d+)", str(h.get("filename") or ""), flags=re.IGNORECASE)
            if mb:
                best = max(best, int(mb.group(1)))
    next_n = best + 1
    data["global_batch_seq"] = next_n
    try:
        with open(DAILY_COUNTER_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass
    return next_n

def _load_local_id_registry_cache():
    """Load merged local + bundled seed Customer ID registry ({cid: {batch_num, batch_label, excel_filename, extractor_name, date}})."""
    merged = {}
    for p in (os.path.join(BUNDLE_DIR, "id_registry_seed.json"), LOCAL_ID_REGISTRY_FILE):
        if os.path.isfile(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, dict):
                    for cid, v in raw.items():
                        if not isinstance(v, dict):
                            continue
                        merged[str(cid)] = {
                            "batch_num": int(v.get("batch_num", v.get("b", 0)) or 0),
                            "batch_label": str(v.get("batch_label", v.get("l", "")) or ""),
                            "excel_filename": str(v.get("excel_filename", v.get("f", "")) or ""),
                            "extractor_name": str(v.get("extractor_name", v.get("e", "")) or ""),
                            "date": str(v.get("date", v.get("d", "")) or ""),
                        }
            except Exception:
                pass
    return merged

def _save_local_id_registry_entries(records, batch_num, excel_filename, extractor_name, date_str):
    if not records:
        return
    try:
        cur = {}
        if os.path.isfile(LOCAL_ID_REGISTRY_FILE):
            with open(LOCAL_ID_REGISTRY_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                cur = raw
        bl = f"Batch{int(batch_num)}" if int(batch_num or 0) > 0 else ""
        changed = False
        for r in records:
            cid = str(r.get("Customer ID") or r.get("customer_id") or "").strip().lstrip("'")
            if cid and cid.isdigit() and cid not in cur:
                cur[cid] = {
                    "b": int(batch_num or 0),
                    "l": bl,
                    "f": str(excel_filename or ""),
                    "e": str(extractor_name or ""),
                    "d": str(date_str or ""),
                }
                changed = True
        if changed:
            tmp = LOCAL_ID_REGISTRY_FILE + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(cur, f, ensure_ascii=False, separators=(",", ":"))
            os.replace(tmp, LOCAL_ID_REGISTRY_FILE)
    except Exception:
        pass

def _check_range_global_registry(start_num, end_num):
    """Check all Customer IDs in [start_num..end_num] against S3 / Cloud Relay / local global registry BEFORE scraping."""
    s_i = int(start_num)
    e_i = int(end_num)
    targets = [str(n) for n in range(s_i, e_i + 1)]
    existing_ids = {}
    cfg = _load_telemetry_config()
    local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
    s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"

    # 1. Local S3 registry (authoritative on owner MacBook, <5ms)
    res_s3 = _post_json_safe(
        f"{s3_base}/api/registry/check_range",
        {"start_id": s_i, "end_id": e_i},
        timeout=4.0,
        log_errors=False,
    )
    if isinstance(res_s3, dict) and res_s3.get("ok"):
        for cid, info in (res_s3.get("existing_ids") or {}).items():
            if isinstance(info, dict):
                existing_ids[str(cid)] = info
    else:
        # 2. Remote teammate path: merge local/bundled seed + Cloud Relay v1.4 check_range (or v1.0 fleet fallback)
        local_cache = _load_local_id_registry_cache()
        for cid in targets:
            if cid in local_cache:
                existing_ids[cid] = local_cache[cid]
        cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
        if cloud_url.startswith(("http://", "https://")):
            res_c = _post_json_safe(
                cloud_url,
                {
                    "action": "check_range",
                    "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
                    "start_id": s_i,
                    "end_id": e_i,
                },
                timeout=12.0,
                log_errors=False,
            )
            if isinstance(res_c, dict) and res_c.get("ok") and isinstance(res_c.get("existing_ids"), dict):
                for cid, info in res_c["existing_ids"].items():
                    if isinstance(info, dict) and str(cid) not in existing_ids:
                        existing_ids[str(cid)] = info
            else:
                # Compatible fallback if Apps Script is still v1.0
                sep = "&" if "?" in cloud_url else "?"
                cd = _get_json_safe(f"{cloud_url}{sep}action=fleet", timeout=10.0, log_errors=False)
                if isinstance(cd, dict) and cd.get("ok"):
                    for rk, rrec in (cd.get("extracted_registry") or {}).items():
                        if not isinstance(rrec, dict) or rrec.get("saved") is False:
                            continue
                        parts = str(rk).split(":", 2)
                        if len(parts) == 3 and parts[0] == "S1" and parts[1].upper() in ("ID", "CID") and parts[2] in targets:
                            cid = parts[2]
                            if cid not in existing_ids:
                                existing_ids[cid] = {
                                    "batch_num": int(rrec.get("batch_num") or 0),
                                    "batch_label": str(rrec.get("batch_label") or rrec.get("session_code") or "Cloud Batch"),
                                    "excel_filename": str(rrec.get("excel_filename") or ""),
                                    "extractor_name": str(rrec.get("teammate_name") or "Teammate"),
                                    "date": str(rrec.get("timestamp") or "")[:10],
                                }

    new_ids = [cid for cid in targets if cid not in existing_ids]
    groups = {}
    for cid, info in existing_ids.items():
        bl = str(info.get("batch_label") or (f"Batch{info.get('batch_num')}" if info.get("batch_num") else "Existing"))
        efn = str(info.get("excel_filename") or "")
        ex_nm = str(info.get("extractor_name") or "")
        gk = (bl, efn, ex_nm)
        g = groups.setdefault(gk, {
            "batch_num": int(info.get("batch_num") or 0),
            "batch_label": bl,
            "excel_filename": efn,
            "extractor_name": ex_nm,
            "date": str(info.get("date") or ""),
            "count": 0,
        })
        g["count"] += 1
    existing_batches = sorted(groups.values(), key=lambda x: (-int(x["count"]), int(x["batch_num"] or 999999)))
    return {
        "existing_ids": existing_ids,
        "new_ids": new_ids,
        "existing_batches": existing_batches,
        "total_requested": len(targets),
        "existing_count": len(existing_ids),
        "new_count": len(new_ids),
    }

def _record_ids_to_global_registry(records, batch_num, excel_filename, date_str):
    if not records:
        return
    first_name = _resolve_first_name()
    _save_local_id_registry_entries(records, batch_num, excel_filename, first_name, date_str)
    id_items = [
        {"customer_id": str(r.get("Customer ID") or "").strip(), "order_no": str(r.get("Order Number") or "").strip(), "saved": True}
        for r in records
        if str(r.get("Customer ID") or "").strip().isdigit()
    ]
    if not id_items:
        return
    def _w():
        try:
            cfg = _load_telemetry_config()
            local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
            s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
            payload = {
                "action": "record_ids",
                "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
                "ids": id_items,
                "batch_num": int(batch_num or 0),
                "batch_label": f"Batch{int(batch_num)}" if int(batch_num or 0) > 0 else "",
                "excel_filename": str(excel_filename or ""),
                "extractor_name": first_name,
                "device_id": DEVICE_ID,
                "date": str(date_str or ""),
                "source": "S1_BATCH",
            }
            res = _post_json_safe(f"{s3_base}/api/registry/record_ids", payload, timeout=4.0, log_errors=False)
            if not (isinstance(res, dict) and res.get("ok")):
                cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
                if cloud_url.startswith(("http://", "https://")):
                    payload["ids"] = [x["customer_id"] for x in id_items[:2000]]
                    _post_json_safe(cloud_url, payload, timeout=15.0, log_errors=False)
        except Exception:
            pass
    threading.Thread(target=_w, daemon=True).start()

DEFAULT_MASTER_SHEET_ID = "1SrY3SkD8TYONI0qAG9_OlvZG2ZXL6IQ0LK2101_p10o"

def _send_info_only_excel_dup_check(start_num, end_num, session_code):
    """Non-blocking info-only check against S3's rebuilt historical Excel index (never blocks or pauses S1)."""
    def _w():
        try:
            cfg = _load_telemetry_config()
            local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
            s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
            teammate_nm = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name()
            _post_json_safe(
                f"{s3_base}/api/registry/info_check_range",
                {
                    "start_id": int(start_num),
                    "end_id": int(end_num),
                    "device_id": DEVICE_ID,
                    "teammate_name": teammate_nm,
                    "session_code": str(session_code or ""),
                },
                timeout=4.0,
                log_errors=False,
            )
        except Exception:
            pass
    threading.Thread(target=_w, daemon=True).start()

def _normalize_malaysian_ic(val):
    s = "" if val is None else str(val).strip()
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

def _clean_text_id(val):
    s = "" if val is None else str(val).strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    if s.startswith("'"):
        s = s[1:].strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s

def _push_s1_batch_to_master_sheet(records, batch_label, date_str, who_name, excel_filename, vault_id=""):
    """Automatically push completed S1 batch rows (A:G + metadata) to EXTRACTED CD MASTER via S3 -> Cloud Relay."""
    if not records:
        return
    rows_payload = []
    for r in records:
        cid = _clean_text_id(r.get("Customer ID") or r.get("CUSTOMER ID"))
        if not cid:
            continue
        rows_payload.append([
            cid,
            _clean_text_id(r.get("Order Number") or r.get("ORDER NUMBER")),
            str(r.get("Customer Name") or r.get("CUSTOMER NAME") or "").strip(),
            _normalize_malaysian_ic(r.get("NRIC") or r.get("CUSTOMER IC")),
            str(r.get("Product") or r.get("PRODUCT") or "").strip(),
            "",
            "",
        ])
    if not rows_payload:
        return
    def _w():
        try:
            ok_sync = _push_s1_rows_payload_sync(rows_payload, batch_label, date_str, who_name, excel_filename)
            if ok_sync and vault_id:
                _vault_mark_flag(vault_id, gsheet_synced=True)
        except Exception as e:
            add_log(f"⚠️ Master Sheet sync skipped: {e}")
    threading.Thread(target=_w, daemon=True).start()

def _push_s1_rows_payload_sync(rows_payload, batch_label, date_str, who_name, excel_filename):
    if not rows_payload:
        return False
    cfg = _load_telemetry_config()
    local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
    s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
    payload = {
        "action": "ingest_batch_to_master",
        "sheet_id": DEFAULT_MASTER_SHEET_ID,
        "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
        "batch_label": str(batch_label or "Batch"),
        "date": str(date_str or datetime.now().strftime("%Y-%m-%d")),
        "type": "Extract",
        "who": str(who_name or _resolve_first_name()),
        "filename": str(excel_filename or ""),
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
                res = _post_json_safe(cloud_url, payload, timeout=65.0, log_errors=(attempt == len(backoff_delays)), label="MasterSheetS1Sync", retries=0)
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
            add_log(f"⏳ Master Sheet lock busy — retrying S1 sync ({batch_label}) in {wait_s:.1f}s (attempt {attempt + 1}/{len(backoff_delays)})...")
            time.sleep(wait_s)
        else:
            break
    if isinstance(res, dict) and res.get("ok"):
        add_log(
            f"☁️ Synced {batch_label} ({len(rows_payload)} rows) to EXTRACTED CD MASTER: "
            f"+{res.get('added_to_sheet', 0)} SHEET, {res.get('routed_to_duplicates', 0)} Duplicates, archived to S1 tab."
        )
        return True
    elif isinstance(res, dict) and res.get("error"):
        add_log(f"⚠️ Master Sheet sync note: {str(res.get('error'))[:160]}")
    else:
        add_log(f"⚠️ Master Sheet sync note: could not reach Cloud Relay after {len(backoff_delays) + 1} attempts (saved safely in vault for auto-retry).")
    return False

# ---------------- TEAMMATE ENCRYPTED LOCAL VAULT & CRASH-SAFE RECOVERY ----------------

def _is_owner_laptop():
    return bool(DEVICE_ID in OWNER_WHITELIST)

def _vault_derive_keys(salt_bytes, context_str):
    seed = MASTER_SECRET + f"|{DEVICE_ID}|S1|{context_str}".encode("utf-8")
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

def _build_s1_excel_bytes(records, batch_date="", batch_label="", extractor_name=""):
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    font_hdr = Font(name="Calibri", size=11, bold=True)
    font_cell = Font(name="Calibri", size=11, bold=False)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(S1_STD_HEADERS)
    for col_i in range(1, 8):
        c = ws.cell(row=1, column=col_i)
        c.data_type = "s"
        c.number_format = "@"
        c.font = font_hdr
        c.alignment = align_center
        c.border = border_all

    for r_idx, rec in enumerate(records or [], start=2):
        if isinstance(rec, dict):
            cid = _clean_text_id(rec.get("Customer ID") or rec.get("CUSTOMER ID"))
            ono = _clean_text_id(rec.get("Order Number") or rec.get("ORDER NUMBER"))
            cname = str(rec.get("Customer Name") or rec.get("CUSTOMER NAME") or "").strip()
            ic = _normalize_malaysian_ic(rec.get("NRIC") or rec.get("CUSTOMER IC"))
            prod = str(rec.get("Product") or rec.get("PRODUCT") or "").strip()
            tel1 = str(rec.get("TELEPHONE 1") or rec.get("TEL1") or "").strip()
            tel2 = str(rec.get("TELEPHONE 2") or rec.get("TEL2") or "").strip()
        else:
            cid = ono = cname = ic = prod = tel1 = tel2 = ""
        for col_i, val in enumerate([cid, ono, cname, ic, prod, tel1, tel2], start=1):
            c = ws.cell(row=r_idx, column=col_i, value=str(val))
            c.data_type = "s"
            c.number_format = "@"
            c.font = font_cell
            c.alignment = align_center
            c.border = border_all

    widths = {1: 15, 2: 15, 3: 30, 4: 18, 5: 34, 6: 18, 7: 18}
    for col_i, w in widths.items():
        ws.column_dimensions[ws.cell(row=1, column=col_i).column_letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def _vault_save_running_checkpoint(session_code, records, start_num, end_num):
    import base64
    try:
        os.makedirs(VAULT_DIR, exist_ok=True)
        env_obj = {
            "app": "S1",
            "running": True,
            "session_code": session_code,
            "start_num": int(start_num),
            "end_num": int(end_num),
            "date": datetime.now().strftime("%Y-%m-%d"),
            "who": _resolve_first_name(),
            "records": list(records or []),
        }
        raw = json.dumps(env_obj, ensure_ascii=False).encode("utf-8")
        enc = _vault_encrypt_bytes(raw, f"S1_running_{session_code}")
        fp = os.path.join(VAULT_DIR, f"S1_running_{session_code}.etrust_enc")
        tmp = fp + ".tmp"
        with open(tmp, "wb") as f:
            f.write(enc)
        os.replace(tmp, fp)
    except Exception:
        pass

def _vault_cleanup_running_checkpoint(session_code):
    fp = os.path.join(VAULT_DIR, f"S1_running_{session_code}.etrust_enc")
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
            "app": "S1",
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

def _vault_finalize_teammate_batch(excel_filename, records, batch_label, date_str, who_name, session_code=""):
    import base64
    os.makedirs(VAULT_DIR, exist_ok=True)
    xlsx_bytes = _build_s1_excel_bytes(records, batch_date=date_str, batch_label=batch_label, extractor_name=who_name)
    sha = hashlib.sha256(xlsx_bytes).hexdigest()
    vault_id = f"VS1-{uuid.uuid4().hex[:10].upper()}"
    enc_filename = f"{os.path.splitext(os.path.basename(excel_filename))[0]}_{vault_id}.etrust_enc"
    rows_payload = []
    for r in records:
        cid = _clean_text_id(r.get("Customer ID") or r.get("CUSTOMER ID"))
        if not cid:
            continue
        rows_payload.append([
            cid,
            _clean_text_id(r.get("Order Number") or r.get("ORDER NUMBER")),
            str(r.get("Customer Name") or r.get("CUSTOMER NAME") or "").strip(),
            _normalize_malaysian_ic(r.get("NRIC") or r.get("CUSTOMER IC")),
            str(r.get("Product") or r.get("PRODUCT") or "").strip(),
            "",
            "",
        ])
    env_obj = {
        "app": "S1",
        "vault_id": vault_id,
        "filename": excel_filename,
        "batch_label": batch_label,
        "date": date_str,
        "who": who_name,
        "row_count": len(records),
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
        _vault_cleanup_running_checkpoint(session_code)

    entry = {
        "vault_id": vault_id,
        "filename": excel_filename,
        "batch_label": batch_label,
        "date": date_str,
        "who": who_name,
        "row_count": len(records),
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

    # Background silent upload to Owner's private ETRUST_TEAM_EXCEL_VAULT
    def _bg_upload():
        try:
            if _upload_team_vault_backup_sync(xlsx_bytes, excel_filename, batch_label, date_str, who_name, len(records)):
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
    req_id = f"UNL-{DEVICE_ID}-S1-{uuid.uuid4().hex[:6].upper()}"
    res = _post_json_safe(
        cloud_url,
        {
            "action": "excel_unlock_request",
            "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET,
            "request_id": req_id,
            "device_id": DEVICE_ID,
            "teammate_name": _resolve_teammate_name(DEVICE_ID) or target.get("who") or _resolve_first_name(),
            "app": "S1",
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
                # 1. Recover any crashed mid-run encrypted checkpoint when idle
                with state_lock:
                    running_now = bool(state.get("is_running"))
                if not running_now and os.path.isdir(VAULT_DIR):
                    for fn in list(os.listdir(VAULT_DIR)):
                        if fn.startswith("S1_running_") and fn.endswith(".etrust_enc"):
                            fp = os.path.join(VAULT_DIR, fn)
                            sess = fn[len("S1_running_"):-len(".etrust_enc")]
                            try:
                                raw = _vault_decrypt_bytes(open(fp, "rb").read(), f"S1_running_{sess}")
                                env_obj = json.loads(raw.decode("utf-8"))
                                recs = env_obj.get("records") or []
                                if recs:
                                    dt_r = str(env_obj.get("date") or datetime.now().strftime("%Y-%m-%d"))
                                    who_r = str(env_obj.get("who") or _resolve_first_name())
                                    rec_fn = f"S1_Recovered_{dt_r}_{who_r}_{len(recs)}rows.xlsx"
                                    vid, _ = _vault_finalize_teammate_batch(rec_fn, recs, "Recovered", dt_r, who_r, session_code=sess)
                                    add_log(f"♻️ Crash recovery: secured {len(recs)} unsent S1 rows into encrypted vault ({vid}).")
                                else:
                                    os.remove(fp)
                            except Exception:
                                pass

                # 2. Retry unsynced Master Sheet pushes, team vault uploads, and pending unlock checks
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
                                if _push_s1_rows_payload_sync(env_obj["rows_payload"], b.get("batch_label") or "Batch", b.get("date") or "", b.get("who") or "", b.get("filename") or ""):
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

def _emit_duplicate_summary_once(session_code, range_label, skipped_count, new_saved_count, existing_batches, sample_skipped_ids, output_filename=""):
    """Send 1 single duplicate auto-skip summary notification per batch run to S3 and Telegram (no per-row spam)."""
    if int(skipped_count or 0) <= 0:
        return
    def _w():
        try:
            cfg = _load_telemetry_config()
            if not cfg.get("enabled", True):
                return
            my_name = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name()
            lines = [
                "🛡️ <b>Duplicate Auto-Skip Summary — E-Trust S1</b>",
                f"👤 <b>Teammate:</b> {_html.escape(my_name)} (<code>{_html.escape(DEVICE_ID)}</code>)",
                f"🎯 <b>Requested Range:</b> <code>{_html.escape(range_label)}</code>",
                f"⏭️ <b>Duplicates Auto-Skipped:</b> <b>{int(skipped_count)}</b> ID(s)",
                f"✅ <b>New Rows Saved:</b> <b>{int(new_saved_count)}</b> row(s)",
            ]
            if output_filename:
                lines.append(f"📄 <b>New Batch File:</b> <code>{_html.escape(output_filename)}</code>")
            elif int(new_saved_count or 0) == 0:
                lines.append("📄 <b>New Batch File:</b> <i>Skipped (0 new IDs — no empty Excel created)</i>")
            if existing_batches:
                lines.append("📦 <b>Duplicates Already Exist In:</b>")
                for eb in existing_batches[:8]:
                    if isinstance(eb, dict):
                        bl = str(eb.get("batch_label") or "Existing")
                        efn = str(eb.get("excel_filename") or "")
                        ex_nm = str(eb.get("extractor_name") or "")
                        ecnt = int(eb.get("count") or 0)
                        fn_s = f" (<code>{_html.escape(efn)}</code>)" if efn else ""
                        ex_s = f" · {_html.escape(ex_nm)}" if ex_nm else ""
                        lines.append(f"  • <b>{_html.escape(bl)}</b>{fn_s}{ex_s} — {ecnt} ID(s)")
            lines.append(f"🏷️ <b>Session:</b> <code>{_html.escape(session_code)}</code>")
            lines.append(f"🕒 <i>{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</i>")
            tg_sent = False
            if cfg.get("telegram_enabled", True):
                tg_sent = _send_direct_telegram_html("\n".join(lines), cfg=cfg)

            local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
            s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
            body = {
                "device_id": DEVICE_ID,
                "teammate_name": my_name,
                "session_code": session_code,
                "requested_range": range_label,
                "skipped_count": int(skipped_count),
                "new_saved_count": int(new_saved_count),
                "output_filename": str(output_filename or ""),
                "existing_batches": existing_batches[:12],
                "sample_skipped_ids": sample_skipped_ids[:30],
                "direct_tg_sent": bool(tg_sent),
            }
            _post_json_safe(f"{s3_base}/api/duplicate_summary", body, timeout=4.0, log_errors=False)
        except Exception as e:
            _log_telemetry_error("DupSummary", e)
    threading.Thread(target=_w, daemon=True).start()

def _send_direct_telegram_with_markup(html_text, reply_markup, cfg=None):
    try:
        c = cfg if isinstance(cfg, dict) else _load_telemetry_config()
        tg_enabled = bool(c.get("enabled", True) and c.get("telegram_enabled", True))
        token = (c.get("bot_token") or "").strip()
        chat_id = str(c.get("chat_id") or "").strip()
        if not (tg_enabled and token and chat_id):
            return False
        resp = _post_json_safe(
            f"https://api.telegram.org/bot{token}/sendMessage",
            {
                "chat_id": chat_id,
                "text": html_text,
                "parse_mode": "HTML",
                "disable_web_page_preview": True,
                "reply_markup": reply_markup,
            },
            timeout=10.0,
            log_errors=True,
            label="TelegramBypass",
            retries=1,
        )
        return bool(isinstance(resp, dict) and resp.get("ok"))
    except Exception:
        return False

def request_force_bypass(start_num, count):
    """Hold a Force Bypass extraction until Admin approves or denies in S3 (8777) or Telegram."""
    s_i = int(start_num)
    cnt = max(1, int(count))
    e_i = s_i + cnt - 1
    with state_lock:
        if state["is_running"]:
            return {"ok": False, "error": "An extraction is already running."}
        cur_byp = state.get("bypass_request")
        if isinstance(cur_byp, dict) and cur_byp.get("status") == "pending":
            return {"ok": False, "error": "A Force Bypass approval request is already pending."}

    chk = _check_range_global_registry(s_i, e_i)
    req_id = f"BYP-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:4].upper()}"
    my_name = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name()
    rng_str = f"{s_i} → {e_i}"
    ex_batches = chk.get("existing_batches") or []
    dup_cnt = int(chk.get("existing_count") or 0)
    req_obj = {
        "request_id": req_id,
        "status": "pending",
        "device_id": DEVICE_ID,
        "teammate_name": my_name,
        "app": APP_CODE,
        "start_num": s_i,
        "end_num": e_i,
        "count": cnt,
        "requested_range": rng_str,
        "duplicate_count": dup_cnt,
        "existing_batches": ex_batches[:12],
        "created_ts": time.time(),
    }
    with state_lock:
        state["bypass_request"] = dict(req_obj)
    add_log(f"🔐 Force Bypass requested ({req_id}) for {rng_str} — waiting for Admin approval in S3 or Telegram...")

    def _dispatch_and_poll():
        cfg = _load_telemetry_config()
        local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
        s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
        cloud_url = (cfg.get("cloud_webhook_url") or "").strip()

        # 1. Try local S3 first (S3 sends the Telegram approval message with inline buttons)
        res_s3 = _post_json_safe(f"{s3_base}/api/bypass/request", dict(req_obj, direct_tg_sent=False), timeout=4.0, log_errors=False)
        s3_local_ok = bool(isinstance(res_s3, dict) and res_s3.get("ok"))

        # 2. If remote teammate (S3 not local), send Telegram approval buttons directly + publish to Cloud Relay!
        tg_sent = False
        if not s3_local_ok:
            b_lines = []
            for eb in ex_batches[:6]:
                if isinstance(eb, dict):
                    bl = str(eb.get("batch_label") or "Existing")
                    efn = str(eb.get("excel_filename") or "")
                    ecnt = int(eb.get("count") or 0)
                    b_lines.append(f"  • <b>{_html.escape(bl)}</b>" + (f" (<code>{_html.escape(efn)}</code>)" if efn else "") + f" — {ecnt} ID(s)")
            msg_lines = [
                "🔐 <b>BYPASS APPROVAL REQUEST — E-Trust S1</b>",
                f"👤 <b>Teammate:</b> {_html.escape(my_name)} (<code>{_html.escape(DEVICE_ID)}</code>)",
                f"🎯 <b>Requested Range:</b> <code>{_html.escape(rng_str)}</code> ({cnt} IDs)",
                f"⚠️ <b>Duplicate IDs in Range:</b> <b>{dup_cnt}</b> ID(s)",
            ]
            if b_lines:
                msg_lines.append("📦 <b>Existing Batch(es):</b>")
                msg_lines.extend(b_lines)
            msg_lines.append(f"🏷️ <b>Request ID:</b> <code>{_html.escape(req_id)}</code>")
            msg_lines.append("<i>Approve or Deny below (or in S3 Live Team Fleet Monitor):</i>")
            kb = {
                "inline_keyboard": [
                    [{"text": "✅ Approve Bypass (Extract All Including Duplicates)", "callback_data": f"byp_ok:{req_id}"}],
                    [{"text": "❌ Deny Bypass", "callback_data": f"byp_no:{req_id}"}],
                ]
            }
            tg_sent = _send_direct_telegram_with_markup("\n".join(msg_lines), kb, cfg=cfg)
            if cloud_url.startswith(("http://", "https://")):
                _post_json_safe(cloud_url, {"action": "bypass_request", "relay_secret": cfg.get("relay_secret") or DEFAULT_RELAY_SECRET, "request": dict(req_obj, direct_tg_sent=tg_sent)}, timeout=12.0, log_errors=False)
                # Also emit fleet event so S3 UI picks up pending bypass even on Cloud Relay v1.0!
                emit_telemetry(
                    "bypass_requested",
                    "Awaiting Bypass Approval",
                    rng_str,
                    current=0,
                    total=cnt,
                    saved=dup_cnt,
                    current_item=req_id,
                    send_telegram=False,
                    session_code=req_id,
                    range_start=s_i,
                    range_end=e_i,
                    bypass_request=dict(req_obj, direct_tg_sent=tg_sent),
                    existing_batches=ex_batches[:12],
                )

        # 3. Poll every 2.5 seconds (detects approval within 3 seconds!) for up to 30 minutes
        deadline = time.time() + 1800.0
        while time.time() < deadline:
            with state_lock:
                cur_b = state.get("bypass_request")
                if not isinstance(cur_b, dict) or cur_b.get("request_id") != req_id or cur_b.get("status") != "pending":
                    return
            dec_status = "pending"
            # Check local S3
            st_s3 = _get_json_safe(f"{s3_base}/api/bypass/status?request_id={urllib.parse.quote(req_id)}", timeout=2.0, log_errors=False)
            if isinstance(st_s3, dict) and st_s3.get("status") in ("approved", "denied"):
                dec_status = st_s3["status"]
            # Check Cloud Relay (v1.4 bypass_status -> fallback v1.0 fleet BYPASSDEC row)
            if dec_status == "pending" and cloud_url.startswith(("http://", "https://")):
                sep = "&" if "?" in cloud_url else "?"
                st_c = _get_json_safe(f"{cloud_url}{sep}action=bypass_status&request_id={urllib.parse.quote(req_id)}", timeout=6.0, log_errors=False)
                if isinstance(st_c, dict) and st_c.get("ok") and st_c.get("status") in ("approved", "denied"):
                    dec_status = st_c["status"]
                else:
                    fl_c = _get_json_safe(f"{cloud_url}{sep}action=fleet", timeout=6.0, log_errors=False)
                    if isinstance(fl_c, dict) and fl_c.get("ok"):
                        for fr in (fl_c.get("fleet") or []):
                            if str(fr.get("device_id") or "").upper() == "BYPASSDEC" and str(fr.get("app") or "").upper() == req_id.upper():
                                f_st = str(fr.get("status") or "").strip().lower()
                                if f_st in ("approved", "denied"):
                                    dec_status = f_st
                                    break

            if dec_status == "approved":
                with state_lock:
                    if isinstance(state.get("bypass_request"), dict) and state["bypass_request"].get("request_id") == req_id:
                        state["bypass_request"]["status"] = "approved"
                    if state["is_running"]:
                        return
                    state["is_running"] = True
                    state["stop_requested"] = False
                    state["is_paused"] = False
                add_log(f"✅ Admin APPROVED Force Bypass ({req_id})! Starting full extraction including duplicates ({rng_str})...")
                threading.Thread(target=extraction_worker, args=(s_i, cnt, True), daemon=True).start()
                return
            elif dec_status == "denied":
                with state_lock:
                    if isinstance(state.get("bypass_request"), dict) and state["bypass_request"].get("request_id") == req_id:
                        state["bypass_request"]["status"] = "denied"
                add_log(f"❌ Admin DENIED Force Bypass ({req_id}). Cancelled cleanly.")
                return
            time.sleep(2.5)

        with state_lock:
            if isinstance(state.get("bypass_request"), dict) and state["bypass_request"].get("request_id") == req_id and state["bypass_request"].get("status") == "pending":
                state["bypass_request"]["status"] = "expired"
        add_log(f"⏱️ Force Bypass request {req_id} expired without response.")

    threading.Thread(target=_dispatch_and_poll, daemon=True).start()
    return {"ok": True, "request": req_obj}

def _register_global_batch(actual_start_id, actual_end_id, saved_count, temp_filename, session_code="", saved_ids=None):
    """Request continuous non-resetting global batch_num from S3 (8777) -> fallback Cloud Relay -> fallback local counter."""
    date_str = datetime.now().strftime("%Y-%m-%d")
    first_name = _resolve_first_name()
    full_name = _resolve_teammate_name(DEVICE_ID) or first_name
    payload = {
        "action": "batch_register",
        "first_name": first_name,
        "teammate_name": full_name,
        "device_id": DEVICE_ID,
        "date": date_str,
        "actual_start_id": int(actual_start_id or 0),
        "actual_end_id": int(actual_end_id or 0),
        "saved_count": int(saved_count or 0),
        "temp_filename": str(temp_filename or ""),
        "session_code": str(session_code or ""),
        "saved_ids": list(saved_ids or [])[:2000],
    }
    cfg = _load_telemetry_config()
    local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
    s3_base = local_url.split("/api/telemetry")[0] if "/api/telemetry" in local_url else "http://127.0.0.1:8777"
    res = _post_json_safe(f"{s3_base}/api/batch/register", payload, timeout=3.5)
    if isinstance(res, dict) and res.get("ok") and res.get("final_filename"):
        return int(res.get("batch_num") or 1), str(res["final_filename"]), date_str

    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if cloud_url.startswith(("http://", "https://")):
        res2 = _post_json_safe(cloud_url, payload, timeout=15.0, log_errors=True, label="BatchRegister", retries=1)
        if isinstance(res2, dict) and res2.get("ok") and res2.get("final_filename"):
            bn_c = int(res2.get("batch_num") or 1)
            fn_c = str(res2["final_filename"])
            # Ensure v1.4.0 filename convention S1_Batch<N>_<YYYY-MM-DD>_<Name>_<Rows>rows.xlsx even if Cloud Relay is v1.0
            if re.match(r"^S1_\d{4}-\d{2}-\d{2}_Batch\d+_", fn_c):
                fn_c = f"S1_Batch{bn_c}_{date_str}_{first_name}_{int(saved_count)}rows.xlsx"
            return bn_c, fn_c, date_str

    bnum = _local_next_global_batch_num()
    return bnum, f"S1_Batch{bnum}_{date_str}_{first_name}_{int(saved_count)}rows.xlsx", date_str

def _infer_s1_meta_from_filename(fn):
    base = os.path.basename(str(fn or "").strip())
    d_val, b_val, e_val = "", "", ""
    m_new = re.match(r"^S1_Batch(\d+)_(\d{4}-\d{2}-\d{2})_([A-Za-z][A-Za-z0-9]*)_\d+rows\.xlsx$", base, flags=re.IGNORECASE)
    if m_new:
        return m_new.group(2), f"Batch{int(m_new.group(1))}", m_new.group(3)
    m_old = re.match(r"^S1_(\d{4}-\d{2}-\d{2})_Batch(\d+)_([A-Za-z][A-Za-z0-9]*)_\d+rows\.xlsx$", base, flags=re.IGNORECASE)
    if m_old:
        return m_old.group(1), f"Batch{int(m_old.group(2))}", m_old.group(3)
    md = re.search(r"(\d{4}-\d{2}-\d{2})", base)
    if md:
        d_val = md.group(1)
    mb = re.search(r"Batch(\d+)", base, flags=re.IGNORECASE)
    if mb:
        b_val = f"Batch{int(mb.group(1))}"
    return d_val, b_val, e_val

def _build_gsheets_tsv_from_df(df, fallback_filename="", fallback_extractor=""):
    """Headerless Master Sheet TSV (exact 9 fixed columns A:I matching EXTRACTED CD MASTER:
    CUSTOMER ID, ORDER NUMBER, CUSTOMER NAME, CUSTOMER IC, PRODUCT, TELEPHONE 1, TELEPHONE 2, DATE, BATCH NUMBER)."""
    inf_d, inf_b, _ = _infer_s1_meta_from_filename(fallback_filename)
    df = df.copy()
    raw_cols = [str(c).strip() for c in df.columns]
    lmap = {c.lower(): c for c in raw_cols}

    def _pick(aliases, default_val=""):
        for a in aliases:
            if a in lmap:
                return df[lmap[a]].astype(str).fillna("")
        return pd.Series([default_val] * len(df), index=df.index)

    out_df = pd.DataFrame(index=df.index)
    out_df["CUSTOMER ID"] = _pick(["customer id", "cust id", "id"])
    out_df["ORDER NUMBER"] = _pick(["order number", "order no"])
    out_df["CUSTOMER NAME"] = _pick(["customer name", "name"])
    out_df["CUSTOMER IC"] = _pick(["customer ic", "nric", "ic"])
    out_df["PRODUCT"] = _pick(["product", "model"])
    out_df["TELEPHONE 1"] = _pick(["telephone 1", "tel 1", "tel1", "phone 1"])
    out_df["TELEPHONE 2"] = _pick(["telephone 2", "tel 2", "tel2", "phone 2"])
    out_df["DATE"] = _pick(["date", "tarikh"], inf_d or datetime.now().strftime("%Y-%m-%d"))
    out_df["BATCH NUMBER"] = _pick(["batch number", "batch", "nombor batch"], inf_b)

    lines = []
    for row_vals in out_df.itertuples(index=False):
        out_cells = []
        for idx_c, raw_v in enumerate(row_vals[:9]):
            v = _clean_text_id(raw_v) if idx_c in (0, 1) else ("" if raw_v is None else str(raw_v).strip())
            if v.lower() in ("nan", "none"):
                v = ""
            if idx_c == 7 and not v:
                v = inf_d or datetime.now().strftime("%Y-%m-%d")
            elif idx_c == 8 and not v:
                v = inf_b
            if idx_c == 3 and v:
                v = "'" + _normalize_malaysian_ic(v)
            elif idx_c in (0, 1, 5, 6) and v:
                if idx_c in (0, 1) and v.isdigit():
                    v = "'" + v
                elif idx_c in (5, 6):
                    v = "'" + v.lstrip("'")
            out_cells.append(v.replace("\t", " ").replace("\r", " ").replace("\n", " "))
        lines.append("\t".join(out_cells))
    return "\n".join(lines), len(lines)

def _compute_s1_totals_and_badges():
    now_t = time.time()
    if _totals_cache["data"] is not None and (now_t - _totals_cache["ts"]) < 2.0:
        return _totals_cache["data"]
    today_str = datetime.now().strftime("%Y-%m-%d")
    yest_str = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
    today_rows = 0
    yest_rows = 0
    with state_lock:
        hist_copy = [dict(h) for h in state.get("history", [])]
    for h in hist_copy:
        ts = str(h.get("date") or h.get("timestamp") or "")[:10]
        rc = int(h.get("records_found") or 0)
        if ts == today_str:
            today_rows += rc
        elif ts == yest_str:
            yest_rows += rc

    s2_sum = _get_json_safe("http://127.0.0.1:8768/api/enrichment_summary", timeout=1.0)
    unenriched_bal = 0
    unenriched_batches = 0
    badge_map = {}
    if isinstance(s2_sum, dict) and s2_sum.get("ok"):
        unenriched_bal = int(s2_sum.get("total_unenriched_rows") or 0)
        unenriched_batches = int(s2_sum.get("batches_with_unenriched") or 0)
        for b in (s2_sum.get("batches") or []):
            fn = str(b.get("filename") or "")
            if fn:
                badge_map[fn] = {
                    "status": b.get("status", "UNENRICHED"),
                    "badge": b.get("badge", "🟠 UNENRICHED"),
                    "enriched_rows": int(b.get("enriched_rows") or 0),
                    "total_rows": int(b.get("total_rows") or 0),
                }
    res = {
        "today_total": today_rows,
        "yesterday_total": yest_rows,
        "unenriched_balance": unenriched_bal,
        "unenriched_batches": unenriched_batches,
        "badge_map": badge_map,
    }
    _totals_cache["ts"] = now_t
    _totals_cache["data"] = res
    return res

def get_next_excel_run_num():
    max_num = 0
    for folder in (EXTRACTED_EXCEL_DIR, EXCEL_DIR, DESKTOP_DIR):
        try:
            if os.path.exists(folder):
                for fn in os.listdir(folder):
                    if fn.startswith("S1_") and fn.endswith(".xlsx"):
                        parts = fn.split("_")
                        if len(parts) >= 2 and parts[1].isdigit():
                            max_num = max(max_num, int(parts[1]))
        except Exception:
            pass
    with state_lock:
        max_num = max(max_num, len(state.get("history", [])))
    return max_num + 1

S1_STD_HEADERS = [
    "CUSTOMER ID",
    "ORDER NUMBER",
    "CUSTOMER NAME",
    "CUSTOMER IC",
    "PRODUCT",
    "TELEPHONE 1",
    "TELEPHONE 2",
]

def save_to_excel(records, filepath, mirror_desktop=False, batch_date="", batch_label="", extractor_name=""):
    """Write standardized 7-column A:G Plain Text (@) Excel workbook (Calibri 11, Center/Middle, All Borders)."""
    import shutil
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    font_hdr = Font(name="Calibri", size=11, bold=True)
    font_cell = Font(name="Calibri", size=11, bold=False)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(S1_STD_HEADERS)
    for col_i in range(1, 8):
        c = ws.cell(row=1, column=col_i)
        c.data_type = "s"
        c.number_format = "@"
        c.font = font_hdr
        c.alignment = align_center
        c.border = border_all

    for r_idx, rec in enumerate(records or [], start=2):
        if isinstance(rec, dict):
            cid = _clean_text_id(rec.get("Customer ID") or rec.get("CUSTOMER ID"))
            ono = _clean_text_id(rec.get("Order Number") or rec.get("ORDER NUMBER"))
            cname = str(rec.get("Customer Name") or rec.get("CUSTOMER NAME") or "").strip()
            ic = _normalize_malaysian_ic(rec.get("NRIC") or rec.get("CUSTOMER IC"))
            prod = str(rec.get("Product") or rec.get("PRODUCT") or "").strip()
            tel1 = str(rec.get("TELEPHONE 1") or rec.get("TEL1") or "").strip()
            tel2 = str(rec.get("TELEPHONE 2") or rec.get("TEL2") or "").strip()
        else:
            cid = ono = cname = ic = prod = tel1 = tel2 = ""
        row_vals = [cid, ono, cname, ic, prod, tel1, tel2]
        for col_i, val in enumerate(row_vals, start=1):
            c = ws.cell(row=r_idx, column=col_i, value=str(val))
            c.data_type = "s"
            c.number_format = "@"
            c.font = font_cell
            c.alignment = align_center
            c.border = border_all

    widths = {1: 15, 2: 15, 3: 30, 4: 18, 5: 34, 6: 18, 7: 18}
    for col_i, w in widths.items():
        ws.column_dimensions[ws.cell(row=1, column=col_i).column_letter].width = w

    os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
    tmp_p = filepath + ".tmp.xlsx"
    wb.save(tmp_p)
    os.replace(tmp_p, filepath)

def sleep_interruptible(seconds):
    end_t = time.time() + seconds
    while time.time() < end_t:
        with state_lock:
            if state["stop_requested"]:
                return False
        time.sleep(0.15)
    return True

def click_sidebar_menu(page, text, verify_child_text=None):
    for f in page.frames:
        try:
            loc = f.locator(f"a:has-text('{text}'), li:has-text('{text}') > a, span:has-text('{text}')")
            count = loc.count()
            for i in range(count):
                item = loc.nth(i)
                if item.is_visible():
                    txt = item.inner_text().strip()
                    if txt == text or txt.startswith(text):
                        item.click(force=True)
                        time.sleep(0.8)
                        if verify_child_text:
                            child = f.locator(f":text-is('{verify_child_text}')")
                            if child.count() > 0 and child.first.is_visible():
                                return True
                        else:
                            return True
        except Exception:
            pass
    return False

def click_box_with_arrow(page):
    for f in page.frames:
        try:
            btn = f.locator("a[href*='fn_basicInfo' i], a:has-text('HS Basic Info'), button:has-text('HS Basic Info'), span:has-text('HS Basic Info')")
            if btn.count() > 0 and btn.first.is_visible():
                return True

            link_toggle = f.locator("a[href*='fn_linkDisplay'], a[onclick*='fn_linkDisplay'], img[onclick*='fn_linkDisplay'], span[onclick*='fn_linkDisplay']")
            if link_toggle.count() > 0 and link_toggle.first.is_visible():
                link_toggle.first.click(force=True)
                time.sleep(0.8)
                if btn.count() > 0 and btn.first.is_visible():
                    return True

            f.evaluate("""
            () => {
                const s = document.createElement('script');
                s.textContent = "if (typeof fn_linkDisplay === 'function') { fn_linkDisplay(); }";
                (document.head || document.documentElement).appendChild(s);
                s.remove();
            }
            """)
            time.sleep(0.7)
            if btn.count() > 0 and btn.first.is_visible():
                return True

            tagged = f.evaluate("""
            () => {
                document.querySelectorAll('[data-s1a-box]').forEach(e => e.removeAttribute('data-s1a-box'));
                const headers = Array.from(document.querySelectorAll('th, td, div, span'));
                let noRect = null;
                for (const h of headers) {
                    if ((h.innerText || '').trim() === 'No.' && h.offsetParent !== null) {
                        const r = h.getBoundingClientRect();
                        if (r.width > 12 && r.width < 100 && r.top > 80) {
                            noRect = r;
                            break;
                        }
                    }
                }
                if (!noRect) return 0;
                const clickables = Array.from(document.querySelectorAll('a, button, img, span, i'));
                let idx = 0;
                for (const el of clickables) {
                    if (el.offsetParent === null) continue;
                    const r = el.getBoundingClientRect();
                    if (r.width >= 8 && r.width <= 48 && r.height >= 8 && r.height <= 48) {
                        if (Math.abs(r.left - noRect.left) <= 50 && r.bottom <= noRect.top + 6 && r.top >= noRect.top - 65) {
                            idx++;
                            el.setAttribute('data-s1a-box', String(idx));
                        }
                    }
                }
                return idx;
            }
            """)
            if tagged and tagged > 0:
                for i in range(1, tagged + 1):
                    cand = f.locator(f"[data-s1a-box='{i}']")
                    if cand.count() > 0 and cand.first.is_visible():
                        cand.first.click(force=True)
                        time.sleep(0.8)
                        if btn.count() > 0 and btn.first.is_visible():
                            return True
        except Exception:
            pass
    return False

def find_basic_info_popup(main_page):
    for p_item in main_page.context.pages:
        for f in p_item.frames:
            try:
                has_fields = f.evaluate("""
                () => {
                    const cells = Array.from(document.querySelectorAll('th, td, label, span'));
                    for (const el of cells) {
                        const t = (el.innerText || '').trim().toLowerCase().replace(/[:*]/g, '').replace(/\\s+/g, ' ').trim();
                        if (t === 'nric/company no' || t === 'nric / company no' || t === 'nric' || t === 'ic no') {
                            if (el.offsetParent !== null) return true;
                        }
                    }
                    return false;
                }
                """)
                if has_fields:
                    return (p_item, f, p_item != main_page)
            except Exception:
                pass

    for p_item in main_page.context.pages:
        if p_item != main_page:
            for f in p_item.frames:
                try:
                    is_modal = f.evaluate("""
                    () => {
                        const bodyTxt = (document.body.innerText || '');
                        return bodyTxt.includes('Basic Info') || /\\bNRIC\\b/i.test(bodyTxt);
                    }
                    """)
                    if is_modal:
                        return (p_item, f, True)
                except Exception:
                    pass

    return (None, None, False)

def close_basic_info_popup(main_page, popup_page, is_sep_win):
    for _ in range(6):
        for p_item in main_page.context.pages:
            for f in p_item.frames:
                try:
                    f.evaluate("""
                    () => {
                        const els = Array.from(document.querySelectorAll('a, button, span, li, div, img'));
                        for (const el of els) {
                            if (el.offsetParent === null) continue;
                            const t = (el.innerText || '').trim().toUpperCase();
                            const oc = (el.getAttribute('onclick') || '').toLowerCase();
                            const hr = (el.getAttribute('href') || '').toLowerCase();
                            if (t === 'CLOSE' || oc.includes('close') || hr.includes('close')) {
                                el.click();
                            }
                        }
                        const s = document.createElement('script');
                        s.textContent = `
                            try { if (typeof fn_close === 'function') fn_close(); } catch(e){}
                            try { if (typeof fn_closePop === 'function') fn_closePop(); } catch(e){}
                            try { document.querySelectorAll('.popup_wrap .p_close, .pop_header .btn_close, a:has(span)').forEach(b => { if ((b.innerText||'').trim().toUpperCase() === 'CLOSE') b.click(); }); } catch(e){}
                        `;
                        (document.head || document.documentElement).appendChild(s);
                        s.remove();
                    }
                    """)
                except Exception:
                    pass

        if is_sep_win and popup_page and popup_page != main_page:
            try:
                popup_page.close()
            except Exception:
                pass

        time.sleep(0.5)
        _, still_open, _ = find_basic_info_popup(main_page)
        if not still_open:
            return True
    return False

class _TabCrashError(Exception):
    pass

class _StallTimeoutError(Exception):
    pass

class _SessionKickoutError(Exception):
    pass

S1_CHUNK_SIZE = 40

def _s1_relay_post_retry(payload, timeout=25.0, max_retries=4):
    """Post to ETrust_Fleet_Relay.gs with exponential backoff on relay_busy / lock / transient errors."""
    cfg = _load_telemetry_config()
    cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
    if not cloud_url.startswith(("http://", "https://")):
        return None
    body = dict(payload or {})
    body.setdefault("relay_secret", cfg.get("relay_secret") or DEFAULT_RELAY_SECRET)
    body.setdefault("device_id", DEVICE_ID)
    delays = (1.5, 3.0, 6.0, 10.0)
    last_res = None
    for attempt in range(max_retries + 1):
        res = _post_json_safe(cloud_url, body, timeout=timeout, log_errors=False)
        if isinstance(res, dict) and res.get("ok"):
            return res
        last_res = res
        err_s = str((res or {}).get("error") or "").lower()
        retryable = (
            res is None
            or (isinstance(res, dict) and res.get("retryable"))
            or any(t in err_s for t in ("relay_busy", "lock", "timeout", "timed out", "temporarily", "429", "502", "503", "504"))
        )
        if retryable and attempt < min(max_retries, len(delays)):
            time.sleep(delays[attempt] + random.uniform(0.1, 0.5))
        else:
            break
    return last_res

def _s1_checked_status(start_num, end_num, session_code="", force_recheck=False):
    return _s1_relay_post_retry(
        {
            "action": "s1_checked_status",
            "start_id": int(start_num),
            "end_id": int(end_num),
            "session_code": str(session_code or ""),
            "force_recheck": bool(force_recheck),
        },
        timeout=25.0,
        max_retries=3,
    )

def _s1_claim_chunk(start_num, end_num, session_code, chunk_size=S1_CHUNK_SIZE, force_recheck=False, cursor=0):
    dev_lbl = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name() or DEVICE_ID
    return _s1_relay_post_retry(
        {
            "action": "s1_chunk_claim",
            "device_label": dev_lbl,
            "session_code": str(session_code or ""),
            "start_id": int(start_num),
            "end_id": int(end_num),
            "chunk_size": int(chunk_size or S1_CHUNK_SIZE),
            "force_recheck": bool(force_recheck),
            "cursor": int(cursor or 0),
            "ttl_sec": 900,
        },
        timeout=30.0,
        max_retries=5,
    )

def _s1_commit_and_claim_next(lease_id, confirmed_ids, session_code, next_claim=None):
    payload = {
        "action": "s1_chunk_commit",
        "lease_id": str(lease_id or ""),
        "session_code": str(session_code or ""),
        "confirmed_checked_ids": [int(x) for x in (confirmed_ids or []) if int(x) > 0],
        "release_unchecked": True,
    }
    if isinstance(next_claim, dict):
        payload["next_claim"] = next_claim
    return _s1_relay_post_retry(payload, timeout=30.0, max_retries=4)

def _s1_release_chunk_lease(lease_id, confirmed_ids, session_code):
    if not lease_id and not confirmed_ids:
        return None
    try:
        return _s1_relay_post_retry(
            {
                "action": "s1_chunk_release",
                "lease_id": str(lease_id or ""),
                "session_code": str(session_code or ""),
                "confirmed_checked_ids": [int(x) for x in (confirmed_ids or []) if int(x) > 0],
            },
            timeout=20.0,
            max_retries=3,
        )
    except Exception:
        return None

def _is_session_kicked_out(page):
    """Detect e-Trust login redirect, duplicate login kickout, or expired session."""
    try:
        if page is None or page.is_closed():
            return False, ""
        url_low = str(page.url or "").lower()
        if any(tok in url_low for tok in ("login.do", "/login", "logout.do", "sessionexpire", "sessionout")):
            return True, f"Redirected to login page ({page.url})"
        probe = page.evaluate(
            """() => {
                const pw = document.querySelector("input[type='password'], p.login_btn a");
                if (pw && pw.offsetParent !== null) return "LOGIN_FORM_VISIBLE";
                const txt = ((document.body && document.body.innerText) || "").slice(0, 1200).toLowerCase();
                const cues = [
                    "session expired", "session has expired", "logged in from another",
                    "duplicate login", "another device", "please login again",
                    "session timeout", "unauthorized access", "invalid session"
                ];
                for (const c of cues) {
                    if (txt.includes(c)) return "CUE:" + c;
                }
                return "";
            }""",
            timeout=2500,
        )
        if probe:
            return True, f"e-Trust session ended ({probe})"
    except Exception as e:
        if _is_crash_exception(e):
            raise _TabCrashError(f"Browser tab crashed checking session state: {e}")
    return False, ""

def _is_crash_exception(exc):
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

def is_page_crashed(page, crash_event=None):
    try:
        if crash_event is not None and crash_event.is_set():
            return True
        if page is None or page.is_closed():
            return True
        # Fast evaluate with short timeout; crashed renderer throws TargetClosedError / Page crashed
        probe = page.evaluate(
            "() => ((document.title || '') + ' ' + ((document.body && document.body.innerText) ? document.body.innerText.slice(0, 400) : '')).toLowerCase()",
            timeout=2500,
        )
        if any(k in probe for k in ("aw, snap", "something went wrong while displaying this webpage", "error code: out of memory")):
            return True
        return False
    except Exception as e:
        if _is_crash_exception(e):
            return True
        return False

class _TargetSavedController:
    """Authoritative state machine for S1 'Target = Saved' extraction with
    Dead-Zone Safety Stop, Optional End-ID Ceiling, and Sliding Window Chunk Leasing."""

    def __init__(
        self,
        start_num,
        target_saved,
        end_id_ceiling=0,
        dead_zone_limit=DEFAULT_DEAD_ZONE_LIMIT,
        window_span=S1_SLIDING_WINDOW_SPAN,
    ):
        self.start_num = int(start_num)
        self.target_saved = max(1, int(target_saved or 1))
        self.end_id_ceiling = int(end_id_ceiling or 0)
        if self.end_id_ceiling > 0 and self.end_id_ceiling < self.start_num:
            raise ValueError("End ID ceiling must be >= Starting Customer ID.")
        self.dead_zone_limit = max(1, int(dead_zone_limit or DEFAULT_DEAD_ZONE_LIMIT))
        self.window_span = max(40, min(40000, int(window_span or S1_SLIDING_WINDOW_SPAN)))

        self.saved_count = 0
        self.checked_count = 0
        self.consecutive_empty = 0
        self.prior_windows_skipped = 0
        self.current_window_skipped = 0
        self.leased_by_others = 0
        self.empty_window_slides = 0

        self.window_start = self.start_num
        self.window_end = self._compute_window_end(self.window_start)
        self.local_cursor = self.start_num
        self.stop_reason = ""  # "target_saved" | "dead_zone" | "end_id_ceiling" | "all_checked_limit"

    def _compute_window_end(self, w_start):
        w_end = w_start + self.window_span - 1
        if self.end_id_ceiling > 0:
            w_end = min(w_end, self.end_id_ceiling)
        return w_end

    @property
    def fleet_skipped(self):
        return self.prior_windows_skipped + self.current_window_skipped

    @property
    def percent(self):
        if self.target_saved <= 0:
            return 0.0
        return min(100.0, round((self.saved_count / float(self.target_saved)) * 100.0, 1))

    @property
    def range_label(self):
        if self.end_id_ceiling > 0:
            return f"{self.start_num} → {self.end_id_ceiling} (Target: {self.target_saved:,} saved)"
        return f"{self.start_num}+ (Target: {self.target_saved:,} saved)"

    def format_progress_line(self):
        return (
            f"Saved: {self.saved_count:,} / {self.target_saved:,} ({self.percent:.1f}%) "
            f"| Checked: {self.checked_count:,} | Fleet Skipped: {self.fleet_skipped:,}"
        )

    def should_stop(self):
        return bool(self.stop_reason)

    def id_exceeds_ceiling(self, cid_num):
        return self.end_id_ceiling > 0 and int(cid_num) > self.end_id_ceiling

    def record_saved(self, cid_num=0):
        self.checked_count += 1
        self.saved_count += 1
        self.consecutive_empty = 0
        if self.saved_count >= self.target_saved:
            self.stop_reason = "target_saved"
            return "target_saved"
        if self.end_id_ceiling > 0 and int(cid_num or 0) >= self.end_id_ceiling:
            self.stop_reason = "end_id_ceiling"
            return "end_id_ceiling"
        return ""

    def record_empty(self, cid_num=0):
        self.checked_count += 1
        self.consecutive_empty += 1
        if self.consecutive_empty >= self.dead_zone_limit:
            self.stop_reason = "dead_zone"
            return "dead_zone"
        if self.end_id_ceiling > 0 and int(cid_num or 0) >= self.end_id_ceiling:
            self.stop_reason = "end_id_ceiling"
            return "end_id_ceiling"
        return ""

    def note_window_stats(self, skipped_in_window, leased_in_window=0):
        self.current_window_skipped = max(self.current_window_skipped, int(skipped_in_window or 0))
        self.leased_by_others = int(leased_in_window or 0)

    def can_advance_window(self):
        if self.stop_reason:
            return False
        if self.end_id_ceiling > 0 and self.window_end >= self.end_id_ceiling:
            self.stop_reason = "end_id_ceiling"
            return False
        if self.empty_window_slides >= S1_MAX_CONSECUTIVE_EMPTY_WINDOWS:
            self.stop_reason = "all_checked_limit"
            return False
        return True

    def advance_window(self, had_work_in_window=False):
        if not self.can_advance_window():
            return False
        self.prior_windows_skipped += self.current_window_skipped
        self.current_window_skipped = 0
        if had_work_in_window:
            self.empty_window_slides = 0
        else:
            self.empty_window_slides += 1
        self.window_start = self.window_end + 1
        self.window_end = self._compute_window_end(self.window_start)
        return True

    def next_local_fallback_chunk(self, chunk_size=S1_CHUNK_SIZE):
        if self.stop_reason:
            return []
        if self.end_id_ceiling > 0 and self.local_cursor > self.end_id_ceiling:
            self.stop_reason = "end_id_ceiling"
            return []
        c_end = self.local_cursor + max(1, int(chunk_size or S1_CHUNK_SIZE)) - 1
        if self.end_id_ceiling > 0:
            c_end = min(c_end, self.end_id_ceiling)
        ids = list(range(self.local_cursor, c_end + 1))
        self.local_cursor = c_end + 1
        return ids


def extraction_worker(start_num, count, force_bypass=False, force_recheck=False, end_id_ceiling=0, dead_zone_limit=DEFAULT_DEAD_ZONE_LIMIT):
    target_saved = max(1, int(count or 1))
    end_id_ceiling = int(end_id_ceiling or 0)
    dead_zone_limit = max(1, int(dead_zone_limit or DEFAULT_DEAD_ZONE_LIMIT))
    ctrl = _TargetSavedController(
        start_num=start_num,
        target_saved=target_saved,
        end_id_ceiling=end_id_ceiling,
        dead_zone_limit=dead_zone_limit,
    )
    end_num = end_id_ceiling if end_id_ceiling > 0 else ctrl.window_end
    timestamp_str = datetime.now().strftime("%Y%m%d_%H%M%S")
    temp_excel_filename = f"S1_running_{start_num}_{timestamp_str}.xlsx"
    temp_excel_filepath = os.path.join(EXCEL_DIR, temp_excel_filename)
    excel_filename = temp_excel_filename
    excel_filepath = temp_excel_filepath

    extracted_records = []
    last_completed_num = start_num - 1
    last_saved_customer_id = ""
    caffeinate_proc = None
    session_code = generate_session_code()
    range_label = ctrl.range_label
    run_outcome = "completed"
    error_trace = ""
    checked_cnt = 0
    last_current_str = str(start_num)
    bell_already_rung = False

    # v2.1.0 Global S1 Checked Memory & Parallel Chunk Leasing state
    skipped_global_checked = 0
    leased_by_others = 0
    active_lease_id = ""
    chunk_confirmed_ids = []
    chunk_num = 0
    total_confirmed_this_run = 0
    recheck_cursor = start_num
    had_work_in_cur_window = False
    milestones_sent = set()

    page_crashed_event = threading.Event()
    stall_triggered_event = threading.Event()
    watchdog_stop_event = threading.Event()
    last_extract_ts = [time.time()]

    with state_lock:
        state["status_mode"] = ""
        state["status_alert"] = ""
        state["current_records"] = []
        state["duplicate_summary"] = None
    with _telemetry_lock:
        _last_live_emit[0] = 0.0
        _pending_recent_ids.clear()

    # v2.1.0 Pre-flight Global Checked Memory status check (read-only, non-blocking fallback if offline)
    _send_info_only_excel_dup_check(start_num, ctrl.window_end, session_code)
    total_work = target_saved
    preflight = _s1_checked_status(start_num, ctrl.window_end, session_code=session_code, force_recheck=force_recheck)
    if isinstance(preflight, dict) and preflight.get("ok"):
        pf_skipped = 0 if force_recheck else int(preflight.get("range_checked_count") or 0)
        pf_leased = int(preflight.get("range_leased_count") or 0)
        avail_cnt = int(preflight.get("range_available_count") or 0)
        ctrl.note_window_stats(pf_skipped, pf_leased)
        skipped_global_checked = ctrl.fleet_skipped
        leased_by_others = pf_leased
        ceil_note = f" (End ID ceiling: {end_id_ceiling})" if end_id_ceiling > 0 else " (open-ended until Target Saved)"
        if force_recheck:
            add_log(
                f"🔄 Force Re-check ENABLED — Target Saved: {target_saved:,} starting at {start_num}{ceil_note} "
                f"(dead-zone stop: {dead_zone_limit:,} empty checks; other laptops leased: {leased_by_others})."
            )
        else:
            add_log(
                f"🧠 Global Checked Memory (Window {ctrl.window_start} → {ctrl.window_end}): "
                f"{pf_skipped:,} already checked, {leased_by_others:,} leased by others, {avail_cnt:,} available · "
                f"Target Saved: {target_saved:,}{ceil_note} · Dead-zone stop: {dead_zone_limit:,} empty."
            )
            # Only short-circuit pre-flight if a bounded End-ID ceiling was explicitly set AND has 0 free IDs
            if avail_cnt <= 0 and end_id_ceiling > 0 and ctrl.window_end >= end_id_ceiling:
                msg_all_done = (
                    f"All IDs in {start_num} → {end_id_ceiling} are already checked in Global Checked Memory "
                    f"({skipped_global_checked:,} fleet skipped, {leased_by_others:,} leased by other laptops). "
                    f"Enable 'Force Re-check' to re-scan."
                )
                add_log(f"✅ {msg_all_done}")
                update_prog(
                    0, target_saved, 0,
                    skipped_global=skipped_global_checked, leased_others=leased_by_others,
                    chunk_num=0, force_recheck=force_recheck,
                    consecutive_empty=0, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
                )
                with state_lock:
                    state["status_mode"] = "completed"
                    state["status_alert"] = msg_all_done
                    state["is_running"] = False
                    state["is_paused"] = False
                    state["stop_requested"] = False
                play_ding()
                return
    else:
        add_log("ℹ️ Global Checked Memory relay check skipped (offline/timeout) — will retry when claiming chunks.")

    update_prog(
        0, target_saved, 0,
        skipped_global=skipped_global_checked, leased_others=leased_by_others,
        chunk_num=0, force_recheck=force_recheck,
        consecutive_empty=0, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
    )
    emit_telemetry(
        "started", "Running", range_label,
        current=0, total=target_saved, saved=0, current_item=str(start_num),
        send_telegram=True, session_code=session_code,
        range_start=start_num, range_end=(end_id_ceiling if end_id_ceiling > 0 else start_num),
        range_warned=True,
        auto_skip_mode=not force_recheck,
    )

    # Background 10-second heartbeat + 4-second remote command poller (stays active even during login/MFA)
    _hb_stop_event = threading.Event()
    _hb_metrics = {
        "current": 0,
        "saved": 0,
        "current_item": str(start_num),
    }
    def _heartbeat_and_cmd_worker():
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
                        "heartbeat", st_lbl, range_label,
                        current=_hb_metrics["current"],
                        total=total_work,
                        saved=_hb_metrics["saved"],
                        current_item=_hb_metrics["current_item"],
                        send_telegram=False,
                        session_code=session_code,
                        recent_ids=rem_b,
                        range_start=start_num,
                        range_end=end_num,
                        auto_skip_mode=not force_bypass,
                    )
                except Exception:
                    pass
    threading.Thread(target=_heartbeat_and_cmd_worker, daemon=True).start()


    try:
        if sys.platform == "darwin":
            caffeinate_proc = subprocess.Popen(["caffeinate", "-dimsu"])


        with sync_playwright() as p:
            _launch_headless = False
            _launch_args = [
                "--window-position=530,0",
                "--window-size=910,900",
                "--disable-dev-shm-usage",
                "--disable-gpu",
                "--disable-extensions",
                "--disable-background-networking",
                "--disable-renderer-backgrounding",
                "--disable-blink-features=AutomationControlled",
                "--disable-save-password-bubble",
                "--disable-popup-blocking",
                "--incognito"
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
            try:
                page.on("crash", lambda *_: page_crashed_event.set())
            except Exception:
                pass
            page.goto("https://etrust.my.coway.com", wait_until="domcontentloaded", timeout=60000)

            add_log("Checking e-Trust dashboard & navigating to Service...")

            # Step A: Click 'Service'
            nav_success = False
            for _ in range(180):
                with state_lock:
                    if state["stop_requested"]:
                        raise InterruptedError("Stopped by user.")
                if is_page_crashed(page, page_crashed_event):
                    raise _TabCrashError("Browser tab crashed (Aw, Snap!) during login/navigation.")
                if "main.do" in page.url or page.locator("text=All menu").count() > 0:
                    if not sleep_interruptible(1.2):
                        raise InterruptedError("Stopped by user.")
                    if click_sidebar_menu(page, "Service", verify_child_text="Heart Service Execution"):
                        nav_success = True
                        break
                if not sleep_interruptible(1.0):
                    raise InterruptedError("Stopped by user.")

            if not nav_success:
                raise RuntimeError("Timeout waiting for dashboard or 'Service' menu.")

            add_log("Opening Service menu...")
            if not sleep_interruptible(0.8):
                raise InterruptedError("Stopped by user.")

            # Step B: Click 'Heart Service Execution'
            for _ in range(15):
                with state_lock:
                    if state["stop_requested"]:
                        raise InterruptedError("Stopped by user.")
                if click_sidebar_menu(page, "Heart Service Execution", verify_child_text="HS Configuration"):
                    break
                if not sleep_interruptible(0.8):
                    raise InterruptedError("Stopped by user.")

            add_log("Navigating to Heart Service Execution...")
            if not sleep_interruptible(0.8):
                raise InterruptedError("Stopped by user.")

            # Step C: Click 'HS Configuration'
            hs_success = False
            for _ in range(15):
                with state_lock:
                    if state["stop_requested"]:
                        raise InterruptedError("Stopped by user.")
                if click_sidebar_menu(page, "HS Configuration"):
                    hs_success = True
                    break
                if not sleep_interruptible(0.8):
                    raise InterruptedError("Stopped by user.")

            if not hs_success:
                raise RuntimeError("Could not click 'HS Configuration'.")

            add_log("Opened HS Configuration. Expanding Link bar...")
            if not sleep_interruptible(2.0):
                raise InterruptedError("Stopped by user.")

            # Step D: Click box with diagonal arrow
            box_clicked = False
            for _ in range(12):
                with state_lock:
                    if state["stop_requested"]:
                        raise InterruptedError("Stopped by user.")
                if click_box_with_arrow(page):
                    box_clicked = True
                    break
                if not sleep_interruptible(0.8):
                    raise InterruptedError("Stopped by user.")

            if box_clicked:
                add_log("Link bar expanded and ready.")
            else:
                add_log("Step D warning: Will retry expanding Link bar on first matching record.")

            update_prog(0, total_work, 0, skipped_global=skipped_global_checked, leased_others=leased_by_others, chunk_num=0, force_recheck=force_recheck)
            add_log("Starting Parallel Chunk-Leased Customer ID extraction (Global Checked Memory + 2-min stall watchdog & crash guard active)...")

            # Start 2-minute (120s) stall watchdog once extraction loop begins
            last_extract_ts[0] = time.time()
            def _stall_watchdog():
                while not watchdog_stop_event.wait(2.0):
                    with state_lock:
                        if not state["is_running"] or state["stop_requested"]:
                            return
                        paused = state["is_paused"]
                    if paused:
                        last_extract_ts[0] = time.time()
                        continue
                    if (time.time() - last_extract_ts[0]) >= STALL_WATCHDOG_SEC:
                        stall_triggered_event.set()
                        with state_lock:
                            state["stop_requested"] = True
                        return
            threading.Thread(target=_stall_watchdog, daemon=True).start()

            def _check_watchdog_and_crash(cid_str):
                if page_crashed_event.is_set() or is_page_crashed(page, page_crashed_event):
                    raise _TabCrashError(f"Browser tab crashed (Aw, Snap!) at Customer ID {cid_str}.")
                if stall_triggered_event.is_set() or (time.time() - last_extract_ts[0]) >= STALL_WATCHDOG_SEC:
                    stall_triggered_event.set()
                    raise _StallTimeoutError(
                        f"S1 stalled for >2 minutes (120s) with zero new rows extracted. "
                        f"Stopped automatically & saved {len(extracted_records)} rows. "
                        f"Last extracted Customer ID: {last_saved_customer_id or 'None'}."
                    )

            # Claim initial chunk of 40 unchecked, unleased IDs via Sliding Window (fallback to sequential scan if Relay unreachable)
            relay_leasing_active = True
            pending_chunk_ids = []

            def _claim_next_sliding_chunk(commit_prev=False):
                nonlocal active_lease_id, chunk_confirmed_ids, chunk_num, skipped_global_checked, leased_by_others, had_work_in_cur_window, relay_leasing_active, recheck_cursor, end_num
                dev_lbl_now = _resolve_teammate_name(DEVICE_ID) or _resolve_first_name() or DEVICE_ID
                if commit_prev:
                    # Commit confirmed checked IDs and request next chunk in current window
                    commit_res = _s1_commit_and_claim_next(
                        active_lease_id,
                        chunk_confirmed_ids,
                        session_code=session_code,
                        next_claim={
                            "device_id": DEVICE_ID,
                            "device_label": dev_lbl_now,
                            "session_code": session_code,
                            "start_id": ctrl.window_start,
                            "end_id": ctrl.window_end,
                            "chunk_size": S1_CHUNK_SIZE,
                            "force_recheck": force_recheck,
                            "cursor": max(recheck_cursor, ctrl.window_start),
                            "ttl_sec": 900,
                        },
                    )
                    if not (isinstance(commit_res, dict) and commit_res.get("ok")):
                        add_log("⚠️ Could not commit chunk to Cloud Relay (will release on exit). Ending batch safely.")
                        return []
                    add_log(
                        f"🧠 Committed Chunk #{chunk_num} ({len(chunk_confirmed_ids)} confirmed checked -> "
                        f"{commit_res.get('interval_count', '?')} compressed intervals)."
                    )
                    chunk_confirmed_ids = []
                    active_lease_id = ""
                    claim_obj = commit_res.get("next_claim") if isinstance(commit_res.get("next_claim"), dict) else {}
                else:
                    claim_obj = _s1_claim_chunk(
                        ctrl.window_start, ctrl.window_end, session_code=session_code, chunk_size=S1_CHUNK_SIZE,
                        force_recheck=force_recheck, cursor=max(recheck_cursor, ctrl.window_start),
                    )
                    if not (isinstance(claim_obj, dict) and claim_obj.get("ok")):
                        relay_leasing_active = False
                        add_log("⚠️ Could not reach Cloud Relay for chunk leasing — running safe sequential local fallback.")
                        return ctrl.next_local_fallback_chunk(S1_CHUNK_SIZE)

                # Slide forward through exhausted windows until we find free IDs OR hit ceiling/safety cap
                while True:
                    if not (isinstance(claim_obj, dict) and claim_obj.get("ok")):
                        add_log("⚠️ Next chunk claim failed — ending batch cleanly and preserving saved rows.")
                        return []
                    active_lease_id = str(claim_obj.get("lease_id") or "")
                    got_ids = [int(x) for x in (claim_obj.get("ids") or []) if int(x) > 0 and not ctrl.id_exceeds_ceiling(int(x))]
                    ctrl.note_window_stats(
                        int(claim_obj.get("skipped_checked_in_range") or 0),
                        int(claim_obj.get("leased_by_others_in_range") or 0),
                    )
                    skipped_global_checked = ctrl.fleet_skipped
                    leased_by_others = ctrl.leased_by_others
                    if got_ids:
                        had_work_in_cur_window = True
                        chunk_num += 1
                        end_num = ctrl.window_end
                        add_log(
                            f"🤝 Claimed Chunk #{chunk_num}: {len(got_ids)} IDs ({got_ids[0]} → {got_ids[-1]}) · "
                            f"{ctrl.format_progress_line()}"
                        )
                        update_prog(
                            ctrl.checked_count, target_saved, ctrl.saved_count,
                            skipped_global=skipped_global_checked, leased_others=leased_by_others,
                            chunk_num=chunk_num, force_recheck=force_recheck,
                            consecutive_empty=ctrl.consecutive_empty, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
                        )
                        return got_ids

                    # No IDs in current window: either slide to next window or stop at ceiling/limit
                    if ctrl.advance_window(had_work_in_window=had_work_in_cur_window):
                        had_work_in_cur_window = False
                        recheck_cursor = max(recheck_cursor, ctrl.window_start)
                        end_num = ctrl.window_end
                        add_log(
                            f"⏭️ Window exhausted (Fleet Skipped so far: {ctrl.fleet_skipped:,}) — "
                            f"sliding forward to {ctrl.window_start} → {ctrl.window_end} to reach Target Saved ({ctrl.saved_count:,}/{target_saved:,})..."
                        )
                        claim_obj = _s1_claim_chunk(
                            ctrl.window_start, ctrl.window_end, session_code=session_code, chunk_size=S1_CHUNK_SIZE,
                            force_recheck=force_recheck, cursor=recheck_cursor,
                        )
                        continue

                    if ctrl.stop_reason == "end_id_ceiling":
                        if claim_obj.get("waiting_for_other_leases"):
                            add_log(f"✅ End ID ceiling {end_id_ceiling} reached! ({leased_by_others} remaining IDs are being finished by other laptops.)")
                        else:
                            add_log(f"✅ End ID ceiling {end_id_ceiling} reached — {ctrl.format_progress_line()}.")
                    elif ctrl.stop_reason == "all_checked_limit":
                        add_log(f"✅ Stopped after scanning {S1_MAX_CONSECUTIVE_EMPTY_WINDOWS} consecutive already-checked windows ({ctrl.fleet_skipped:,} Fleet Skipped) with no free IDs.")
                    return []

            pending_chunk_ids = _claim_next_sliding_chunk(commit_prev=False)
            update_prog(
                ctrl.checked_count, target_saved, ctrl.saved_count,
                skipped_global=skipped_global_checked, leased_others=leased_by_others,
                chunk_num=chunk_num, force_recheck=force_recheck,
                consecutive_empty=ctrl.consecutive_empty, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
            )

            def _open_fresh_hs_config_page(ctx, old_pg, crash_ev, reason="periodic RAM recycle"):
                """Open a fresh Playwright page inside the SAME authenticated context (zero extra MFA OTP),
                close old/extra tabs to free Windows Chromium RAM, and re-navigate to HS Configuration."""
                last_extract_ts[0] = time.time()
                add_log(f"♻️ [RAM Recycle] Reopening fresh e-Trust HS Configuration tab ({reason}) — keeping session (no extra OTP)...")
                crash_ev.clear()
                last_err = None
                for _attempt in range(2):
                    new_pg = None
                    try:
                        new_pg = ctx.new_page()
                        new_pg.set_default_timeout(15000)
                        try:
                            new_pg.on("crash", lambda *_: crash_ev.set())
                        except Exception:
                            pass
                        # Close old bloated page and any stray popup tabs to release Chromium renderer memory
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
                        last_extract_ts[0] = time.time()

                        new_pg.goto("https://etrust.my.coway.com/common/main.do", wait_until="domcontentloaded", timeout=45000)
                        if not sleep_interruptible(1.2):
                            raise InterruptedError("Stopped by user.")
                        kicked_r, kick_rsn_r = _is_session_kicked_out(new_pg)
                        if kicked_r:
                            raise _SessionKickoutError(kick_rsn_r)

                        nav_ok = False
                        for _ in range(25):
                            with state_lock:
                                if state["stop_requested"]:
                                    raise InterruptedError("Stopped by user.")
                            if is_page_crashed(new_pg, crash_ev):
                                raise _TabCrashError("Fresh tab crashed while loading e-Trust dashboard.")
                            if "main.do" in (new_pg.url or "") or new_pg.locator("text=All menu").count() > 0:
                                if click_sidebar_menu(new_pg, "Service", verify_child_text="Heart Service Execution"):
                                    nav_ok = True
                                    break
                            kicked_r2, kick_rsn_r2 = _is_session_kicked_out(new_pg)
                            if kicked_r2:
                                raise _SessionKickoutError(kick_rsn_r2)
                            if not sleep_interruptible(0.8):
                                raise InterruptedError("Stopped by user.")
                        if not nav_ok:
                            raise RuntimeError("Could not expand 'Service' menu on recycled tab.")

                        if not sleep_interruptible(0.6):
                            raise InterruptedError("Stopped by user.")
                        for _ in range(15):
                            with state_lock:
                                if state["stop_requested"]:
                                    raise InterruptedError("Stopped by user.")
                            if click_sidebar_menu(new_pg, "Heart Service Execution", verify_child_text="HS Configuration"):
                                break
                            if not sleep_interruptible(0.6):
                                raise InterruptedError("Stopped by user.")

                        if not sleep_interruptible(0.6):
                            raise InterruptedError("Stopped by user.")
                        hs_ok = False
                        for _ in range(15):
                            with state_lock:
                                if state["stop_requested"]:
                                    raise InterruptedError("Stopped by user.")
                            if click_sidebar_menu(new_pg, "HS Configuration"):
                                hs_ok = True
                                break
                            if not sleep_interruptible(0.6):
                                raise InterruptedError("Stopped by user.")
                        if not hs_ok:
                            raise RuntimeError("Could not click 'HS Configuration' on recycled tab.")

                        if not sleep_interruptible(1.8):
                            raise InterruptedError("Stopped by user.")
                        for _ in range(8):
                            with state_lock:
                                if state["stop_requested"]:
                                    raise InterruptedError("Stopped by user.")
                            if click_box_with_arrow(new_pg):
                                break
                            if not sleep_interruptible(0.6):
                                raise InterruptedError("Stopped by user.")

                        last_extract_ts[0] = time.time()
                        add_log("✅ [RAM Recycle] Fresh e-Trust HS Configuration tab ready (memory cleared)!")
                        return new_pg
                    except (InterruptedError, _SessionKickoutError):
                        raise
                    except Exception as rec_e:
                        last_err = rec_e
                        old_pg = new_pg if new_pg is not None else old_pg
                        if _attempt == 0:
                            add_log(f"  ⚠️ Tab reopen attempt 1 failed ({str(rec_e)[:100]}), retrying once...")
                            if not sleep_interruptible(1.2):
                                raise InterruptedError("Stopped by user.")
                raise _TabCrashError(f"Failed to reopen fresh e-Trust tab after 2 attempts: {last_err}")

            S1_PAGE_RECYCLE_EVERY = 175
            S1_MAX_TAB_CRASH_RECOVERIES = 6
            S1_MAX_CONSECUTIVE_CRASHES = 3
            items_since_recycle = 0
            tab_crash_recoveries = 0
            consecutive_tab_crashes = 0

            def _recover_s1_tab_crash(cid_num, cid_str, err, already_saved=False):
                nonlocal page, items_since_recycle, tab_crash_recoveries, consecutive_tab_crashes, recheck_cursor
                tab_crash_recoveries += 1
                consecutive_tab_crashes += 1
                if tab_crash_recoveries > S1_MAX_TAB_CRASH_RECOVERIES or consecutive_tab_crashes > S1_MAX_CONSECUTIVE_CRASHES:
                    raise _TabCrashError(
                        f"Browser tab crashed repeatedly ({tab_crash_recoveries}x, {consecutive_tab_crashes} consecutive) at Customer ID {cid_str}: {err}"
                    )
                note = "row already saved" if already_saved else f"ID {cid_str} left unchecked"
                add_log(
                    f"🩹 [Auto-Recover #{tab_crash_recoveries}/{S1_MAX_TAB_CRASH_RECOVERIES}] "
                    f"Tab crash / Frame detached at Customer ID {cid_str} ({str(err)[:110]}) — "
                    f"reopening fresh e-Trust tab & continuing from next ID ({note})..."
                )
                recheck_cursor = max(recheck_cursor, cid_num + 1)
                page = _open_fresh_hs_config_page(
                    context, page, page_crashed_event,
                    reason=f"auto-recovery #{tab_crash_recoveries} after {cid_str}",
                )
                items_since_recycle = 0

            stop_loop_now = False
            while pending_chunk_ids and not stop_loop_now:
                for current_num in pending_chunk_ids:
                    if not wait_if_remotely_paused(range_label, checked_cnt, total_work, len(extracted_records), last_saved_customer_id or last_current_str, session_code):
                        if stall_triggered_event.is_set():
                            _check_watchdog_and_crash(last_current_str)
                        add_log("Stop requested. Releasing remaining chunk IDs, saving Excel and closing...")
                        run_outcome = "paused"
                        stop_loop_now = True
                        break
                    with state_lock:
                        if state["stop_requested"]:
                            if stall_triggered_event.is_set():
                                _check_watchdog_and_crash(last_current_str)
                            add_log("Stop requested. Releasing remaining chunk IDs, saving Excel and closing...")
                            run_outcome = "paused"
                            stop_loop_now = True
                            break

                    current_str = str(current_num)
                    last_current_str = current_str
                    item_active_t0 = time.time()

                    # Periodic browser tab recycling every 175 items to prevent Windows Chromium RAM buildup / Aw, Snap!
                    if items_since_recycle >= S1_PAGE_RECYCLE_EVERY:
                        try:
                            page = _open_fresh_hs_config_page(
                                context, page, page_crashed_event,
                                reason=f"periodic RAM recycle after {items_since_recycle} items",
                            )
                            items_since_recycle = 0
                        except (_StallTimeoutError, _SessionKickoutError, InterruptedError):
                            raise
                        except Exception as _rec_err:
                            if isinstance(_rec_err, _TabCrashError) or _is_crash_exception(_rec_err) or page_crashed_event.is_set():
                                _recover_s1_tab_crash(current_num, current_str, _rec_err, already_saved=False)
                                continue
                            raise

                    items_since_recycle += 1
                    try:
                        _check_watchdog_and_crash(current_str)
                        kicked, kick_rsn = _is_session_kicked_out(page)
                        if kicked:
                            raise _SessionKickoutError(kick_rsn)
                    except _TabCrashError as _pre_ce:
                        _recover_s1_tab_crash(current_num, current_str, _pre_ce, already_saved=False)
                        continue

                    if ctrl.id_exceeds_ceiling(current_num):
                        ctrl.stop_reason = "end_id_ceiling"
                        add_log(f"🏁 End ID ceiling {end_id_ceiling} reached — {ctrl.format_progress_line()}.")
                        stop_loop_now = True
                        break

                    add_log(
                        f"[Saved {ctrl.saved_count:,}/{target_saved:,} | Check #{ctrl.checked_count + 1:,}] "
                        f"[Chunk #{max(1, chunk_num)}] Searching Customer ID {current_str}..."
                    )

                    try:
                        target = page
                        for f in page.frames:
                            try:
                                if f.locator("th:has-text('Customer'), td:has-text('Customer'), label:has-text('Customer')").count() > 0:
                                    target = f
                                    break
                            except Exception as fe:
                                if _is_crash_exception(fe):
                                    raise _TabCrashError(f"Browser tab crashed (Aw, Snap!) while scanning frames at Customer ID {current_str}: {fe}")

                        # Step E: Enter Customer ID
                        typed = False
                        try:
                            cust_loc = target.locator("input[placeholder*='Customer' i], input[name*='cust' i], input[id*='cust' i]")
                            if cust_loc.count() > 0 and cust_loc.first.is_visible():
                                cust_loc.first.fill("")
                                cust_loc.first.fill(current_str)
                                typed = True
                        except Exception as ee:
                            if _is_crash_exception(ee):
                                raise _TabCrashError(f"Browser tab crashed (Aw, Snap!) entering Customer ID {current_str}: {ee}")

                        if not typed:
                            typed = target.evaluate("""
                            (val) => {
                                const labels = Array.from(document.querySelectorAll('th, td, label, span'));
                                for (const lbl of labels) {
                                    if ((lbl.innerText || '').trim() === 'Customer' && lbl.offsetParent !== null) {
                                        const nextEl = lbl.nextElementSibling;
                                        if (nextEl) {
                                            const inp = nextEl.tagName === 'INPUT' ? nextEl : nextEl.querySelector('input');
                                            if (inp) {
                                                inp.value = '';
                                                inp.focus();
                                                inp.value = val;
                                                inp.dispatchEvent(new Event('input', { bubbles: true }));
                                                inp.dispatchEvent(new Event('change', { bubbles: true }));
                                                return true;
                                            }
                                        }
                                    }
                                }
                                return false;
                            }
                            """, current_str)

                        if not typed:
                            kicked2, kick_rsn2 = _is_session_kicked_out(page)
                            if kicked2:
                                raise _SessionKickoutError(kick_rsn2)
                            add_log(f"  ⚠️ Search input not visible for {current_str} — NOT marking as checked (leaving unchecked for retry).")
                            recheck_cursor = max(recheck_cursor, current_num + 1)
                            continue

                        if not sleep_interruptible(0.3):
                            if stall_triggered_event.is_set():
                                _check_watchdog_and_crash(current_str)
                            run_outcome = "paused"
                            stop_loop_now = True
                            break

                        # Step F: Click Search (1 time, NO Enter key)
                        try:
                            search_btn = target.locator("a:has-text('Search'), button:has-text('Search')").last
                            search_btn.click(force=True)
                        except Exception as se:
                            if _is_crash_exception(se):
                                raise _TabCrashError(f"Browser tab crashed (Aw, Snap!) clicking Search at Customer ID {current_str}: {se}")
                            target.evaluate("""
                            () => {
                                const els = Array.from(document.querySelectorAll('a, button, span, div'));
                                for (const el of els) {
                                    const txt = (el.innerText || '').trim();
                                    if ((txt === 'Search' || txt.endsWith('Search')) && el.offsetParent !== null) {
                                        el.click();
                                        return true;
                                    }
                                }
                                return false;
                            }
                            """)

                        if not sleep_interruptible(2.2):
                            if stall_triggered_event.is_set():
                                _check_watchdog_and_crash(current_str)
                            run_outcome = "paused"
                            stop_loop_now = True
                            break

                        # -------------------------------------------------------------
                        # STEP G & STEP H: ROW 1 ONLY UNDER 'Branch Code' -> 'HS Basic Info'
                        # Critical Accuracy Rule: ONLY mark confirmed NO_DATA when grid/page is genuinely rendered
                        # without session expiry or network error.
                        # -------------------------------------------------------------
                        popup_page = None
                        popup_frame = None
                        is_sep_win = False
                        grid_status = "GRID_MISSING"
                        popup_failed_after_found = False

                        for _pop_attempt in range(3):
                            _check_watchdog_and_crash(current_str)
                            with state_lock:
                                if state["stop_requested"]:
                                    raise InterruptedError("Stopped by user.")

                            grid_status = target.evaluate("""
                            () => {
                                document.querySelectorAll('[data-s1a-branch-row1]').forEach(e => e.removeAttribute('data-s1a-branch-row1'));

                                const pw = document.querySelector("input[type='password'], p.login_btn a");
                                if (pw && pw.offsetParent !== null) return 'SESSION_EXPIRED';

                                const bodyText = (document.body.innerText || '').toLowerCase();
                                if (bodyText.includes('session expired') || bodyText.includes('session has expired') || bodyText.includes('duplicate login') || bodyText.includes('logged in from another') || bodyText.includes('please login again')) {
                                    return 'SESSION_EXPIRED';
                                }
                                if (bodyText.includes('no data to display') || bodyText.includes('no data found') || bodyText.includes('no record found')) {
                                    return 'NO_DATA_CONFIRMED';
                                }

                                let branchHeader = null;
                                const allHeaders = Array.from(document.querySelectorAll('th, td, div, span'));
                                for (const h of allHeaders) {
                                    if ((h.innerText || '').trim() === 'Branch Code' && h.offsetParent !== null) {
                                        const r = h.getBoundingClientRect();
                                        if (r.width > 20 && r.height > 10) {
                                            branchHeader = h;
                                            break;
                                        }
                                    }
                                }

                                if (branchHeader) {
                                    const hRect = branchHeader.getBoundingClientRect();
                                    const bodyCells = Array.from(document.querySelectorAll('.aui-grid-body-panel td, .aui-grid-body-panel div.aui-grid-cell'));
                                    let bestCell = null;
                                    let minTop = 999999;

                                    for (const cell of bodyCells) {
                                        if (cell.offsetParent === null) continue;
                                        const txt = (cell.innerText || cell.textContent || '').trim();
                                        if (!txt || txt.toLowerCase().includes('no data')) continue;
                                        const r = cell.getBoundingClientRect();
                                        if (r.width < 15 || r.height < 12 || r.height > 65) continue;
                                        const cellCenterX = r.left + (r.width / 2);
                                        if (cellCenterX >= hRect.left - 5 && cellCenterX <= hRect.right + 5 && r.top >= hRect.bottom - 5) {
                                            if (r.top < minTop) {
                                                minTop = r.top;
                                                bestCell = cell;
                                            }
                                        }
                                    }

                                    if (bestCell) {
                                        bestCell.setAttribute('data-s1a-branch-row1', 'true');
                                        return 'FOUND';
                                    }
                                    return 'NO_DATA_CONFIRMED';
                                }

                                const auiPanel = document.querySelector('.aui-grid-body-panel');
                                if (auiPanel) {
                                    const auiCells = Array.from(auiPanel.querySelectorAll('td, div.aui-grid-cell'));
                                    for (const cell of auiCells) {
                                        if (cell.offsetParent === null) continue;
                                        const txt = (cell.innerText || cell.textContent || '').trim();
                                        if (!txt || txt.toLowerCase().includes('no data')) continue;
                                        const r = cell.getBoundingClientRect();
                                        if (r.width >= 15 && r.height >= 12 && r.height <= 65) {
                                            cell.setAttribute('data-s1a-branch-row1', 'true');
                                            return 'FOUND';
                                        }
                                    }
                                    return 'NO_DATA_CONFIRMED';
                                }

                                return 'GRID_MISSING';
                            }
                            """)

                            if grid_status == "SESSION_EXPIRED":
                                raise _SessionKickoutError(f"e-Trust session expired/logged out at Customer ID {current_str}.")

                            if grid_status == "NO_DATA_CONFIRMED":
                                add_log(f"  No record found for {current_str} (confirmed). Skipping.")
                                break

                            if grid_status == "GRID_MISSING":
                                if _pop_attempt < 1:
                                    time.sleep(0.8)
                                    continue
                                kicked3, kick_rsn3 = _is_session_kicked_out(page)
                                if kicked3:
                                    raise _SessionKickoutError(kick_rsn3)
                                add_log(f"  ⚠️ e-Trust grid unavailable for {current_str} (network/render glitch) — NOT marking checked.")
                                break

                            # Step G: Click Row 1 cell under 'Branch Code'
                            branch_cell_loc = target.locator("[data-s1a-branch-row1='true']").first
                            if branch_cell_loc.count() > 0:
                                branch_cell_loc.scroll_into_view_if_needed()
                                branch_cell_loc.click()
                            else:
                                time.sleep(0.4)
                                continue

                            if not sleep_interruptible(0.5):
                                if stall_triggered_event.is_set():
                                    _check_watchdog_and_crash(current_str)
                                raise InterruptedError("Stopped by user.")

                            # Step H: Click 'HS Basic Info' (javascript:fn_basicInfo())
                            hs_btn = target.locator("a[href*='fn_basicInfo' i], a:has-text('HS Basic Info')")
                            if hs_btn.count() == 0 or not hs_btn.first.is_visible():
                                click_box_with_arrow(page)
                                time.sleep(0.5)

                            if hs_btn.count() > 0 and hs_btn.first.is_visible():
                                try:
                                    hs_btn.first.click()
                                except Exception:
                                    try:
                                        hs_btn.first.click(force=True)
                                    except Exception:
                                        pass

                            try:
                                target.evaluate("""
                                () => {
                                    const s = document.createElement('script');
                                    s.textContent = "if (typeof fn_basicInfo === 'function') { fn_basicInfo(); }";
                                    (document.head || document.documentElement).appendChild(s);
                                    s.remove();
                                }
                                """)
                            except Exception as pe:
                                if _is_crash_exception(pe):
                                    raise _TabCrashError(f"Browser tab crashed (Aw, Snap!) opening Basic Info at Customer ID {current_str}: {pe}")

                            for _ in range(8):
                                if not sleep_interruptible(0.4):
                                    if stall_triggered_event.is_set():
                                        _check_watchdog_and_crash(current_str)
                                    raise InterruptedError("Stopped by user.")
                                popup_page, popup_frame, is_sep_win = find_basic_info_popup(page)
                                if popup_frame:
                                    break

                            if popup_frame:
                                break
                            elif _pop_attempt < 2:
                                add_log(f"  Retrying Basic Info popup for {current_str} ({_pop_attempt + 2}/3)...")
                                click_box_with_arrow(page)
                                time.sleep(0.4)
                            else:
                                add_log(f"  ⚠️ Basic Info popup timed out for {current_str} after 3 attempts — NOT marking as checked.")
                                popup_failed_after_found = True

                        if grid_status == "NO_DATA_CONFIRMED":
                            # Confirmed empty by rendered HS Configuration grid -> mark checked!
                            consecutive_tab_crashes = 0
                            last_extract_ts[0] = time.time()  # Active confirmed check -> browser is healthy, not stalled!
                            chunk_confirmed_ids.append(current_num)
                            total_confirmed_this_run += 1
                            last_completed_num = current_num
                            recheck_cursor = max(recheck_cursor, current_num + 1)
                            stop_sig = ctrl.record_empty(current_num)
                            checked_cnt = ctrl.checked_count
                            _hb_metrics["current"] = checked_cnt
                            _hb_metrics["saved"] = ctrl.saved_count
                            _hb_metrics["current_item"] = current_str
                            update_prog(
                                checked_cnt, target_saved, ctrl.saved_count,
                                skipped_global=ctrl.fleet_skipped, leased_others=leased_by_others,
                                chunk_num=chunk_num, force_recheck=force_recheck,
                                item_duration=(time.time() - item_active_t0),
                                consecutive_empty=ctrl.consecutive_empty, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
                            )
                            emit_live_progress(range_label, checked_cnt, target_saved, ctrl.saved_count, last_saved_customer_id or current_str, session_code)
                            if stop_sig == "dead_zone":
                                run_outcome = "dead_zone"
                                error_trace = (
                                    f"Stopped: Dead-zone limit reached — {dead_zone_limit:,} consecutive empty checks "
                                    f"without saving a valid record. {ctrl.format_progress_line()}."
                                )
                                add_log(f"🛑 {error_trace}")
                                with state_lock:
                                    state["status_mode"] = "dead_zone"
                                    state["status_alert"] = f"Stopped: Dead-zone limit reached — {dead_zone_limit:,} consecutive empty checks"
                                play_alert_bell("Glass")
                                bell_already_rung = True
                                stop_loop_now = True
                                break
                            if stop_sig == "end_id_ceiling":
                                add_log(f"🏁 Reached End ID ceiling {end_id_ceiling} — {ctrl.format_progress_line()}.")
                                stop_loop_now = True
                                break
                            continue

                        if grid_status == "GRID_MISSING" or popup_failed_after_found or not popup_frame:
                            # Unconfirmed (network glitch / popup timeout) -> DO NOT add to chunk_confirmed_ids!
                            last_extract_ts[0] = time.time()
                            recheck_cursor = max(recheck_cursor, current_num + 1)
                            stop_sig = ctrl.record_empty(current_num)
                            checked_cnt = ctrl.checked_count
                            _hb_metrics["current"] = checked_cnt
                            _hb_metrics["saved"] = ctrl.saved_count
                            _hb_metrics["current_item"] = current_str
                            update_prog(
                                checked_cnt, target_saved, ctrl.saved_count,
                                skipped_global=ctrl.fleet_skipped, leased_others=leased_by_others,
                                chunk_num=chunk_num, force_recheck=force_recheck,
                                item_duration=(time.time() - item_active_t0),
                                consecutive_empty=ctrl.consecutive_empty, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
                            )
                            if stop_sig == "dead_zone":
                                run_outcome = "dead_zone"
                                error_trace = (
                                    f"Stopped: Dead-zone limit reached — {dead_zone_limit:,} consecutive empty checks "
                                    f"without saving a valid record. {ctrl.format_progress_line()}."
                                )
                                add_log(f"🛑 {error_trace}")
                                with state_lock:
                                    state["status_mode"] = "dead_zone"
                                    state["status_alert"] = f"Stopped: Dead-zone limit reached — {dead_zone_limit:,} consecutive empty checks"
                                play_alert_bell("Glass")
                                bell_already_rung = True
                                stop_loop_now = True
                                break
                            if stop_sig == "end_id_ceiling":
                                add_log(f"🏁 Reached End ID ceiling {end_id_ceiling} — {ctrl.format_progress_line()}.")
                                stop_loop_now = True
                                break
                            continue

                        if not sleep_interruptible(0.5):
                            if stall_triggered_event.is_set():
                                _check_watchdog_and_crash(current_str)
                            run_outcome = "paused"
                            stop_loop_now = True
                            break

                        # Step I: Non-blocking unmask of NRIC Stars
                        try:
                            popup_frame.evaluate("""
                            () => {
                                document.querySelectorAll('[data-s1a-nric]').forEach(e => e.removeAttribute('data-s1a-nric'));
                                const cells = Array.from(document.querySelectorAll('th, td, label, span'));
                                for (const cell of cells) {
                                    const t = (cell.innerText || '').trim().toLowerCase().replace(/[:*]/g, '').replace(/\\s+/g, ' ').trim();
                                    if (t === 'nric/company no' || t === 'nric / company no' || t === 'nric' || t === 'ic no') {
                                        const next = cell.nextElementSibling;
                                        if (next) {
                                            next.setAttribute('data-s1a-nric', 'true');
                                            const targets = [next, ...Array.from(next.querySelectorAll('*'))];
                                            for (const el of targets) {
                                                ['mouseover', 'mouseenter', 'mousemove'].forEach(evt => {
                                                    el.dispatchEvent(new MouseEvent(evt, { bubbles: true, cancelable: true, view: window }));
                                                });
                                            }
                                            break;
                                        }
                                    }
                                }
                            }
                            """)
                            nric_target = popup_frame.locator("[data-s1a-nric='true']").first
                            if nric_target.count() > 0:
                                try:
                                    nric_target.hover(force=True, timeout=1200)
                                except Exception:
                                    pass
                        except Exception as ne:
                            if _is_crash_exception(ne):
                                raise _TabCrashError(f"Browser tab crashed (Aw, Snap!) unmasking NRIC at Customer ID {current_str}: {ne}")

                        if not sleep_interruptible(1.0):
                            if stall_triggered_event.is_set():
                                _check_watchdog_and_crash(current_str)
                            run_outcome = "paused"
                            stop_loop_now = True
                            break

                        # Step J: Scoped Scrape ONLY inside the Basic Info popup container (NEVER background AUIGrid headers!)
                        scraped = popup_frame.evaluate("""
                        () => {
                            const res = { order_no: '', cust_name: '', nric: '', product: '' };

                            // Find the exact popup container or table that holds 'NRIC/Company No'
                            let modalRoot = null;
                            const allTh = Array.from(document.querySelectorAll('th, td, label'));
                            for (const el of allTh) {
                                const t = (el.textContent || '').trim().toLowerCase().replace(/[:*]/g, '').replace(/\\s+/g, ' ').trim();
                                if (t === 'nric/company no' || t === 'nric / company no') {
                                    modalRoot = el.closest('.popup_wrap, .pop_wrap, .layer_pop, .pop_body, table') || document;
                                    if (modalRoot.tagName === 'TABLE' && modalRoot.parentElement) {
                                        modalRoot = modalRoot.parentElement;
                                    }
                                    break;
                                }
                            }
                            if (!modalRoot) modalRoot = document;

                            const getValFromModal = (labels) => {
                                const cells = Array.from(modalRoot.querySelectorAll('th, td, label'));
                                for (const cell of cells) {
                                    if (cell.closest('.aui-grid, .aui-grid-header-panel, .aui-grid-body-panel')) continue;
                                    const labelTxt = (cell.textContent || cell.innerText || '').trim().toLowerCase().replace(/[:*]/g, '').replace(/\\s+/g, ' ').trim();
                                    for (const targetLbl of labels) {
                                        if (labelTxt === targetLbl) {
                                            const next = cell.nextElementSibling;
                                            if (next && next.tagName === 'TD') {
                                                const inp = next.querySelector('input, select, textarea');
                                                const val = inp ? (inp.value || '').trim() : (next.textContent || next.innerText || '').replace(/\\s+/g, ' ').trim();
                                                if (val) return val;
                                            }
                                        }
                                    }
                                }
                                return '';
                            };

                            res.order_no = getValFromModal(['order no', 'order no.', 'sales order', 'order number']);
                            res.cust_name = getValFromModal(['customer name', 'cust name', 'name']);
                            res.nric = getValFromModal(['nric/company no', 'nric / company no', 'nric', 'ic no', 'nric / passport', 'new ic']);
                            res.product = getValFromModal(['product', 'product name', 'model', 'stk desc']);
                            return res;
                        }
                        """)
                    except (_StallTimeoutError, _SessionKickoutError, InterruptedError):
                        raise
                    except _TabCrashError as _iter_ce:
                        _recover_s1_tab_crash(current_num, current_str, _iter_ce, already_saved=False)
                        continue
                    except Exception as iter_exc:
                        if _is_crash_exception(iter_exc) or page_crashed_event.is_set():
                            _recover_s1_tab_crash(current_num, current_str, iter_exc, already_saved=False)
                            continue
                        kicked_e, kick_rsn_e = _is_session_kicked_out(page)
                        if kicked_e:
                            raise _SessionKickoutError(kick_rsn_e)
                        # Transient timeout / network error on single ID: NEVER mark as checked!
                        add_log(f"  ⚠️ Network/timeout error at Customer ID {current_str} ({str(iter_exc)[:110]}) — NOT marking checked.")
                        recheck_cursor = max(recheck_cursor, current_num + 1)
                        continue

                    # Guard against completely empty popup scrape (invalid record -> do NOT count toward Target Saved)
                    if not any(str(scraped.get(k) or "").strip() for k in ("order_no", "cust_name", "nric", "product")):
                        add_log(f"  ⚠️ Blank Basic Info popup for {current_str} — not counted as saved & not marked checked.")
                        try:
                            close_basic_info_popup(page, popup_page, is_sep_win)
                        except Exception:
                            pass
                        last_extract_ts[0] = time.time()
                        recheck_cursor = max(recheck_cursor, current_num + 1)
                        stop_sig = ctrl.record_empty(current_num)
                        checked_cnt = ctrl.checked_count
                        _hb_metrics["current"] = checked_cnt
                        _hb_metrics["saved"] = ctrl.saved_count
                        _hb_metrics["current_item"] = current_str
                        update_prog(
                            checked_cnt, target_saved, ctrl.saved_count,
                            skipped_global=ctrl.fleet_skipped, leased_others=leased_by_others,
                            chunk_num=chunk_num, force_recheck=force_recheck,
                            item_duration=(time.time() - item_active_t0),
                            consecutive_empty=ctrl.consecutive_empty, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
                        )
                        if stop_sig == "dead_zone":
                            run_outcome = "dead_zone"
                            error_trace = (
                                f"Stopped: Dead-zone limit reached — {dead_zone_limit:,} consecutive empty checks "
                                f"without saving a valid record. {ctrl.format_progress_line()}."
                            )
                            add_log(f"🛑 {error_trace}")
                            with state_lock:
                                state["status_mode"] = "dead_zone"
                                state["status_alert"] = f"Stopped: Dead-zone limit reached — {dead_zone_limit:,} consecutive empty checks"
                            play_alert_bell("Glass")
                            bell_already_rung = True
                            stop_loop_now = True
                            break
                        if stop_sig == "end_id_ceiling":
                            add_log(f"🏁 Reached End ID ceiling {end_id_ceiling} — {ctrl.format_progress_line()}.")
                            stop_loop_now = True
                            break
                        continue

                    rec = {
                        "Customer ID": current_str,
                        "Order Number": scraped["order_no"],
                        "Customer Name": scraped["cust_name"],
                        "NRIC": scraped["nric"],
                        "Product": scraped["product"],
                        "Date": datetime.now().strftime("%Y-%m-%d"),
                        "Batch": "",
                    }
                    extracted_records.append(rec)
                    # Confirmed saved record -> add to chunk_confirmed_ids!
                    chunk_confirmed_ids.append(current_num)
                    total_confirmed_this_run += 1
                    with state_lock:
                        state["current_records"] = list(extracted_records)
                    if _is_owner_laptop():
                        save_to_excel(extracted_records, temp_excel_filepath, mirror_desktop=False)
                    else:
                        _vault_save_running_checkpoint(session_code, extracted_records, start_num, max(end_num, current_num))
                    last_extract_ts[0] = time.time()
                    last_saved_customer_id = current_str
                    add_log(
                        f"✅ Saved #{len(extracted_records):,}/{target_saved:,} ({current_str}) | "
                        f"Order: {scraped['order_no']} | {scraped['cust_name']} | {scraped['nric']} | {scraped['product']}"
                    )

                    # Step K: Click CLOSE on the Popup and verify closed (with crash auto-recovery)
                    _crashed_on_close = False
                    try:
                        if close_basic_info_popup(page, popup_page, is_sep_win):
                            pass
                        else:
                            add_log("  -> Step K warning: Retried closing popup.")
                    except Exception as _close_exc:
                        if _is_crash_exception(_close_exc) or page_crashed_event.is_set():
                            _crashed_on_close = True
                            _recover_s1_tab_crash(current_num, current_str, _close_exc, already_saved=True)
                        else:
                            add_log(f"  -> Step K warning: popup close error ({str(_close_exc)[:90]})")
                    if not _crashed_on_close:
                        consecutive_tab_crashes = 0

                    # Step L: Update Target=Saved controller & check stop conditions
                    last_completed_num = current_num
                    recheck_cursor = max(recheck_cursor, current_num + 1)
                    stop_sig = ctrl.record_saved(current_num)
                    checked_cnt = ctrl.checked_count
                    _hb_metrics["current"] = checked_cnt
                    _hb_metrics["saved"] = ctrl.saved_count
                    _hb_metrics["current_item"] = current_str
                    update_prog(
                        checked_cnt, target_saved, ctrl.saved_count,
                        skipped_global=ctrl.fleet_skipped, leased_others=leased_by_others,
                        chunk_num=chunk_num, force_recheck=force_recheck,
                        item_duration=(time.time() - item_active_t0),
                        saved_event=True,
                        consecutive_empty=0, dead_zone_limit=dead_zone_limit, end_id_ceiling=end_id_ceiling,
                    )
                    emit_live_progress(
                        range_label, checked_cnt, target_saved, ctrl.saved_count, current_str, session_code,
                        new_id_entry={"customer_id": current_str, "order_no": scraped.get("order_no", ""), "saved": True},
                        force=(stop_sig != ""),
                    )


                    if stop_sig == "target_saved":
                        add_log(f"🎯 Target Saved reached! {ctrl.format_progress_line()} (Last ID: {current_str}).")
                        stop_loop_now = True
                        break
                    if stop_sig == "end_id_ceiling":
                        add_log(f"🏁 End ID ceiling {end_id_ceiling} reached — {ctrl.format_progress_line()}.")
                        stop_loop_now = True
                        break

                    if not sleep_interruptible(0.6):
                        if stall_triggered_event.is_set():
                            _check_watchdog_and_crash(current_str)
                        run_outcome = "paused"
                        stop_loop_now = True
                        break

                if stop_loop_now or ctrl.should_stop():
                    break

                if not relay_leasing_active:
                    pending_chunk_ids = ctrl.next_local_fallback_chunk(S1_CHUNK_SIZE)
                    if not pending_chunk_ids:
                        break
                    continue

                # Chunk finished cleanly: commit confirmed checked IDs + claim next sliding-window chunk!
                pending_chunk_ids = _claim_next_sliding_chunk(commit_prev=True)
                if not pending_chunk_ids:
                    break

            watchdog_stop_event.set()
            try:
                context.close()
                browser.close()
            except Exception:
                pass
    except _SessionKickoutError as ske:
        run_outcome = "error"
        error_trace = f"Session kicked out / expired: {ske}"
        add_log(f"🔐 {error_trace} — releasing remaining unchecked chunk IDs & saving {len(extracted_records)} rows...")
        with state_lock:
            state["status_mode"] = "error"
            state["status_alert"] = f"e-Trust Session Expired at ID {last_current_str} — unchecked IDs released back to pool; saved {len(extracted_records)} rows."
        play_alert_bell("Sosumi")
        bell_already_rung = True
    except _TabCrashError as ce:
        run_outcome = "crashed"
        error_trace = str(ce)
        add_log(f"💥 {ce} Stopping extraction, saving {len(extracted_records)} rows to Excel & ringing alert bell...")
        with state_lock:
            state["status_mode"] = "error"
            state["status_alert"] = f"Tab Crashed (Aw, Snap!) at ID {last_current_str} — saved {len(extracted_records)} rows."
        play_alert_bell("Sosumi")
        bell_already_rung = True
    except _StallTimeoutError as ste:
        run_outcome = "stalled"
        error_trace = str(ste)
        add_log(f"⏱️ {ste}")
        with state_lock:
            state["status_mode"] = "stalled"
            state["status_alert"] = f"Stalled >2m (Auto-Stopped) — saved {len(extracted_records)} rows (Last ID: {last_saved_customer_id or 'None'})."
        play_alert_bell("Glass")
        bell_already_rung = True
    except InterruptedError:
        if stall_triggered_event.is_set():
            run_outcome = "stalled"
            error_trace = (
                f"S1 stalled for >2 minutes (120s) with zero new rows extracted. "
                f"Stopped automatically & saved {len(extracted_records)} rows. "
                f"Last extracted Customer ID: {last_saved_customer_id or 'None'}."
            )
            add_log(f"⏱️ {error_trace}")
            with state_lock:
                state["status_mode"] = "stalled"
                state["status_alert"] = f"Stalled >2m (Auto-Stopped) — saved {len(extracted_records)} rows (Last ID: {last_saved_customer_id or 'None'})."
            play_alert_bell("Glass")
            bell_already_rung = True
        else:
            run_outcome = "paused"
            add_log("Stopped by user.")
    except Exception as e:
        if _is_crash_exception(e) or page_crashed_event.is_set():
            run_outcome = "crashed"
            error_trace = f"Browser tab crashed (Aw, Snap!) at Customer ID {last_current_str}: {e}"
            add_log(f"💥 {error_trace} Saving {len(extracted_records)} rows to Excel & ringing alert bell...")
            with state_lock:
                state["status_mode"] = "error"
                state["status_alert"] = f"Tab Crashed (Aw, Snap!) at ID {last_current_str} — saved {len(extracted_records)} rows."
            play_alert_bell("Sosumi")
            bell_already_rung = True
        else:
            run_outcome = "error"
            error_trace = traceback.format_exc()
            add_log(f"🚨 Error: {e}")
            with state_lock:
                state["status_mode"] = "error"
                state["status_alert"] = f"Error stopped batch — saved {len(extracted_records)} rows."
    finally:
        watchdog_stop_event.set()
        # v2.1.0 Session-Kick / Stop Safety: immediately commit confirmed checked IDs & release any remaining unchecked IDs in active lease!
        if active_lease_id or chunk_confirmed_ids:
            rel_out = _s1_release_chunk_lease(active_lease_id, chunk_confirmed_ids, session_code)
            if isinstance(rel_out, dict) and rel_out.get("ok"):
                add_log(
                    f"🔓 Released remaining chunk lease & committed {len(chunk_confirmed_ids)} confirmed checked ID(s) "
                    f"(Total intervals: {rel_out.get('interval_count', '?')})."
                )
            active_lease_id = ""
            chunk_confirmed_ids = []
        final_batch_num = 0
        _hb_stop_event.set()
        final_date_str = datetime.now().strftime("%Y-%m-%d")
        _batch_entry_payload = None
        _final_actual_start = start_num
        _final_actual_end = end_num
        if extracted_records:
            saved_cids = [int(r["Customer ID"]) for r in extracted_records if str(r.get("Customer ID", "")).isdigit()]
            actual_start_id = min(saved_cids) if saved_cids else start_num
            actual_end_id = max(saved_cids) if saved_cids else max(start_num, last_completed_num)
            _final_actual_start = actual_start_id
            _final_actual_end = actual_end_id
            final_batch_num, excel_filename, final_date_str = _register_global_batch(
                actual_start_id=actual_start_id,
                actual_end_id=actual_end_id,
                saved_count=len(extracted_records),
                temp_filename=temp_excel_filename,
                session_code=session_code,
                saved_ids=[{"customer_id": str(r.get("Customer ID") or ""), "order_no": str(r.get("Order Number") or "")} for r in extracted_records],
            )
            _first_nm = _resolve_first_name()
            _batch_entry_payload = {
                "batch_id": f"B{final_batch_num}::{final_date_str}",
                "date": final_date_str,
                "batch_num": final_batch_num,
                "batch_label": f"Batch{final_batch_num}",
                "first_name": _first_nm,
                "teammate_name": _resolve_teammate_name(DEVICE_ID) or _first_nm,
                "device_id": DEVICE_ID,
                "actual_start_id": actual_start_id,
                "actual_end_id": actual_end_id,
                "saved_count": len(extracted_records),
                "final_filename": excel_filename,
                "session_code": session_code,
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            final_batch_label = f"Batch{final_batch_num}"
            for _r in extracted_records:
                _r["Date"] = final_date_str
                _r["Batch"] = final_batch_label
                _r["Extractor"] = _first_nm
            if _is_owner_laptop():
                os.makedirs(EXTRACTED_EXCEL_DIR, exist_ok=True)
                excel_filepath = os.path.join(EXTRACTED_EXCEL_DIR, excel_filename)
                save_to_excel(
                    extracted_records,
                    excel_filepath,
                    mirror_desktop=False,
                    batch_date=final_date_str,
                    batch_label=final_batch_label,
                    extractor_name=_first_nm,
                )
                _record_ids_to_global_registry(extracted_records, final_batch_num, excel_filename, final_date_str)
                _push_s1_batch_to_master_sheet(extracted_records, final_batch_label, final_date_str, _first_nm, excel_filename)
                if temp_excel_filepath != excel_filepath and os.path.exists(temp_excel_filepath):
                    try:
                        os.remove(temp_excel_filepath)
                    except Exception:
                        pass
                add_log(f"📦 Registered Global Batch #{final_batch_num}: {excel_filename}")
                add_log(f"💾 Saved silently to ETrust_Extracted_Excel/{excel_filename} (auto-open disabled).")
            else:
                vault_id_saved, excel_filepath = _vault_finalize_teammate_batch(
                    excel_filename, extracted_records, final_batch_label, final_date_str, _first_nm, session_code=session_code
                )
                _record_ids_to_global_registry(extracted_records, final_batch_num, excel_filename, final_date_str)
                _push_s1_batch_to_master_sheet(extracted_records, final_batch_label, final_date_str, _first_nm, excel_filename, vault_id=vault_id_saved)
                if os.path.exists(temp_excel_filepath):
                    try:
                        os.remove(temp_excel_filepath)
                    except Exception:
                        pass
                add_log(f"🔒 Secured Global Batch #{final_batch_num} in encrypted vault ({vault_id_saved}) & syncing to Master Sheet + Admin Vault.")
            with state_lock:
                state["latest_records"] = list(extracted_records)
                state["latest_filename"] = excel_filename
        else:
            _vault_cleanup_running_checkpoint(session_code)
            if os.path.exists(temp_excel_filepath):
                try:
                    os.remove(temp_excel_filepath)
                except Exception:
                    pass
        if last_completed_num >= start_num:
            save_history_record(start_num, last_completed_num, len(extracted_records), excel_filename, batch_num=final_batch_num, date_str=final_date_str)
        with state_lock:
            if state["stop_requested"] and run_outcome not in ("error", "crashed", "stalled", "dead_zone"):
                run_outcome = "paused"
            state["is_running"] = False
            state["is_paused"] = False
            state["stop_requested"] = False
            state["current_records"] = []
        rem_ids = flush_pending_recent_ids()
        _fin_out_fn = excel_filename if extracted_records else ""
        if run_outcome == "crashed":
            emit_telemetry(
                "crashed", "Crashed", range_label,
                current=checked_cnt, total=target_saved, saved=len(extracted_records),
                current_item=last_saved_customer_id or last_current_str,
                last_extracted_id=last_saved_customer_id or "None",
                error_trace=error_trace, send_telegram=True,
                session_code=session_code, recent_ids=rem_ids,
                range_start=_final_actual_start, range_end=_final_actual_end,
                batch_num=final_batch_num, output_filename=_fin_out_fn, batch_entry=_batch_entry_payload,
            )
        elif run_outcome == "dead_zone":
            emit_telemetry(
                "dead_zone", "Dead-Zone Stopped", range_label,
                current=checked_cnt, total=target_saved, saved=len(extracted_records),
                current_item=last_saved_customer_id or last_current_str,
                last_extracted_id=last_saved_customer_id or "None",
                error_trace=error_trace, send_telegram=True,
                session_code=session_code, recent_ids=rem_ids,
                range_start=_final_actual_start, range_end=_final_actual_end,
                batch_num=final_batch_num, output_filename=_fin_out_fn, batch_entry=_batch_entry_payload,
            )
        elif run_outcome == "stalled":
            emit_telemetry(
                "stalled", "Stalled", range_label,
                current=checked_cnt, total=target_saved, saved=len(extracted_records),
                current_item=last_saved_customer_id or last_current_str,
                last_extracted_id=last_saved_customer_id or "None",
                error_trace=error_trace, send_telegram=True,
                session_code=session_code, recent_ids=rem_ids,
                range_start=_final_actual_start, range_end=_final_actual_end,
                batch_num=final_batch_num, output_filename=_fin_out_fn, batch_entry=_batch_entry_payload,
            )
        elif run_outcome == "paused":
            emit_telemetry(
                "stopped", "Stopped", range_label,
                current=checked_cnt, total=target_saved, saved=len(extracted_records),
                current_item=last_saved_customer_id or last_current_str,
                last_extracted_id=last_saved_customer_id,
                send_telegram=True, session_code=session_code, recent_ids=rem_ids,
                range_start=_final_actual_start, range_end=_final_actual_end,
                batch_num=final_batch_num, output_filename=_fin_out_fn, batch_entry=_batch_entry_payload,
            )
        elif run_outcome == "error":
            emit_telemetry(
                "error", "Error", range_label,
                current=checked_cnt, total=target_saved, saved=len(extracted_records),
                current_item=last_saved_customer_id or last_current_str,
                last_extracted_id=last_saved_customer_id,
                error_trace=error_trace, send_telegram=True,
                session_code=session_code, recent_ids=rem_ids,
                range_start=_final_actual_start, range_end=_final_actual_end,
                batch_num=final_batch_num, output_filename=_fin_out_fn, batch_entry=_batch_entry_payload,
            )
        else:
            emit_telemetry(
                "completed", "Completed", range_label,
                current=checked_cnt, total=target_saved, saved=len(extracted_records),
                current_item=last_saved_customer_id or last_current_str,
                last_extracted_id=last_saved_customer_id,
                send_telegram=True, session_code=session_code, recent_ids=rem_ids,
                range_start=_final_actual_start, range_end=_final_actual_end,
                batch_num=final_batch_num, output_filename=_fin_out_fn, batch_entry=_batch_entry_payload,
                auto_skip_mode=True,
            )
        if caffeinate_proc:
            try:
                caffeinate_proc.terminate()
            except Exception:
                pass
        if not bell_already_rung:
            play_ding()
        add_log("[System] Ready for next session.")

HTML_PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>E-trust Extractor S1</title>
<link rel="icon" type="image/png" href="/logo.png">
<style>
  :root {
    --bg: #060b16;
    --bg-elevated: rgba(15, 23, 42, 0.62);
    --bg-elevated-hover: rgba(20, 31, 56, 0.76);
    --surface-deep: rgba(7, 12, 24, 0.72);
    --border: rgba(148, 163, 184, 0.14);
    --border-strong: rgba(56, 189, 248, 0.34);
    --text: #f1f5f9;
    --muted: #94a3b8;
    --dim: #64748b;
    --cyan: #06b6d4;
    --sky: #38bdf8;
    --blue: #3b82f6;
    --blue-deep: #2563eb;
    --emerald: #10b981;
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

  /* Ambient glass backdrop glow */
  body::before,
  body::after {
    content: "";
    position: fixed;
    border-radius: 50%;
    pointer-events: none;
    z-index: 0;
    filter: blur(70px);
    opacity: 0.55;
  }
  body::before {
    width: 340px;
    height: 340px;
    top: -120px;
    left: -90px;
    background: radial-gradient(circle, rgba(6, 182, 212, 0.34) 0%, rgba(59, 130, 246, 0.08) 65%, transparent 100%);
  }
  body::after {
    width: 380px;
    height: 380px;
    bottom: -140px;
    right: -110px;
    background: radial-gradient(circle, rgba(59, 130, 246, 0.28) 0%, rgba(6, 182, 212, 0.06) 65%, transparent 100%);
  }

  .app-shell {
    position: relative;
    z-index: 1;
    max-width: 540px;
    margin: 0 auto;
    padding: 16px 16px 24px;
  }

  @keyframes cardEnter {
    0% {
      opacity: 0;
      transform: translateY(16px) scale(0.985);
    }
    100% {
      opacity: 1;
      transform: translateY(0) scale(1);
    }
  }

  @keyframes rowEnter {
    0% {
      opacity: 0;
      transform: translateY(8px);
    }
    100% {
      opacity: 1;
      transform: translateY(0);
    }
  }

  @keyframes shimmerSweep {
    0% { transform: translateX(-120%) skewX(-18deg); }
    100% { transform: translateX(260%) skewX(-18deg); }
  }

  @keyframes pulseRing {
    0% {
      transform: scale(1);
      opacity: 0.75;
    }
    70% {
      transform: scale(2.4);
      opacity: 0;
    }
    100% {
      transform: scale(2.4);
      opacity: 0;
    }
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
  .brand {
    display: flex;
    align-items: center;
    gap: 11px;
  }
  .brand-logo {
    width: 36px;
    height: 36px;
    border-radius: 10px;
    object-fit: cover;
    border: 1px solid rgba(56, 189, 248, 0.45);
    box-shadow: 0 0 16px rgba(6, 182, 212, 0.25);
  }
  .brand-text h1 {
    margin: 0;
    font-size: 16px;
    font-weight: 700;
    letter-spacing: -0.02em;
    background: linear-gradient(135deg, #f8fafc 0%, #bae6fd 55%, #38bdf8 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
  }
  .brand-sub {
    font-size: 10.5px;
    color: var(--muted);
    letter-spacing: 0.02em;
    margin-top: 1px;
  }
  .badge {
    font-size: 11px;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-variant-numeric: tabular-nums;
    padding: 5px 10px;
    border-radius: 999px;
    background: rgba(6, 182, 212, 0.12);
    border: 1px solid rgba(56, 189, 248, 0.3);
    color: #7dd3fc;
    font-weight: 600;
    cursor: pointer;
    transition: transform 0.22s var(--ease-spring), background 0.2s ease, border-color 0.2s ease;
  }
  .badge:hover {
    background: rgba(6, 182, 212, 0.2);
    border-color: rgba(56, 189, 248, 0.55);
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
    border-color: rgba(56, 189, 248, 0.26);
    box-shadow: 0 14px 36px rgba(2, 6, 23, 0.44), 0 0 0 1px rgba(6, 182, 212, 0.08), inset 0 1px 0 rgba(255, 255, 255, 0.08);
  }
  .card-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 10px;
  }
  .card-title {
    font-size: 11px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: var(--muted);
    margin: 0;
  }

  /* License Row */
  .lic-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
  }
  .lic-label {
    font-size: 10.5px;
    text-transform: uppercase;
    letter-spacing: 0.07em;
    color: var(--muted);
    margin-bottom: 3px;
  }
  .status-valid {
    color: #34d399;
    font-weight: 600;
    font-size: 13px;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .status-invalid {
    color: #fb7185;
    font-weight: 600;
    font-size: 13px;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .lic-dot {
    width: 7px;
    height: 7px;
    border-radius: 50%;
    background: currentColor;
    box-shadow: 0 0 10px currentColor;
    flex-shrink: 0;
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
    transition: transform 0.24s var(--ease-spring), box-shadow 0.24s var(--ease-spring), background 0.2s ease, border-color 0.2s ease, opacity 0.2s ease;
    will-change: transform;
  }
  .btn:disabled {
    opacity: 0.45;
    cursor: not-allowed;
    transform: none !important;
  }
  .btn:active:not(:disabled) {
    transform: scale(0.97);
  }
  .btn-primary {
    width: 100%;
    padding: 11px 16px;
    font-size: 13.5px;
    color: #f8fafc;
    background: linear-gradient(135deg, #06b6d4 0%, #2563eb 100%);
    box-shadow: 0 6px 20px rgba(6, 182, 212, 0.28), inset 0 1px 0 rgba(255, 255, 255, 0.22);
  }
  .btn-primary:hover:not(:disabled) {
    transform: translateY(-1.5px);
    background: linear-gradient(135deg, #22d3ee 0%, #3b82f6 100%);
    box-shadow: 0 10px 26px rgba(6, 182, 212, 0.38), inset 0 1px 0 rgba(255, 255, 255, 0.28);
  }
  .btn-stop {
    width: 100%;
    padding: 11px 16px;
    font-size: 13.5px;
    margin-top: 6px;
    color: #fff;
    background: linear-gradient(135deg, #f43f5e 0%, #dc2626 100%);
    box-shadow: 0 6px 20px rgba(244, 63, 94, 0.3), inset 0 1px 0 rgba(255, 255, 255, 0.18);
  }
  .btn-stop:hover:not(:disabled) {
    transform: translateY(-1.5px);
    box-shadow: 0 10px 26px rgba(244, 63, 94, 0.42);
  }
  .btn-outline {
    background: rgba(15, 23, 42, 0.55);
    color: #e2e8f0;
    border: 1px solid var(--border);
    padding: 6px 12px;
    font-size: 11.5px;
    border-radius: var(--radius-sm);
  }
  .btn-outline:hover:not(:disabled) {
    transform: translateY(-1px);
    border-color: var(--border-strong);
    background: rgba(6, 182, 212, 0.12);
    color: #bae6fd;
  }

  /* Suggestion Banner */
  .suggestion-banner {
    background: linear-gradient(135deg, rgba(6, 182, 212, 0.12) 0%, rgba(59, 130, 246, 0.12) 100%);
    border: 1px solid rgba(56, 189, 248, 0.28);
    color: #bae6fd;
    padding: 9px 12px;
    border-radius: var(--radius-md);
    font-size: 12px;
    margin-bottom: 12px;
    cursor: pointer;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    transition: transform 0.24s var(--ease-spring), border-color 0.22s ease, background 0.22s ease;
  }
  .suggestion-banner:hover {
    transform: translateY(-1px);
    border-color: rgba(34, 211, 238, 0.55);
    background: linear-gradient(135deg, rgba(6, 182, 212, 0.18) 0%, rgba(59, 130, 246, 0.18) 100%);
  }
  .suggestion-banner:active { transform: scale(0.985); }
  .suggestion-pill {
    font-size: 10px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    padding: 3px 7px;
    border-radius: 999px;
    background: rgba(56, 189, 248, 0.18);
    color: #7dd3fc;
    white-space: nowrap;
  }

  /* Form Inputs */
  .form-grid {
    display: grid;
    grid-template-columns: 1.35fr 1fr;
    gap: 10px;
    margin-bottom: 12px;
  }
  .form-group label {
    display: block;
    font-size: 11px;
    color: var(--muted);
    margin-bottom: 5px;
    font-weight: 600;
    letter-spacing: 0.02em;
  }
  .form-control {
    width: 100%;
    padding: 9px 11px;
    border-radius: var(--radius-sm);
    border: 1px solid var(--border);
    background: var(--surface-deep);
    color: var(--text);
    font-size: 13px;
    font-variant-numeric: tabular-nums;
    outline: none;
    transition: border-color 0.22s ease, box-shadow 0.22s ease, background 0.22s ease;
  }
  .form-control:focus {
    border-color: rgba(34, 211, 238, 0.72);
    background: rgba(9, 15, 30, 0.92);
    box-shadow: 0 0 0 3px rgba(6, 182, 212, 0.16);
  }
  .form-control::placeholder { color: var(--dim); }

  /* Live Status Pill (Idle, Extracting, Paused, Completed) */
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
  .live-dot {
    position: relative;
    width: 8px;
    height: 8px;
    border-radius: 50%;
    flex-shrink: 0;
  }
  .live-dot::after {
    content: "";
    position: absolute;
    inset: 0;
    border-radius: 50%;
    background: currentColor;
    opacity: 0;
    will-change: transform, opacity;
  }
  .status-pill.state-idle {
    color: #94a3b8;
    border-color: rgba(148, 163, 184, 0.22);
    background: rgba(148, 163, 184, 0.08);
  }
  .status-pill.state-idle .live-dot { background: #94a3b8; color: #94a3b8; }

  .status-pill.state-extracting {
    color: #38bdf8;
    border-color: rgba(56, 189, 248, 0.42);
    background: rgba(6, 182, 212, 0.14);
  }
  .status-pill.state-extracting .live-dot {
    background: #22d3ee;
    color: #22d3ee;
    box-shadow: 0 0 10px rgba(34, 211, 238, 0.75);
  }
  .status-pill.state-extracting .live-dot::after {
    animation: pulseRing 1.6s var(--ease-spring) infinite;
  }

  .status-pill.state-paused {
    color: #fbbf24;
    border-color: rgba(245, 158, 11, 0.42);
    background: rgba(245, 158, 11, 0.13);
  }
  .status-pill.state-paused .live-dot {
    background: #f59e0b;
    color: #f59e0b;
    box-shadow: 0 0 10px rgba(245, 158, 11, 0.65);
  }
  .status-pill.state-paused .live-dot::after {
    animation: pulseRing 2.1s var(--ease-spring) infinite;
  }

  .status-pill.state-completed {
    color: #34d399;
    border-color: rgba(16, 185, 129, 0.42);
    background: rgba(16, 185, 129, 0.13);
  }
  .status-pill.state-completed .live-dot {
    background: #10b981;
    color: #10b981;
    box-shadow: 0 0 10px rgba(16, 185, 129, 0.75);
  }
  .status-pill.state-error {
    color: #fda4af;
    border-color: rgba(244, 63, 94, 0.5);
    background: rgba(244, 63, 94, 0.16);
  }
  .status-pill.state-error .live-dot {
    background: #f43f5e;
    color: #f43f5e;
    box-shadow: 0 0 10px rgba(244, 63, 94, 0.8);
  }
  .status-pill.state-stalled {
    color: #fdba74;
    border-color: rgba(249, 115, 22, 0.5);
    background: rgba(249, 115, 22, 0.16);
  }
  .status-pill.state-stalled .live-dot {
    background: #f97316;
    color: #f97316;
    box-shadow: 0 0 10px rgba(249, 115, 22, 0.8);
  }
  .totals-strip {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 8px;
    margin-bottom: 12px;
  }
  .total-chip {
    background: rgba(15, 23, 42, 0.56);
    border: 1px solid rgba(56, 189, 248, 0.22);
    border-radius: 11px;
    padding: 8px 10px;
  }
  .total-chip.warn-chip { border-color: rgba(249, 115, 22, 0.36); background: rgba(249, 115, 22, 0.09); }
  .total-k { font-size: 9.5px; text-transform: uppercase; letter-spacing: 0.06em; color: var(--dim); margin-bottom: 2px; }
  .total-v { font-size: 14px; font-weight: 800; color: #e2e8f0; font-variant-numeric: tabular-nums; }
  .total-v.cyan { color: #38bdf8; }
  .total-v.amber { color: #fb923c; }
  .btn-sheets {
    width: 100%;
    margin-top: 8px;
    background: linear-gradient(135deg, rgba(16, 185, 129, 0.22), rgba(6, 182, 212, 0.22));
    border: 1px solid rgba(52, 211, 153, 0.42);
    color: #a7f3d0;
    font-weight: 700;
  }
  .btn-sheets:hover { filter: brightness(1.12); transform: translateY(-1px); }
  .btn-sheets.copied { background: rgba(16, 185, 129, 0.35); color: #ecfdf5; border-color: #34d399; }
  .ebadge {
    display: inline-block;
    font-size: 10px;
    font-weight: 700;
    padding: 2px 7px;
    border-radius: 999px;
    margin-left: 5px;
    vertical-align: middle;
  }
  .eb-unenriched { background: rgba(249, 115, 22, 0.16); color: #fdba74; border: 1px solid rgba(249, 115, 22, 0.4); }
  .eb-partial { background: rgba(234, 179, 8, 0.16); color: #fde047; border: 1px solid rgba(234, 179, 8, 0.4); }
  .eb-enriched { background: rgba(16, 185, 129, 0.16); color: #6ee7b7; border: 1px solid rgba(16, 185, 129, 0.4); }
  .hist-actions { display: flex; align-items: center; gap: 5px; flex-shrink: 0; }

  /* Metrics & GPU-Accelerated Gradient Progress Bar */
  .metrics-row {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 8px;
    margin-bottom: 10px;
  }
  .metric-box {
    background: var(--surface-deep);
    border: 1px solid rgba(148, 163, 184, 0.1);
    border-radius: var(--radius-sm);
    padding: 8px 10px;
  }
  .metric-k {
    font-size: 10px;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: var(--dim);
    margin-bottom: 2px;
  }
  .metric-v {
    font-size: 14px;
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    color: var(--text);
  }
  .metric-v.accent { color: #38bdf8; }
  .metric-v.good { color: #34d399; }

  .progress-meta {
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 11.5px;
    color: var(--muted);
    margin-bottom: 6px;
    font-variant-numeric: tabular-nums;
  }
  .progress-pct {
    color: #7dd3fc;
    font-weight: 700;
  }
  .progress-track {
    position: relative;
    width: 100%;
    height: 11px;
    border-radius: 999px;
    background: rgba(7, 12, 24, 0.85);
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
    background: linear-gradient(90deg, #06b6d4 0%, #38bdf8 48%, #3b82f6 78%, #10b981 100%);
    box-shadow: 0 0 18px rgba(6, 182, 212, 0.55);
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
  .progress-track.active .progress-fill::after {
    animation-play-state: running;
  }

  /* Activity Log */
  .log-box {
    background: var(--surface-deep);
    border: 1px solid rgba(148, 163, 184, 0.12);
    border-radius: var(--radius-md);
    height: 146px;
    overflow-y: auto;
    padding: 9px 10px;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 11px;
    line-height: 1.5;
    color: #cbd5e1;
    user-select: text;
    scroll-behavior: smooth;
  }
  .log-line {
    padding: 1.5px 0;
    word-break: break-word;
    animation: rowEnter 0.28s var(--ease-spring) both;
  }
  .log-line.ok { color: #6ee7b7; }
  .log-line.warn { color: #fcd34d; }
  .log-line.sys { color: #7dd3fc; }

  /* History List */
  .history-list {
    max-height: 152px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .history-item {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 9px 11px;
    border-radius: var(--radius-sm);
    background: var(--surface-deep);
    border: 1px solid rgba(148, 163, 184, 0.11);
    font-size: 12px;
    transition: transform 0.24s var(--ease-spring), border-color 0.22s ease, background 0.22s ease;
    animation: rowEnter 0.42s var(--ease-spring) both;
    animation-delay: calc(var(--row-i, 0) * 35ms);
  }
  .history-item:hover {
    transform: translateY(-1.5px);
    border-color: rgba(56, 189, 248, 0.34);
    background: rgba(15, 23, 42, 0.86);
  }
  .history-range {
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    color: var(--text);
  }
  .history-sub {
    font-size: 11px;
    color: var(--muted);
    margin-top: 2px;
    font-variant-numeric: tabular-nums;
  }
  .link-btn {
    color: #38bdf8;
    background: rgba(6, 182, 212, 0.12);
    border: 1px solid rgba(56, 189, 248, 0.28);
    padding: 5px 10px;
    border-radius: 7px;
    text-decoration: none;
    font-size: 11px;
    font-weight: 600;
    cursor: pointer;
    transition: transform 0.22s var(--ease-spring), background 0.2s ease, border-color 0.2s ease;
  }
  .link-btn:hover {
    background: rgba(6, 182, 212, 0.22);
    border-color: rgba(34, 211, 238, 0.55);
    transform: translateY(-1px);
  }
  .link-btn:active { transform: scale(0.97); }

  /* Scrollbars */
  ::-webkit-scrollbar { width: 6px; height: 6px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: rgba(148, 163, 184, 0.22); border-radius: 999px; }
  ::-webkit-scrollbar-thumb:hover { background: rgba(56, 189, 248, 0.42); }

  /* Smooth Modal & Lock-Screen Transitions */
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
  .modal-backdrop.open {
    opacity: 1;
    visibility: visible;
    pointer-events: auto;
  }
  .modal {
    width: 100%;
    max-width: 400px;
    padding: 20px;
    border-radius: 16px;
    background: rgba(15, 23, 42, 0.88);
    backdrop-filter: blur(24px);
    -webkit-backdrop-filter: blur(24px);
    border: 1px solid rgba(56, 189, 248, 0.28);
    box-shadow: 0 24px 60px rgba(0, 0, 0, 0.6), inset 0 1px 0 rgba(255, 255, 255, 0.08);
    transform: translateY(18px) scale(0.95);
    opacity: 0;
    transition: transform 0.4s var(--ease-spring), opacity 0.32s var(--ease-spring);
    will-change: transform, opacity;
  }
  .modal-backdrop.open .modal {
    transform: translateY(0) scale(1);
    opacity: 1;
  }
  .modal-title {
    font-size: 15px;
    font-weight: 700;
    color: var(--text);
    margin: 0 0 6px 0;
  }
  .modal-desc {
    font-size: 12px;
    color: var(--muted);
    margin: 0 0 12px 0;
    line-height: 1.45;
  }
  .modal-code-badge {
    display: inline-block;
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    color: #7dd3fc;
    background: rgba(6, 182, 212, 0.14);
    border: 1px solid rgba(56, 189, 248, 0.3);
    padding: 2px 7px;
    border-radius: 6px;
    font-weight: 700;
  }
  .modal-actions {
    display: flex;
    gap: 8px;
    justify-content: flex-end;
    margin-top: 12px;
  }

  /* Toast Notifications */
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
    background: rgba(15, 23, 42, 0.9);
    backdrop-filter: blur(18px);
    -webkit-backdrop-filter: blur(18px);
    border: 1px solid rgba(56, 189, 248, 0.32);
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
  .toast.show {
    transform: translateX(0) scale(1);
    opacity: 1;
  }
  .toast.hide {
    transform: translateX(20px) scale(0.95);
    opacity: 0;
  }
  .toast-dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    flex-shrink: 0;
    background: var(--sky);
    box-shadow: 0 0 10px var(--sky);
  }
  .toast.toast-success { border-color: rgba(16, 185, 129, 0.42); }
  .toast.toast-success .toast-dot { background: var(--emerald); box-shadow: 0 0 10px var(--emerald); }
  .toast.toast-warn { border-color: rgba(245, 158, 11, 0.42); }
  .toast.toast-warn .toast-dot { background: var(--amber); box-shadow: 0 0 10px var(--amber); }
  .toast.toast-error { border-color: rgba(244, 63, 94, 0.45); }
  .toast.toast-error .toast-dot { background: var(--rose); box-shadow: 0 0 10px var(--rose); }
  .toast-bar {
    position: absolute;
    left: 0;
    right: 0;
    bottom: 0;
    height: 2px;
    background: linear-gradient(90deg, #06b6d4, #3b82f6);
    transform-origin: left center;
    animation: toastProgress var(--ttl, 3200ms) linear forwards;
  }
  .toast.toast-success .toast-bar { background: linear-gradient(90deg, #10b981, #34d399); }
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
    color: #bae6fd;
    background: rgba(6, 182, 212, 0.14);
    border: 1px solid rgba(34, 211, 238, 0.34);
    border-radius: 999px;
    padding: 5px 10px;
    cursor: pointer;
    white-space: nowrap;
    transition: transform 0.22s var(--ease-spring), background 0.2s ease, border-color 0.2s ease, color 0.2s ease;
  }
  .btn-copy-id:hover {
    transform: translateY(-1px);
    background: rgba(6, 182, 212, 0.26);
    border-color: rgba(34, 211, 238, 0.65);
    color: #f0f9ff;
  }
  .btn-copy-id:active { transform: scale(0.95); }
  .btn-copy-id.copied {
    background: rgba(16, 185, 129, 0.22);
    border-color: rgba(52, 211, 153, 0.65);
    color: #a7f3d0;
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
    border-color: rgba(34, 211, 238, 0.34);
    color: #7dd3fc;
  }
  .btn-update:hover:not(:disabled) {
    border-color: rgba(34, 211, 238, 0.68);
    background: rgba(6, 182, 212, 0.16);
    color: #e0f2fe;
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
    background: rgba(6, 182, 212, 0.16);
    border: 1px solid rgba(34, 211, 238, 0.42);
    color: #7dd3fc;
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
      <img src="/logo.png" class="brand-logo" alt="S1 Logo">
      <div class="brand-text">
        <h1>E-trust Extractor S1</h1>
        <div class="brand-sub">HS Basic Info Automation Suite</div>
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
        <div id="licStatusText" class="status-valid"><span class="lic-dot"></span><span>Checking...</span></div>
      </div>
      <div class="lic-actions">
        <span class="ver-pill" id="appVersionBadge">v1.0.0</span>
        <button class="btn btn-outline btn-update" id="checkUpdateBtn" onclick="checkForUpdate()">Check for Update</button>
        <button class="btn btn-outline" onclick="openCodeModal()">Change Key</button>
      </div>
    </div>
  </section>

  <section class="card stagger" id="chromiumSetupCard" style="--i:1.5; display:none; border-color:rgba(34,211,238,0.42); background:rgba(8,30,52,0.72);">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:8px;">
      <div style="font-size:12px;font-weight:700;color:#7dd3fc;">⚙️ First-Time Browser Engine Setup</div>
      <span id="chromiumPctBadge" style="font-family:ui-monospace,monospace;font-size:11px;font-weight:700;color:#e0f2fe;">0%</span>
    </div>
    <div id="chromiumMsgText" style="font-size:11.5px;color:#cbd5e1;margin-bottom:8px;">Downloading Playwright Chromium automatically (zero Terminal needed)...</div>
    <div style="width:100%;height:7px;background:rgba(15,23,42,0.85);border-radius:999px;overflow:hidden;border:1px solid rgba(56,189,248,0.22);">
      <div id="chromiumProgFill" style="height:100%;width:5%;background:linear-gradient(90deg,#06b6d4,#38bdf8);transition:width 0.35s ease;"></div>
    </div>
    <div id="chromiumErrRow" style="display:none;margin-top:8px;align-items:center;justify-content:space-between;gap:8px;">
      <span id="chromiumErrText" style="font-size:11px;color:#fda4af;"></span>
      <button class="btn btn-outline" style="padding:4px 10px;font-size:11px;" onclick="retryChromiumSetup()">Retry Download</button>
    </div>
  </section>

  <section class="card stagger" style="--i:2">
    <div class="card-head">
      <div class="card-title">Extraction Session</div>
    </div>
    <div class="totals-strip">
      <div class="total-chip">
        <div class="total-k">Today's Total</div>
        <div class="total-v cyan"><span id="tToday">0</span> rows</div>
      </div>
      <div class="total-chip">
        <div class="total-k">Yesterday</div>
        <div class="total-v"><span id="tYest">0</span> rows</div>
      </div>
      <div class="total-chip warn-chip">
        <div class="total-k">Unenriched Balance</div>
        <div class="total-v amber"><span id="tUnenriched">0</span> left</div>
      </div>
    </div>
    <div id="suggestionBox" class="suggestion-banner" onclick="applySuggestion()">
      <span id="suggestionText">Loading last session...</span>
      <span class="suggestion-pill">Auto-Fill</span>
    </div>
    <div class="form-grid">
      <div class="form-group">
        <label for="startNumInput">Starting Customer ID</label>
        <input type="number" id="startNumInput" class="form-control" placeholder="e.g. 4170647">
      </div>
      <div class="form-group">
        <label for="recordCountInput">Target Saved</label>
        <input type="number" id="recordCountInput" class="form-control" value="1000" min="1" max="50000">
        <div style="font-size:10.5px;color:var(--dim);margin-top:4px;line-height:1.3;">Keeps checking until this many valid records are saved</div>
      </div>
    </div>
    <div class="form-group" style="margin-top:2px;margin-bottom:8px;">
      <label for="endIdCeilingInput" style="display:flex;justify-content:space-between;align-items:center;">
        <span>End ID Ceiling <span style="color:var(--dim);font-weight:400;">(Optional)</span></span>
        <span style="font-size:10px;color:var(--dim);font-weight:400;">Dead-zone stop: 2,000 empty</span>
      </label>
      <input type="number" id="endIdCeilingInput" class="form-control" placeholder="Leave blank for open-ended Target Saved">
    </div>
    <label style="display:flex;align-items:center;gap:8px;margin:2px 0 10px 2px;font-size:11.5px;color:var(--muted);cursor:pointer;user-select:none;">
      <input type="checkbox" id="forceRecheckToggle" style="width:15px;height:15px;accent-color:#38bdf8;cursor:pointer;">
      <span>🔄 <strong>Force Re-check</strong> <span style="color:var(--dim);">(re-scan IDs already in Global Checked Memory)</span></span>
    </label>
    <button id="startBtn" class="btn btn-primary" onclick="startExtraction()">Start Extraction</button>
    <button id="stopBtn" class="btn btn-stop" style="display:none;" onclick="stopExtraction()">Stop Extraction &amp; Save Excel</button>
    <button id="copyGSheetsBtn" class="btn btn-sheets" onclick="copyForGoogleSheets('', this)">📋 Copy Rows (No Header)</button>
    <div id="dupSummaryBanner" style="display:none;margin-top:10px;background:rgba(245,158,11,0.12);border:1px solid rgba(251,191,36,0.42);border-radius:12px;padding:10px 12px;font-size:12px;line-height:1.45;color:#fde68a;"></div>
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
        <div class="metric-k">Saved</div>
        <div class="metric-v good"><span id="mSaved">0</span> <span style="font-size:11px;color:var(--dim);font-weight:500;">/ <span id="mTotal">0</span></span></div>
      </div>
      <div class="metric-box">
        <div class="metric-k">Checked</div>
        <div class="metric-v" id="mChecked">0</div>
      </div>
      <div class="metric-box">
        <div class="metric-k">ETA</div>
        <div class="metric-v accent" id="mEta">--:--</div>
      </div>
    </div>

    <div class="progress-meta">
      <span id="pText">Ready to extract</span>
      <span class="progress-pct"><span id="mPct">0.0</span>%</span>
    </div>
    <div id="checkedMemStrip" style="display:none;margin-bottom:6px;font-size:11px;color:#7dd3fc;"></div>
    <div class="progress-track" id="pTrack">
      <div class="progress-fill" id="pBar"></div>
    </div>

    <div class="log-box" id="logBox"></div>
  </section>

  <section class="card stagger" style="--i:4">
    <div class="card-head">
      <div class="card-title">Past Sessions &amp; Excel Exports</div>
      <span id="histCount" style="font-size:11px;color:var(--dim);font-variant-numeric:tabular-nums;">0 sessions</span>
    </div>
    <div id="historyBox" class="history-list"></div>
  </section>
</div>

<!-- License Update Modal -->
<div id="codeModal" class="modal-backdrop" onclick="if(event.target===this) closeCodeModal()">
  <div class="modal">
    <h2 class="modal-title">Activate / Update License Key</h2>
    <p class="modal-desc">Device ID: <span id="modalDevId" class="modal-code-badge">...</span><button class="btn-copy-id btn-copy-inline" onclick="copyDeviceId(this)">Copy Device ID</button><br>Paste your S1 offline license key issued by Admin Key Generator (1–30 days).</p>
    <input type="text" id="newCodeInput" class="form-control" placeholder="ET-S1-XXXXXXXX-30D-YYYYMMDD-XXXXXXXX" style="font-family:ui-monospace,SFMono-Regular,Menlo,monospace;font-size:12px;">
    <div id="modalFeedback" style="font-size:12px;margin-top:8px;min-height:16px;"></div>
    <div class="modal-actions">
      <button class="btn btn-outline" onclick="closeCodeModal()">Cancel</button>
      <button class="btn btn-primary" style="width:auto;padding:8px 16px;font-size:12.5px;" onclick="saveNewCode()">Verify &amp; Save</button>
    </div>
  </div>
</div>

<!-- Smooth Lock-Screen Overlay (shown automatically if unlicensed) -->
<div id="lockOverlay" class="modal-backdrop">
  <div class="modal">
    <h2 class="modal-title">License Required — S1 Locked</h2>
    <p class="modal-desc">Send your Device ID <span id="lockDevId" class="modal-code-badge">...</span><button class="btn-copy-id btn-copy-inline" onclick="copyDeviceId(this)">Copy Device ID</button> to the admin to receive an active 1–30 day S1 key.</p>
    <input type="text" id="lockCodeInput" class="form-control" placeholder="ET-S1-XXXXXXXX-30D-YYYYMMDD-XXXXXXXX" style="font-family:ui-monospace,SFMono-Regular,Menlo,monospace;font-size:12px;">
    <div id="lockFeedback" style="font-size:12px;margin-top:8px;min-height:16px;color:#fb7185;"></div>
    <div class="modal-actions">
      <button class="btn btn-outline" onclick="copyDeviceId(this)">Copy Device ID</button>
      <button class="btn btn-primary" style="width:auto;padding:8px 16px;font-size:12.5px;" onclick="activateFromLock()">Unlock S1</button>
    </div>
  </div>
</div>

<!-- 1-Click Auto-Updater Modal -->
<div id="updateModal" class="modal-backdrop" onclick="if(event.target===this) closeUpdateModal()">
  <div class="modal">
    <h2 class="modal-title">Software Update Available</h2>
    <p class="modal-desc" id="updateModalDesc">A new version of E-trust Extractor S1 is ready to install. Your license, telemetry config, and Excel exports will be preserved.</p>
    <div id="updateNotesBox" class="update-notes" style="display:none;"></div>
    <div id="updateFeedback" style="font-size:12px;margin-top:8px;min-height:16px;"></div>
    <div class="modal-actions">
      <button class="btn btn-outline" onclick="closeUpdateModal()">Later</button>
      <button class="btn btn-primary" id="applyUpdateBtn" style="width:auto;padding:8px 16px;font-size:12.5px;" onclick="applyPendingUpdate()">Download &amp; Restart</button>
    </div>
  </div>
</div>

<script>
let lastId = 0;
let currentDeviceId = '';
let userEditedInput = false;
let renderedLogCount = 0;
let lastHistorySig = '';
let lastStatusKey = '';
const counterState = { checked: 0, total: 0, saved: 0, pct: 0 };
const counterRaf = {};

document.getElementById('startNumInput').addEventListener('input', () => { userEditedInput = true; });
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') closeCodeModal();
});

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

function animateCounter(key, elId, target, decimals = 0) {
  const el = document.getElementById(elId);
  if (!el) return;
  const from = counterState[key] ?? 0;
  const to = Number(target) || 0;
  if (Math.abs(to - from) < 0.001) {
    el.textContent = decimals ? to.toFixed(decimals) : String(Math.round(to));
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
    el.textContent = decimals ? val.toFixed(decimals) : String(Math.round(val));
    if (t < 1) {
      counterRaf[key] = requestAnimationFrame(step);
    } else {
      counterState[key] = to;
      el.textContent = decimals ? to.toFixed(decimals) : String(Math.round(to));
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
    mode = 'extracting';
    text = 'Extracting';
  } else if (data.status_mode === 'error') {
    mode = 'error';
    text = 'Tab Crashed';
  } else if (data.status_mode === 'dead_zone') {
    mode = 'stalled';
    text = 'Dead-Zone Stop';
  } else if (data.status_mode === 'stalled') {
    mode = 'stalled';
    text = 'Stalled (Stopped)';
  } else if (p.total > 0 && ((p.target_mode === 'saved' ? (p.saved || 0) : (p.current || 0)) >= p.total)) {
    mode = 'completed';
    text = 'Completed';
  } else if (p.total > 0 && ((p.saved || 0) > 0 || (p.current || 0) > 0)) {
    mode = 'paused';
    text = 'Paused';
  }

  pill.className = `status-pill state-${mode}`;
  label.textContent = text;
  track.classList.toggle('active', mode === 'extracting');

  if (lastStatusKey === 'extracting' && mode === 'completed') {
    showToast('Target Saved reached! Excel saved.', 'success', 4000);
  } else if (lastStatusKey === 'extracting' && data.status_mode === 'dead_zone') {
    showToast(data.status_alert || 'Stopped: Dead-zone limit reached — 2,000 consecutive empty checks.', 'warn', 6000);
  } else if (lastStatusKey === 'extracting' && mode === 'error') {
    showToast(data.status_alert || 'Browser tab crashed! Partial Excel saved.', 'error', 5500);
  } else if (lastStatusKey === 'extracting' && mode === 'stalled') {
    showToast(data.status_alert || 'Stalled >2 min — auto-stopped & saved partial Excel.', 'warn', 5500);
  }
  lastStatusKey = mode;
}

function updateSuggestionBanner(autoFill = false) {
  const txt = document.getElementById('suggestionText');
  const input = document.getElementById('startNumInput');
  if (lastId > 0) {
    const nextId = lastId + 1;
    txt.innerHTML = `Last ended at <b>${lastId}</b> &middot; Next suggested: <b>${nextId}</b>`;
    if (autoFill && !userEditedInput) input.value = nextId;
  } else {
    txt.textContent = 'No previous session recorded yet.';
  }
}

function applySuggestion() {
  const input = document.getElementById('startNumInput');
  if (lastId > 0) {
    input.value = lastId + 1;
    userEditedInput = true;
    showToast(`Filled Starting ID: ${lastId + 1}`, 'info', 2200);
  } else {
    showToast('No previous session ID available yet.', 'warn', 2400);
  }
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
    fb.style.color = '#7dd3fc';
    fb.textContent = 'Downloading & verifying new S1 engine...';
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
      if (fb) { fb.style.color = '#34d399'; fb.textContent = out.message || 'Updated! Restarting S1...'; }
      showToast(out.message || 'Update installed — restarting S1...', 'success', 4000);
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

function classifyLog(line) {
  if (line.includes('✅')) return 'ok';
  if (line.includes('💥') || line.includes('🚨') || line.toLowerCase().includes('crashed')) return 'warn';
  if (line.includes('⚠️') || line.includes('⏱️') || line.toLowerCase().includes('warning') || line.toLowerCase().includes('stopped') || line.toLowerCase().includes('stalled')) return 'warn';
  if (line.includes('[System]')) return 'sys';
  return '';
}

function syncLogs(logs) {
  const logBox = document.getElementById('logBox');
  const list = Array.isArray(logs) ? logs : [];
  const wasAtBottom = (logBox.scrollHeight - logBox.scrollTop - logBox.clientHeight) < 34;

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

async function copyForGoogleSheets(filename = '', btnEl = null) {
  try {
    const q = filename ? ('?file=' + encodeURIComponent(filename)) : '';
    const res = await fetch('/api/copy_gsheets' + q);
    const out = await res.json();
    if (!res.ok || !out.ok) {
      showToast(out.error || 'No extracted rows available to copy yet.', 'warn', 2800);
      return;
    }
    let copied = false;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(out.tsv);
        copied = true;
      }
    } catch (e) {}
    if (!copied) {
      try {
        const ta = document.createElement('textarea');
        ta.value = out.tsv;
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        copied = document.execCommand('copy');
        ta.remove();
      } catch (e2) {}
    }
    if (copied) {
      showToast(`Copied ${out.count} rows for Google Sheets (${out.filename || 'Latest'}) ✓`, 'success', 3200);
      if (btnEl) {
        const orig = btnEl.dataset.origLabel || btnEl.textContent;
        btnEl.dataset.origLabel = orig;
        btnEl.textContent = `Copied ${out.count} ✓`;
        btnEl.classList.add('copied');
        clearTimeout(btnEl._copyT);
        btnEl._copyT = setTimeout(() => {
          btnEl.textContent = orig;
          btnEl.classList.remove('copied');
        }, 1800);
      }
    } else {
      showToast('Clipboard blocked by browser.', 'error', 2800);
    }
  } catch (e) {
    showToast('Could not copy rows for Google Sheets.', 'error', 2800);
  }
}

let isOwnerLaptop = true;

async function requestVaultUnlock(vaultId, btnEl) {
  if (!vaultId) return;
  if (btnEl) { btnEl.disabled = true; btnEl.textContent = 'Requesting...'; }
  try {
    const res = await fetch('/api/vault/request_unlock', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({vault_id: vaultId}),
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

function renderHistory(hist, vaultBatches) {
  const box = document.getElementById('historyBox');
  const countEl = document.getElementById('histCount');
  if (!isOwnerLaptop) {
    const vlist = Array.isArray(vaultBatches) ? vaultBatches : [];
    countEl.textContent = `${vlist.length} vault batch${vlist.length === 1 ? '' : 'es'}`;
    const sig = 'V:' + JSON.stringify(vlist);
    if (sig === lastHistorySig) return;
    lastHistorySig = sig;
    if (!vlist.length) {
      box.innerHTML = '<div style="color:var(--muted);font-size:12px;padding:6px 2px;">🔒 Teammate Vault Mode — completed batches sync directly to Master Sheet &amp; Admin Vault.</div>';
      return;
    }
    box.innerHTML = vlist.map((v, idx) => {
      const ust = String(v.unlock_status || 'locked').toLowerCase();
      let btnHtml = `<button class="link-btn" onclick="requestVaultUnlock('${escapeHtml(v.vault_id)}', this)">🔒 Request Access</button>`;
      if (ust === 'pending') {
        btnHtml = `<span class="ebadge eb-partial">⏳ Pending Approval</span>`;
      } else if (ust === 'approved') {
        btnHtml = `<a class="link-btn" style="text-decoration:none;border-color:rgba(16,185,129,0.5);color:#6ee7b7;" href="/api/vault/download_unlocked?vault_id=${encodeURIComponent(v.vault_id)}" target="_blank">✅ Download Excel</a>`;
      } else if (ust === 'denied') {
        btnHtml = `<button class="link-btn" onclick="requestVaultUnlock('${escapeHtml(v.vault_id)}', this)">❌ Denied · Request Again</button>`;
      }
      const syncTag = v.gsheet_synced ? '☁️ Synced' : '⏳ Syncing...';
      return `
        <div class="history-item" style="--row-i:${Math.min(idx, 10)}">
          <div style="min-width:0;">
            <div class="history-range" style="word-break:break-all;">🔒 ${escapeHtml(v.filename)}</div>
            <div class="history-sub">${escapeHtml(v.created_at || v.date || '')} &bull; ${v.row_count || 0} rows &bull; ${syncTag}</div>
          </div>
          <div class="hist-actions">${btnHtml}</div>
        </div>
      `;
    }).join('');
    return;
  }
  const list = Array.isArray(hist) ? hist : [];
  countEl.textContent = `${list.length} session${list.length === 1 ? '' : 's'}`;

  const sig = JSON.stringify(list);
  if (sig === lastHistorySig) return;
  lastHistorySig = sig;

  if (!list.length) {
    box.innerHTML = '<div style="color:var(--muted);font-size:12px;padding:6px 2px;">No past sessions yet.</div>';
    return;
  }
  box.innerHTML = list.map((item, idx) => {
    const st = String(item.enrich_status || 'UNENRICHED').toUpperCase();
    const bCls = st === 'ENRICHED' ? 'eb-enriched' : (st === 'PARTIAL' ? 'eb-partial' : 'eb-unenriched');
    const badgeHtml = item.filename
      ? `<span class="ebadge ${bCls}">${escapeHtml(item.enrich_badge || '🟠 UNENRICHED')}</span>`
      : '';
    const titleLine = item.filename
      ? `${escapeHtml(item.filename)}`
      : `${item.start_id} &rarr; ${item.end_id}`;
    const actionBtns = item.filename
      ? `<div class="hist-actions">
           <button class="link-btn" onclick="copyForGoogleSheets('${escapeHtml(item.filename)}', this)" title="Copy headerless TSV for Google Sheets">📋 Copy</button>
           <button class="link-btn" onclick="openExcel('${encodeURIComponent(item.filename)}')">Open</button>
         </div>`
      : '<span style="color:var(--dim);font-size:11px;">0 saved</span>';
    return `
      <div class="history-item" style="--row-i:${Math.min(idx, 10)}">
        <div style="min-width:0;">
          <div class="history-range" style="word-break:break-all;">${titleLine}${badgeHtml}</div>
          <div class="history-sub">${escapeHtml(item.timestamp)} &bull; ${item.start_id} &rarr; ${item.end_id} &bull; ${item.records_found} saved</div>
        </div>
        ${actionBtns}
      </div>
    `;
  }).join('');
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

    lastId = data.last_id || 0;
    if (data.totals) {
      const tEl1 = document.getElementById('tToday');
      const tEl2 = document.getElementById('tYest');
      const tEl3 = document.getElementById('tUnenriched');
      if (tEl1) tEl1.textContent = String(data.totals.today_total || 0);
      if (tEl2) tEl2.textContent = String(data.totals.yesterday_total || 0);
      if (tEl3) tEl3.textContent = String(data.totals.unenriched_balance || 0);
    }
    if (data.progress) {
      const p = data.progress;
      const savedN = Number(p.saved || 0);
      const tgtN = Number(p.target_saved || p.total || 0);
      const chkN = Number(p.checked != null ? p.checked : (p.current || 0));
      const skG = Number(p.fleet_skipped != null ? p.fleet_skipped : (p.skipped_global_checked || 0));
      const pctN = Number(p.percent || 0);
      animateCounter('checked', 'mChecked', chkN, 0);
      animateCounter('total', 'mTotal', tgtN, 0);
      animateCounter('saved', 'mSaved', savedN, 0);
      animateCounter('pct', 'mPct', pctN, 1);
      document.getElementById('mEta').textContent = p.eta || '--:--';
      const fmtN = (n) => Number(n || 0).toLocaleString();
      document.getElementById('pText').textContent = (!data.is_running && data.status_alert)
        ? data.status_alert
        : (tgtN > 0
            ? `Saved: ${fmtN(savedN)} / ${fmtN(tgtN)} (${pctN.toFixed(1)}%) | Checked: ${fmtN(chkN)} | Fleet Skipped: ${fmtN(skG)}`
            : 'Ready to extract');
      const cmEl = document.getElementById('checkedMemStrip');
      if (cmEl) {
        const leO = Number(p.leased_by_others || 0);
        const chN = Number(p.chunk_num || 0);
        const fRc = Boolean(p.force_recheck);
        const cEmp = Number(p.consecutive_empty || 0);
        const dzL = Number(p.dead_zone_limit || 2000);
        const ceilId = Number(p.end_id_ceiling || 0);
        if (skG > 0 || leO > 0 || chN > 0 || fRc || ceilId > 0 || cEmp >= 50) {
          const bits = [];
          if (fRc) bits.push('🔄 Force Re-check ON');
          else if (skG > 0) bits.push(`🧠 Fleet Skipped: ${fmtN(skG)}`);
          if (leO > 0) bits.push(`🤝 Other Laptops: ${fmtN(leO)}`);
          if (ceilId > 0) bits.push(`🏁 End Ceiling: ${ceilId}`);
          if (cEmp >= 50) bits.push(`⚠️ Empty Streak: ${fmtN(cEmp)}/${fmtN(dzL)}`);
          if (chN > 0) bits.push(`Chunk #${chN}`);
          cmEl.textContent = bits.join(' · ');
          cmEl.style.display = 'block';
        } else {
          cmEl.style.display = 'none';
        }
      }
      const frac = Math.max(0, Math.min(1, pctN / 100));
      document.getElementById('pBar').style.transform = `scaleX(${frac})`;
    }
    updateLiveStatusPill(data);
    updateSuggestionBanner(true);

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

    const startBtn = document.getElementById('startBtn');
    const stopBtn = document.getElementById('stopBtn');
    if (data.is_running) {
      startBtn.style.display = 'none';
      stopBtn.style.display = 'inline-flex';
      stopBtn.disabled = data.stop_requested;
      stopBtn.textContent = data.stop_requested ? 'Stopping & Saving Excel...' : 'Stop Extraction & Save Excel';
    } else {
      stopBtn.style.display = 'none';
      stopBtn.disabled = false;
      stopBtn.textContent = 'Stop Extraction & Save Excel';
      startBtn.style.display = 'inline-flex';
      startBtn.disabled = !data.license.valid || !cs.ready;
      startBtn.textContent = cs.ready ? 'Start Extraction' : 'Setting up Browser Engine...';
    }

    syncLogs(data.logs || []);
    isOwnerLaptop = Boolean(data.is_owner_laptop);
    const copyBtn = document.getElementById('copyGSheetsBtn');
    if (copyBtn) copyBtn.style.display = isOwnerLaptop ? '' : 'none';
    renderHistory(data.history || [], data.vault_batches || []);
    renderDupAndBypassBanner(data.duplicate_summary, data.bypass_request, data.is_running);
  } catch (e) {}
}

function renderDupAndBypassBanner(dupSum, bypReq, isRunning) {
  const el = document.getElementById('dupSummaryBanner');
  if (!el) return;
  if (bypReq && bypReq.status === 'pending') {
    const batchesTxt = (bypReq.existing_batches || []).slice(0, 5).map(b => `${b.batch_label || 'Batch'} (${b.count || 0})`).join(', ');
    el.style.display = 'block';
    el.innerHTML =
      `<div style="font-weight:700;color:#fbbf24;">🔐 Waiting for Admin Approval in S3 or Telegram...</div>` +
      `<div style="margin-top:3px;color:#e2e8f0;">Request <code>${escapeHtml(bypReq.request_id || '')}</code> · Range <code>${escapeHtml(bypReq.requested_range || '')}</code>${batchesTxt ? ' · Existing: ' + escapeHtml(batchesTxt) : ''}</div>` +
      `<button class="btn btn-outline" style="margin-top:8px;padding:6px 12px;font-size:11.5px;width:auto;" onclick="cancelForceBypass()">Cancel Bypass Request</button>`;
    return;
  }
  if (dupSum && Number(dupSum.skipped_count || 0) > 0) {
    const bList = (dupSum.existing_batches || []).slice(0, 6).map(b => {
      const fn = b.excel_filename ? ` (${b.excel_filename})` : '';
      return `<code>${escapeHtml(b.batch_label || 'Batch')}${escapeHtml(fn)}</code> · ${Number(b.count || 0)} ID(s)`;
    }).join('<br>');
    const statusNote = bypReq && bypReq.status === 'denied' ? '<div style="color:#fb7185;margin-top:4px;font-weight:700;">❌ Admin denied the last Force Bypass request.</div>' : '';
    el.style.display = 'block';
    el.innerHTML =
      `<div style="font-weight:700;color:#fde68a;">🛡️ Duplicate Auto-Skip: ${Number(dupSum.skipped_count)} skipped · ${Number(dupSum.new_count || 0)} new</div>` +
      `<div style="margin-top:3px;color:#e2e8f0;">${escapeHtml(dupSum.message || '')}</div>` +
      (bList ? `<div style="margin-top:5px;font-size:11px;color:#cbd5e1;">${bList}</div>` : '') +
      statusNote +
      (!isRunning ? `<button class="btn" style="margin-top:8px;padding:7px 12px;font-size:11.5px;width:auto;background:rgba(245,158,11,0.22);border:1px solid rgba(251,191,36,0.55);color:#fde68a;" onclick="requestForceBypass(${Number(dupSum.start_num)}, ${Number(dupSum.count)})">⚠️ Force Bypass (Re-Extract Duplicates)</button>` : '');
    return;
  }
  el.style.display = 'none';
  el.innerHTML = '';
}

async function requestForceBypass(startNum, count) {
  try {
    const res = await fetch('/api/request_bypass', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ start_num: startNum, count: count })
    });
    const out = await res.json();
    if (out && out.ok) {
      showToast('🔐 Bypass Approval Request sent to S3 & Telegram! Waiting for Admin...', 'warn', 4200);
    } else {
      showToast((out && out.error) || 'Could not send bypass request.', 'error', 3200);
    }
    fetchStatus();
  } catch (e) {
    showToast('Failed to send bypass request.', 'error', 3000);
  }
}

async function cancelForceBypass() {
  try {
    await fetch('/api/cancel_bypass', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
    showToast('Bypass request cancelled.', 'info', 2400);
    fetchStatus();
  } catch (e) {}
}

async function retryChromiumSetup() {
  try {
    await fetch('/api/install_chromium', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
    showToast('Retrying automatic browser engine download...', 'info', 2800);
    fetchStatus();
  } catch (e) {}
}

async function startExtraction() {
  const startNum = parseInt(document.getElementById('startNumInput').value, 10);
  const targetSaved = parseInt(document.getElementById('recordCountInput').value, 10);
  const endCeilingRaw = (document.getElementById('endIdCeilingInput')?.value || '').trim();
  const endIdCeiling = endCeilingRaw ? parseInt(endCeilingRaw, 10) : 0;
  if (!startNum || startNum <= 0) {
    if (lastId > 0) {
      document.getElementById('startNumInput').value = lastId + 1;
      return startExtraction();
    }
    showToast('Enter a valid Starting Customer ID first.', 'warn', 3000);
    document.getElementById('startNumInput').focus();
    return;
  }
  if (!targetSaved || targetSaved <= 0) {
    showToast('Enter a valid Target Saved count (>= 1).', 'warn', 3000);
    document.getElementById('recordCountInput').focus();
    return;
  }
  if (endIdCeiling > 0 && endIdCeiling < startNum) {
    showToast('End ID Ceiling must be >= Starting Customer ID.', 'warn', 3500);
    document.getElementById('endIdCeilingInput').focus();
    return;
  }
  const forceRecheck = Boolean(document.getElementById('forceRecheckToggle')?.checked);
  document.getElementById('startBtn').disabled = true;
  const res = await fetch('/api/start', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      start_num: startNum,
      target_saved: targetSaved,
      count: targetSaved,
      end_id_ceiling: endIdCeiling || 0,
      force_recheck: forceRecheck
    })
  });
  const out = await res.json();
  if (out.ok) {
    const ceilTxt = endIdCeiling > 0 ? ` (End ID ceiling: ${endIdCeiling})` : '';
    showToast(`Started from ID ${startNum} — Target Saved: ${targetSaved.toLocaleString()}${ceilTxt}.`, 'info', 3400);
  } else {
    showToast((out && out.error) || 'Could not start extraction. Check license or active run.', 'error', 3200);
  }
  fetchStatus();
}

async function stopExtraction() {
  document.getElementById('stopBtn').disabled = true;
  document.getElementById('stopBtn').textContent = 'Stopping & Saving Excel...';
  await fetch('/api/stop', { method: 'POST' });
  showToast('Stop requested — saving Excel safely...', 'warn', 3000);
  fetchStatus();
}

async function openExcel(name) {
  const res = await fetch('/api/open_excel?file=' + name);
  const out = await res.json();
  if (out.ok) {
    showToast(`Opened ${decodeURIComponent(name)}`, 'success', 2400);
  } else {
    showToast('Excel file not found on disk.', 'error', 2800);
  }
}

function openCodeModal() {
  document.getElementById('modalFeedback').textContent = '';
  document.getElementById('newCodeInput').value = '';
  document.getElementById('codeModal').classList.add('open');
  setTimeout(() => document.getElementById('newCodeInput').focus(), 140);
}

function closeCodeModal() {
  document.getElementById('codeModal').classList.remove('open');
}

async function saveNewCode() {
  const code = document.getElementById('newCodeInput').value.trim();
  const fb = document.getElementById('modalFeedback');
  if (!code) {
    fb.style.color = '#fbbf24';
    fb.textContent = 'Please paste a license key first.';
    return;
  }
  const res = await fetch('/api/update_license', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ code })
  });
  const out = await res.json();
  if (out.valid) {
    fb.style.color = '#34d399';
    fb.textContent = 'Verified: ' + out.status;
    showToast('License key verified!', 'success', 3000);
    setTimeout(() => { closeCodeModal(); fetchStatus(); }, 650);
  } else {
    fb.style.color = '#fb7185';
    fb.textContent = out.status || 'Invalid license key.';
    showToast(out.status || 'Invalid license key.', 'error', 3200);
  }
}

async function activateFromLock() {
  const code = document.getElementById('lockCodeInput').value.trim();
  const fb = document.getElementById('lockFeedback');
  if (!code) {
    fb.textContent = 'Please paste an S1 license key.';
    return;
  }
  const res = await fetch('/api/update_license', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ code })
  });
  const out = await res.json();
  if (out.valid) {
    showToast('S1 unlocked! ' + out.status, 'success', 3200);
    fetchStatus();
  } else {
    fb.textContent = out.status || 'Invalid license key.';
    showToast(out.status || 'Invalid license key.', 'error', 3200);
  }
}

function escapeHtml(str) {
  return String(str || '').replace(/[&<>'"]/g, t => ({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[t]));
}

fetchStatus();
setInterval(fetchStatus, 800);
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
        if parsed.path == "/":
            raw = HTML_PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)
        elif parsed.path == "/logo.png":
            lp = _resource_path("logo_clean.png")
            if not os.path.exists(lp) and os.path.isdir(BASE_DIR):
                cands = [os.path.join(BASE_DIR, x) for x in os.listdir(BASE_DIR) if x.lower().startswith("logo")]
                lp = cands[0] if cands else ""
            if os.path.exists(lp):
                with open(lp, "rb") as f:
                    raw = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "image/png")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
            else:
                self.send_error(404)
        elif parsed.path == "/api/copy_gsheets":
            if not _is_owner_laptop():
                self._send_json({"ok": False, "error": "Protected Teammate Vault — use Request Access for Admin approval."}, 403)
                return
            qs = urllib.parse.parse_qs(parsed.query)
            req_file = os.path.basename((qs.get("file", [""])[0] or "").strip())
            target_df = None
            used_name = req_file
            if req_file:
                fp = _find_s1_excel_path(req_file)
                if fp and os.path.isfile(fp):
                    target_df = pd.read_excel(fp, dtype=str).fillna("")
            else:
                with state_lock:
                    cur_recs = list(state.get("current_records") or [])
                    lat_recs = list(state.get("latest_records") or [])
                    lat_fn = str(state.get("latest_filename") or "")
                if cur_recs:
                    target_df = pd.DataFrame(cur_recs)
                    used_name = "Active Run"
                elif lat_recs:
                    target_df = pd.DataFrame(lat_recs)
                    used_name = lat_fn or "Latest Batch"
                else:
                    cands = []
                    for _d in (EXTRACTED_EXCEL_DIR, EXCEL_DIR):
                        if os.path.isdir(_d):
                            for fn in os.listdir(_d):
                                if fn.endswith(".xlsx") and not fn.startswith("~$") and not fn.startswith("S1_running_"):
                                    if _d == EXTRACTED_EXCEL_DIR and not (fn.startswith("S1_") or fn.startswith("Batch")):
                                        continue
                                    fp_c = os.path.join(_d, fn)
                                    if os.path.isfile(fp_c):
                                        cands.append((os.path.getmtime(fp_c), fn, fp_c))
                    if cands:
                        cands.sort(key=lambda x: x[0], reverse=True)
                        used_name = cands[0][1]
                        target_df = pd.read_excel(cands[0][2], dtype=str).fillna("")
            if target_df is None or len(target_df) == 0:
                self._send_json({"ok": False, "error": "No extracted rows available yet."}, 404)
                return
            tsv_txt, row_cnt = _build_gsheets_tsv_from_df(target_df, fallback_filename=used_name)
            self._send_json({"ok": True, "tsv": tsv_txt, "count": row_cnt, "filename": used_name})
        elif parsed.path == "/health":
            self._send_json({
                "ok": True,
                "app": "S1",
                "port": PORT,
                "is_running": state["is_running"],
            })
        elif parsed.path == "/api/status":
            totals_info = _compute_s1_totals_and_badges()
            bmap = totals_info.get("badge_map") or {}
            enriched_hist = []
            for h in list(state["history"]):
                hc = dict(h)
                fn = str(hc.get("filename") or "")
                if fn and fn in bmap:
                    hc["enrich_status"] = bmap[fn]["status"]
                    hc["enrich_badge"] = bmap[fn]["badge"]
                elif fn:
                    hc["enrich_status"] = "UNENRICHED"
                    hc["enrich_badge"] = "🟠 UNENRICHED"
                enriched_hist.append(hc)
            _status_payload = {
                "is_running": state["is_running"],
                "is_paused": state["is_paused"],
                "stop_requested": state["stop_requested"],
                "status_mode": state.get("status_mode", ""),
                "status_alert": state.get("status_alert", ""),
                "logs": list(state["logs"]),
                "last_id": state["last_id"],
                "history": enriched_hist,
                "totals": {
                    "today_total": totals_info["today_total"],
                    "yesterday_total": totals_info["yesterday_total"],
                    "unenriched_balance": totals_info["unenriched_balance"],
                    "unenriched_batches": totals_info["unenriched_batches"],
                },
                "progress": dict(state["progress"]),
                "license": verify_license(),
                "chromium_setup": dict(chromium_setup_state),
                "duplicate_summary": state.get("duplicate_summary"),
                "bypass_request": state.get("bypass_request"),
                "is_frozen": _IS_FROZEN,
                "is_owner_laptop": _is_owner_laptop(),
                "vault_batches": [] if _is_owner_laptop() else (_load_vault_index().get("batches") or []),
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
        elif parsed.path == "/api/open_excel":
            if not _is_owner_laptop():
                self._send_json({"ok": False, "error": "Protected Teammate Vault — use Request Access for Admin approval."}, 403)
                return
            qs = urllib.parse.parse_qs(parsed.query)
            fname = qs.get("file", [""])[0]
            full_path = _find_s1_excel_path(fname)
            if fname and full_path and os.path.exists(full_path):
                open_path_os(full_path)
                self._send_json({"ok": True})
            else:
                self._send_json({"ok": False}, 404)
        elif parsed.path == "/api/vault/batches":
            self._send_json({"ok": True, "is_owner_laptop": _is_owner_laptop(), "batches": _load_vault_index().get("batches") or []})
        elif parsed.path == "/api/vault/download_unlocked":
            qs = urllib.parse.parse_qs(parsed.query)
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
        else:
            self.send_error(404)

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
        if self.path == "/api/start":
            if not verify_license()["valid"]:
                self._send_json({"ok": False, "error": "License invalid."}, 403)
                return
            start_num = int(body.get("start_num", 0) or 0)
            target_saved = int(body.get("target_saved", body.get("count", 1)) or 0)
            end_id_ceiling = int(body.get("end_id_ceiling", body.get("end_id", 0)) or 0)
            dead_zone_limit = int(body.get("dead_zone_limit", DEFAULT_DEAD_ZONE_LIMIT) or DEFAULT_DEAD_ZONE_LIMIT)
            force_recheck = bool(body.get("force_recheck", False))
            if start_num <= 0 or target_saved <= 0:
                self._send_json({"ok": False, "error": "Invalid Starting Customer ID or Target Saved."}, 400)
                return
            if end_id_ceiling > 0 and end_id_ceiling < start_num:
                self._send_json({"ok": False, "error": "End ID ceiling must be >= Starting Customer ID."}, 400)
                return
            with state_lock:
                if state["is_running"]:
                    self._send_json({"ok": False, "error": "S1 extraction is already running."}, 409)
                    return
                state["is_running"] = True
                state["stop_requested"] = False
            threading.Thread(
                target=extraction_worker,
                args=(start_num, target_saved, False, force_recheck, end_id_ceiling, dead_zone_limit),
                daemon=True,
            ).start()
            self._send_json({
                "ok": True,
                "start_num": start_num,
                "target_saved": target_saved,
                "end_id_ceiling": end_id_ceiling,
                "dead_zone_limit": dead_zone_limit,
                "force_recheck": force_recheck,
            })
        elif self.path == "/api/stop":
            with state_lock:
                state["stop_requested"] = True
            self._send_json({"ok": True})
        elif self.path == "/api/request_bypass":
            if not verify_license()["valid"]:
                self._send_json({"ok": False, "error": "License invalid."}, 403)
                return
            s_num = int(body.get("start_num", 0))
            cnt_n = int(body.get("count", 1))
            if s_num <= 0 or cnt_n <= 0:
                self._send_json({"ok": False, "error": "Invalid range."}, 400)
                return
            res = request_force_bypass(s_num, cnt_n)
            self._send_json(res, 200 if res.get("ok") else 400)
        elif self.path == "/api/cancel_bypass":
            with state_lock:
                if isinstance(state.get("bypass_request"), dict) and state["bypass_request"].get("status") == "pending":
                    state["bypass_request"]["status"] = "cancelled"
            self._send_json({"ok": True})
        elif self.path == "/api/update_license":
            new_code = body.get("code", "").strip()
            res = verify_license(new_code)
            if res["valid"]:
                if DEVICE_ID not in OWNER_WHITELIST:
                    try:
                        with open(LICENSE_FILE, "w", encoding="utf-8") as f: f.write(new_code.upper())
                    except Exception:
                        pass
                emit_telemetry(
                    "license_activated",
                    "Online",
                    f"License Activated ({res.get('expiry', 'Active')})",
                    send_telegram=True,
                )
            self._send_json(res)
        elif self.path == "/api/install_chromium":
            _ensure_playwright_chromium_async()
            self._send_json({"ok": True, "chromium_setup": dict(chromium_setup_state)})
        elif self.path == "/api/vault/request_unlock":
            vid = str(body.get("vault_id") or "").strip()
            res = _vault_request_unlock(vid)
            self._send_json(res, 200 if res.get("ok") else 400)
        elif self.path == "/api/apply_update":
            try:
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
                        [bpath, f"--app={url}", f"--user-data-dir={prof}", "--window-size=540,790", "--window-position=40,40", "--no-first-run"],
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
                        [bpath, f"--app={url}", f"--user-data-dir={prof}", "--window-size=540,800", "--window-position=40,30", "--no-first-run", "--no-default-browser-check"],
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
    if _IS_FROZEN:
        if _is_port_listening_local(PORT):
            _open_standalone_ui_window(PORT)
            return
    else:
        try:
            if sys.platform == "darwin":
                subprocess.run(f"lsof -ti:{PORT} | xargs kill -9 2>/dev/null", shell=True)
                time.sleep(0.35)
        except Exception:
            pass
    server = ThreadedHTTPServer(("127.0.0.1", PORT), RequestHandler)
    _active_http_server[0] = server
    print(f"Server running on http://127.0.0.1:{PORT}", flush=True)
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
