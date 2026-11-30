#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import re
import sys
import time
import json
import uuid
import hmac
import html as _html
import hashlib
import traceback
import threading
import subprocess
import urllib.parse
import urllib.request
from email.parser import BytesParser
from email.policy import default as email_default
from datetime import datetime, timezone
from http.server import HTTPServer, BaseHTTPRequestHandler
from socketserver import ThreadingMixIn

import pandas as pd
from playwright.sync_api import sync_playwright

PORT = 8768
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_DIR = os.path.join(BASE_DIR, "Excel_Files")
S1_EXCEL_DIR = os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Extractor_S1", "Excel_Files")) if os.path.isdir(os.path.abspath(os.path.join(BASE_DIR, "..", "ETrust_Extractor_S1", "Excel_Files"))) else os.path.expanduser("~/Desktop/ETrust_Data/Excel_Files")
DESKTOP_DIR = os.path.expanduser("~/Desktop")
LICENSE_FILE = os.path.join(BASE_DIR, "license.txt")
ADMIN_HISTORY_FILE = os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/key_history.json")
COUNTER_FILE = os.path.join(BASE_DIR, "session_counter.json")
VERSION_FILE = os.path.join(BASE_DIR, "version.json")
BACKUPS_DIR = os.path.join(BASE_DIR, "BACKUPS")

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
    "logs": ["[System] Ready. Upload an Excel sheet to begin."],
    "progress": {"current": 0, "total": 0, "percent": 0, "eta": "Waiting to start..."},
    "uploaded_filename": None,
    "display_filename": None,
    "current_output_file": None,
    "current_df": None,
    "latest_df": None,
    "latest_output_file": None
}
state_lock = threading.Lock()
_telemetry_lock = threading.Lock()
_last_live_emit = [0.0]
_last_cmd_poll = [0.0]
_pending_recent_ids = []
STALL_WATCHDOG_SEC = 120.0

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
        os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/telemetry_config.json"),
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                if isinstance(cfg, dict):
                    return cfg
            except Exception:
                pass
    return {"enabled": True, "telegram_enabled": False, "local_fleet_url": "http://127.0.0.1:8777/api/telemetry", "cloud_webhook_url": ""}

def _load_version_info():
    info = {"version": "1.0.0", "update_manifest_url": ""}
    if os.path.exists(VERSION_FILE):
        try:
            with open(VERSION_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                if data.get("version"):
                    info["version"] = str(data["version"]).strip()
                if "update_manifest_url" in data:
                    info["update_manifest_url"] = str(data.get("update_manifest_url") or "").strip()
        except Exception:
            pass
    return info

def _parse_semver(ver_str):
    parts = []
    for tok in str(ver_str or "0").lstrip("vV").split("."):
        digits = "".join(ch for ch in tok if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts[:3])

def check_for_update():
    info = _load_version_info()
    cur_ver = info["version"]
    manifest_url = info["update_manifest_url"]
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
    try:
        req = urllib.request.Request(manifest_url, headers={"User-Agent": "ETrust-S2-Updater/1.0"}, method="GET")
        with urllib.request.urlopen(req, timeout=8.0) as resp:
            manifest = json.loads(resp.read().decode("utf-8", errors="ignore"))
        if not isinstance(manifest, dict):
            return {"ok": False, "error": "Invalid update manifest format."}
        s2_obj = manifest.get("s2") if isinstance(manifest.get("s2"), dict) else {}
        latest = str(s2_obj.get("version") or manifest.get("s2_version") or manifest.get("version") or manifest.get("tag_name") or cur_ver).strip().lstrip("vV")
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
            "current_version": cur_ver,
            "latest_version": latest,
            "update_available": avail,
            "download_url": dl_url,
            "notes": notes,
            "message": f"Update v{latest} available!" if avail else f"You are up to date (v{cur_ver}).",
        }
    except Exception as e:
        return {
            "ok": False,
            "configured": True,
            "current_version": cur_ver,
            "error": f"Update check failed: {e}",
        }

_active_http_server = [None]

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
    try:
        req = urllib.request.Request(dl_url, headers={"User-Agent": "ETrust-S2-Updater/1.0"}, method="GET")
        with urllib.request.urlopen(req, timeout=15.0) as resp:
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
        return {"ok": False, "error": f"Failed to apply update: {e}"}

def _resolve_teammate_name(dev_id):
    reg_path = os.path.expanduser("~/Desktop/ETrust_Admin_Key_Gen/device_names.json")
    if os.path.exists(reg_path):
        try:
            with open(reg_path, "r", encoding="utf-8") as f:
                reg = json.load(f)
            if isinstance(reg, dict):
                return str(reg.get((dev_id or "").upper(), "") or "").strip()
        except Exception:
            pass
    return ""

def _post_json_safe(url, payload, timeout=4.0):
    try:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(url, data=data, headers={"Content-Type": "application/json"}, method="POST")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="ignore")
            try:
                return json.loads(raw) if raw else {}
            except Exception:
                return {}
    except Exception:
        return None

def _get_json_safe(url, timeout=2.5):
    try:
        req = urllib.request.Request(url, method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="ignore")
            return json.loads(raw) if raw else {}
    except Exception:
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
                res2 = _get_json_safe(cloud_poll, timeout=4.0)
                if isinstance(res2, dict) and res2.get("command"):
                    _apply_remote_command(res2.get("command"))
        except Exception:
            pass
    if force:
        _poll_worker()
    else:
        threading.Thread(target=_poll_worker, daemon=True).start()

def _format_telegram_html(payload):
    ev = payload.get("event", "")
    badge_map = {
        "started": "🟢 <b>Started</b>",
        "paused": "⏸️ <b>Paused / Stopped</b>",
        "stopped": "🛑 <b>Stopped</b>",
        "completed": "✅ <b>Completed</b>",
        "stalled": "⏱️ <b>Stalled (&gt;2 min) — Auto-Stopped</b>",
        "skip_limit": "🔔 <b>Stopped (30 Consecutive Skips)</b>",
        "error": "🚨 <b>Error / Bug Alert</b>",
    }
    header = badge_map.get(ev, f"ℹ️ <b>{_html.escape(str(ev).title())}</b>")
    name = payload.get("teammate_name") or "Unregistered"
    lines = [
        f"{header} — <b>E-Trust {_html.escape(payload.get('app', 'S2'))}</b>",
        f"👤 <b>Teammate:</b> {_html.escape(name)} (<code>{_html.escape(payload.get('device_id', ''))}</code>)",
    ]
    if payload.get("session_code"):
        lines.append(f"🏷️ <b>Session:</b> <code>{_html.escape(payload.get('session_code', ''))}</code>")
    lines.extend([
        f"📄 <b>File:</b> <code>{_html.escape(payload.get('target', ''))}</code>",
        f"📊 <b>Progress:</b> {payload.get('current', 0)} / {payload.get('total', 0)} rows · <b>{payload.get('saved', 0)}</b> enriched",
    ])
    cur_item = payload.get("current_item")
    if cur_item:
        lines.append(f"🔎 <b>Last NRIC:</b> <code>{_html.escape(str(cur_item))}</code>")
    err = (payload.get("error") or "").strip()
    if err:
        snippet = err[-750:] if len(err) > 750 else err
        lbl = "📌 <b>Alert Details:</b>" if ev in ("stalled", "skip_limit") else "🧨 <b>Error Trace:</b>"
        lines.append(f"{lbl}\n<pre>{_html.escape(snippet)}</pre>")
    lines.append(f"🕒 <i>{_html.escape(payload.get('timestamp', ''))}</i>")
    return "\n".join(lines)

def emit_telemetry(event, status, target_label, current=0, total=0, saved=0, current_item="", error_trace="", send_telegram=True, session_code="", recent_ids=None):
    batch_copy = list(recent_ids) if recent_ids else []
    def _worker():
        try:
            cfg = _load_telemetry_config()
            if not cfg.get("enabled", True):
                return
            payload = {
                "action": "telemetry",
                "session_code": str(session_code or ""),
                "device_id": DEVICE_ID,
                "teammate_name": _resolve_teammate_name(DEVICE_ID),
                "app": APP_CODE,
                "event": event,
                "status": status,
                "target": str(target_label or ""),
                "current": int(current or 0),
                "processed_count": int(current or 0),
                "total": int(total or 0),
                "total_target": int(total or 0),
                "saved": int(saved or 0),
                "saved_count": int(saved or 0),
                "current_id": str(current_item or ""),
                "current_item": str(current_item or ""),
                "recent_ids": batch_copy,
                "error": str(error_trace or ""),
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "timestamp_utc": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
            }
            local_url = (cfg.get("local_fleet_url") or "http://127.0.0.1:8777/api/telemetry").strip()
            if local_url:
                resp = _post_json_safe(local_url, payload, timeout=3.0)
                if isinstance(resp, dict) and resp.get("command"):
                    _apply_remote_command(resp.get("command"))
            cloud_url = (cfg.get("cloud_webhook_url") or "").strip()
            if cloud_url.startswith(("http://", "https://")):
                resp2 = _post_json_safe(cloud_url, payload, timeout=4.0)
                if isinstance(resp2, dict) and resp2.get("command"):
                    _apply_remote_command(resp2.get("command"))
            if send_telegram and cfg.get("telegram_enabled", True):
                token = (cfg.get("bot_token") or "").strip()
                chat_id = str(cfg.get("chat_id") or "").strip()
                if token and chat_id:
                    tg_url = f"https://api.telegram.org/bot{token}/sendMessage"
                    _post_json_safe(tg_url, {
                        "chat_id": chat_id,
                        "text": _format_telegram_html(payload),
                        "parse_mode": "HTML",
                        "disable_web_page_preview": True,
                    }, timeout=5.0)
        except Exception:
            pass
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
                    "heartbeat", "Running", target_label,
                    current=current, total=total, saved=saved,
                    current_item=current_item, send_telegram=False,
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

def list_s1_exports(limit=25):
    seen = {}
    for folder, label in ((S1_EXCEL_DIR, "S1 Excel_Files"), (DESKTOP_DIR, "Desktop")):
        if not os.path.isdir(folder):
            continue
        try:
            for fn in os.listdir(folder):
                if not (fn.startswith("S1_") and fn.endswith(".xlsx") and not fn.startswith("~$")):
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
    if not (fn.startswith("S1_") and fn.endswith(".xlsx") and not fn.startswith("~$")):
        return False
    if not os.path.isfile(real_target):
        return False
    for allowed_dir in (S1_EXCEL_DIR, DESKTOP_DIR):
        if os.path.isdir(allowed_dir):
            if os.path.dirname(real_target) == os.path.realpath(allowed_dir):
                return True
    return False

def _count_excel_rows_readonly(filepath):
    df_tmp = pd.read_excel(filepath, dtype=str).fillna("")
    df_tmp = ensure_seven_columns(df_tmp)
    total_rows = len(df_tmp)
    pending_rows = 0
    for _, row in df_tmp.iterrows():
        t1 = str(row.iloc[5]).strip()
        t2 = str(row.iloc[6]).strip()
        if (t1 and t1.lower() != "nan") or (t2 and t2.lower() != "nan"):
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
            cmd = "ioreg -rd1 -c IOPlatformExpertDevice | awk '/IOPlatformUUID/ { split($0, line, \"\\\"\"); printf(\"%s\\n\", line[4]); }'"
            hw_uuid = subprocess.check_output(cmd, shell=True, text=True).strip()
            if hw_uuid:
                return hashlib.sha256(hw_uuid.encode()).hexdigest()[:8].upper()
        elif sys.platform.startswith("win"):
            import winreg
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography") as k:
                mguid, _ = winreg.QueryValueEx(k, "MachineGuid")
                if mguid and str(mguid).strip():
                    return hashlib.sha256(str(mguid).strip().encode()).hexdigest()[:8].upper()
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

def ensure_seven_columns(df):
    while len(df.columns) < 7:
        col_num = len(df.columns) + 1
        if col_num == 6:
            df["TEL1"] = ""
        elif col_num == 7:
            df["TEL2"] = ""
        else:
            df[f"Column_{col_num}"] = ""
    return df

def play_ding():
    try:
        wav_path = os.path.join(BASE_DIR, "oven_ding.wav")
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
    if not s or s.lower() == "nan":
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    digits = re.sub(r"[^0-9]", "", s)
    if digits and len(digits) < 12:
        return digits.zfill(12)
    return digits if len(digits) == 12 else s

def _normalize_malaysian_phone(val):
    s = str(val or "").strip()
    if not s or s.upper() == "NEW_CUSTOMER":
        return s
    if s.endswith(".0"):
        s = s[:-2]
    digits = re.sub(r"[^0-9]", "", s)
    if digits.startswith("60") and len(digits) in (11, 12):
        digits = "0" + digits[2:]
    elif len(digits) in (9, 10) and digits.startswith("1"):
        digits = "0" + digits
    return digits if digits else s

def save_enriched_excel(df, filepath):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Side, Font

    df = ensure_seven_columns(df.copy())
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_font = Font(bold=True)
    text_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    headers = [str(c) for c in df.columns]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.data_type = "s"
        c.number_format = "@"
        c.font = header_font
        c.alignment = text_align
        c.border = cell_border

    for r_offset, row_vals in enumerate(df.itertuples(index=False), start=2):
        for col_idx, raw_val in enumerate(row_vals, start=1):
            val = "" if raw_val is None else str(raw_val).strip()
            if val.lower() == "nan":
                val = ""
            if col_idx == 4 and val:
                val = _normalize_malaysian_ic(val)
            elif col_idx in (6, 7) and val:
                val = _normalize_malaysian_phone(val)

            cell = ws.cell(row=r_offset, column=col_idx, value=val)
            cell.data_type = "s"
            cell.number_format = "@"
            cell.alignment = text_align
            cell.border = cell_border

    col_widths = {1: 14, 2: 14, 3: 28, 4: 18, 5: 34, 6: 18, 7: 18}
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

def has_visible_item(page, label_text, sidebar_only=False):
    for f in page.frames:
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
    for f in page.frames:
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

def wait_and_handle_customer_popup(page, timeout_sec=10.0):
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        for f in page.frames:
            try:
                res = f.evaluate("""
                () => {
                    document.querySelectorAll('[data-s2-popup-btn]').forEach(e => e.removeAttribute('data-s2-popup-btn'));
                    """ + _is_el_displayed_js() + """
                    const bodyTxt = (document.body.innerText || '').toLowerCase();
                    let mode = null;
                    if (bodyTxt.includes('government customer')) {
                        mode = 'GOV_OK';
                    } else if (bodyTxt.includes('ajax error') || bodyTxt.includes('common.js')) {
                        mode = 'AJAX_OK';
                    } else if (bodyTxt.includes('existing customer') || bodyTxt.includes('proceed for key-in')) {
                        mode = 'EXISTING_OK';
                    } else if (bodyTxt.includes('new customer') || bodyTxt.includes('create a customer')) {
                        mode = 'NEW_CANCEL';
                    }
                    if (!mode) return null;

                    const wantBtn = (mode === 'NEW_CANCEL') ? 'CANCEL' : 'OK';
                    const btns = Array.from(document.querySelectorAll('a, button, span, input[type="button"]'));
                    for (const b of btns) {
                        if (!isDisplayed(b)) continue;
                        const bt = (b.innerText || b.value || '').trim().toUpperCase();
                        if (bt === wantBtn) {
                            const target = (b.tagName === 'SPAN' && b.closest('a, button')) ? b.closest('a, button') : b;
                            target.scrollIntoView({ block: 'center', inline: 'center', behavior: 'instant' });
                            target.setAttribute('data-s2-popup-btn', 'true');
                            return mode;
                        }
                    }
                    return null;
                }
                """)
                if res:
                    btn = f.locator("[data-s2-popup-btn='true']").first
                    if btn.count() > 0:
                        try:
                            btn.click(timeout=2000, force=True)
                        except Exception:
                            f.evaluate("() => { const b = document.querySelector('[data-s2-popup-btn=\"true\"]'); if (b) b.click(); }")
                        time.sleep(0.5)
                        return res
            except Exception:
                pass
        time.sleep(0.3)
    return "NONE"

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

def click_select_another_contact(page, timeout_sec=12.0):
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        if single_physical_click(page, "Select Another Contact", sidebar_only=False):
            return True
        time.sleep(0.4)
    return False

def extract_phones_from_latest_contact_row(page):
    deadline = time.time() + 10.0
    while time.time() < deadline:
        for f in page.frames:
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
    for _ in range(5):
        if not is_customer_contact_modal_open(page):
            break
        add_log("Clicking Close on Customer Contact popup...")
        click_contact_modal_close_button(page)
        time.sleep(0.9)

    for _ in range(6):
        if not is_detail_window_open(page) and not is_nric_entry_popup_open(page):
            break
        add_log("Clicking CLOSE | TUTUP...")
        if not click_exact_close_tutup_button(page):
            click_contact_modal_close_button(page)
        time.sleep(1.0)

    for _ in range(12):
        if has_visible_item(page, "NEW", sidebar_only=False) and not is_detail_window_open(page):
            return True
        time.sleep(0.5)
    return False

class _S2StallWatchdogStop(Exception):
    pass

class _S2SkipLimitStop(Exception):
    pass

def extraction_worker(filepath):
    caffeinate_proc = None
    output_filepath = None
    output_filename = ""
    df = None
    session_code = generate_session_code()
    file_label = os.path.basename(filepath)
    run_outcome = "completed"
    error_trace = ""
    total_rows = 0
    current_done = 0
    saved_in_session = 0
    last_nric = ""
    stall_triggered_event = threading.Event()
    watchdog_stop_event = threading.Event()
    last_progress_ts = [time.time()]

    with state_lock:
        state["status_mode"] = ""
        state["status_alert"] = ""
    with _telemetry_lock:
        _last_live_emit[0] = 0.0
        _pending_recent_ids.clear()
    try:
        if sys.platform == "darwin":
            caffeinate_proc = subprocess.Popen(["caffeinate", "-i"])

        df = pd.read_excel(filepath, dtype=str).fillna("")
        df = ensure_seven_columns(df)
        for r_i in range(len(df)):
            df.iloc[r_i, 3] = _normalize_malaysian_ic(df.iloc[r_i, 3])

        total_rows = len(df)
        pending_indices = []
        for idx, row in df.iterrows():
            t1 = str(row.iloc[5]).strip()
            t2 = str(row.iloc[6]).strip()
            if (t1 and t1.lower() != "nan") or (t2 and t2.lower() != "nan"):
                continue
            nric_val = str(row.iloc[3]).strip()
            if nric_val and nric_val.lower() != "nan":
                pending_indices.append(idx)

        already_done = total_rows - len(pending_indices)
        current_done = already_done
        add_log(f"Loaded Excel: {total_rows} total rows ({already_done} completed, {len(pending_indices)} pending).")
        emit_telemetry("started", "Running", file_label, current=already_done, total=total_rows, saved=0, current_item="", send_telegram=True, session_code=session_code)

        orig_stem = os.path.splitext(os.path.basename(filepath))[0]
        if orig_stem.startswith("S2_"):
            orig_stem = orig_stem[3:]
        if orig_stem.endswith("_extracted"):
            orig_stem = orig_stem[:-10]
        output_filename = f"S2_{orig_stem}_extracted.xlsx"
        output_filepath = os.path.join(EXCEL_DIR, output_filename)

        with state_lock:
            state["current_output_file"] = output_filepath
            state["current_df"] = df
            state["progress"] = {
                "current": already_done,
                "total": total_rows,
                "percent": int((already_done / max(1, total_rows)) * 100),
                "eta": "Waiting for e-Trust login..."
            }

        if not pending_indices:
            add_log("All rows in this Excel file already have phone numbers in Column F or G!")
            save_enriched_excel(df, output_filepath)
            open_path_os(output_filepath)
            with state_lock:
                state["is_running"] = False
            return

        with sync_playwright() as p:
            browser = p.chromium.launch(
                headless=False,
                slow_mo=50,
                args=[
                    "--window-position=510,0",
                    "--window-size=930,900",
                    "--disable-blink-features=AutomationControlled"
                ]
            )
            context = browser.new_context(no_viewport=True)
            page = context.new_page()
            page.set_default_timeout(15000)
            page.goto("https://etrust.my.coway.com", wait_until="domcontentloaded", timeout=60000)

            add_log("Waiting for manual login & Authenticator verification...")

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
            add_log("Enrichment active (2-min stall watchdog & 10/20/30 skip escalation enabled).")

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

            consecutive_skips = 0
            def _record_row_outcome(saved):
                nonlocal consecutive_skips
                if saved:
                    consecutive_skips = 0
                else:
                    consecutive_skips += 1
                    if consecutive_skips == 10:
                        add_log("⚠️ Warning: 10 consecutive numbers skipped! Ringing bell — please monitor browser.")
                        play_alert_bell("Glass")
                    elif consecutive_skips == 20:
                        add_log("⚠️ Warning: 20 consecutive numbers skipped! Ringing bell — S2 will auto-stop at 30 skips.")
                        play_alert_bell("Glass")
                    elif consecutive_skips >= 30:
                        add_log("🛑 Auto-Stop: 30 consecutive numbers skipped! Force-stopping enrichment & saving Excel...")
                        play_alert_bell("Sosumi")
                        raise _S2SkipLimitStop(
                            f"S2 stopped automatically after 30 consecutive skipped numbers. "
                            f"Saved partial Excel ({output_filename}) with {saved_in_session} enriched rows."
                        )

            for pos, idx in enumerate(pending_indices):
                row_saved_this_iter = False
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

                raw_nric = str(df.iloc[idx, 3]).strip()
                if raw_nric.endswith(".0"):
                    raw_nric = raw_nric[:-2]
                clean_nric = raw_nric.replace("-", "").strip()
                if clean_nric.isdigit() and len(clean_nric) < 12:
                    clean_nric = clean_nric.zfill(12)
                last_nric = clean_nric

                if is_customer_contact_modal_open(page) or is_detail_window_open(page):
                    close_modals_and_return_to_ekeyin_page(page)

                if not is_nric_entry_popup_open(page):
                    add_log("Clicking NEW...")
                    single_physical_click(page, "NEW", sidebar_only=False)
                    time.sleep(1.2)
                    if not is_nric_entry_popup_open(page):
                        single_physical_click(page, "NEW", sidebar_only=False)
                        time.sleep(1.5)

                if not is_nric_entry_popup_open(page):
                    add_log(f"FAILED: Could not open NEW popup for Row {idx+1} (NRIC: {clean_nric}). Skipping row.")
                    _record_row_outcome(False)
                    _check_s2_stall()
                    continue

                add_log(f"[Row {idx+1}/{total_rows}] Entering NRIC: {clean_nric} & SOF: AAA_...")
                if not fill_ekeyin_popup(page, clean_nric):
                    add_log(f"FAILED: Could not type NRIC/SOF for Row {idx+1} ({clean_nric}).")
                    close_modals_and_return_to_ekeyin_page(page)
                    _record_row_outcome(False)
                    _check_s2_stall()
                    continue

                time.sleep(0.4)
                add_log("Clicking Confirm...")
                single_physical_click(page, "Confirm", sidebar_only=False)

                popup_status = wait_and_handle_customer_popup(page, timeout_sec=10.0)
                if popup_status == "NEW_CANCEL":
                    add_log(f"New Customer popup detected for {clean_nric}. Clicked Cancel.")
                    df.iloc[idx, 5] = "NEW_CUSTOMER"
                    save_enriched_excel(df, output_filepath)
                    last_progress_ts[0] = time.time()
                    time.sleep(0.8)
                    close_modals_and_return_to_ekeyin_page(page)
                else:
                    if popup_status == "GOV_OK":
                        add_log("Government Customer popup detected — clicked OK and continuing...")
                    elif popup_status == "AJAX_OK":
                        add_log("Ajax error popup detected — clicked OK and continuing...")
                    elif popup_status == "EXISTING_OK":
                        add_log("Clicked OK on existing customer popup.")

                    add_log("Clicking Select Another Contact...")
                    if click_select_another_contact(page, timeout_sec=12.0):
                        time.sleep(1.2)
                        phones = extract_phones_from_latest_contact_row(page)
                        t1_val = phones.get("tel1", "").strip()
                        t2_val = phones.get("tel2", "").strip()
                        row_cnt = phones.get("rowCount", 1)

                        if not t1_val and not t2_val:
                            add_log(f"FAILED: No phone numbers found for {clean_nric} (checked bottom row {row_cnt}).")
                        else:
                            df.iloc[idx, 5] = t1_val
                            df.iloc[idx, 6] = t2_val
                            row_saved_this_iter = True
                            saved_in_session += 1
                            last_progress_ts[0] = time.time()
                            with state_lock:
                                state['latest_df'] = df.copy()
                                state['latest_output_file'] = output_filepath
                            save_enriched_excel(df, output_filepath)
                            add_log(f"Saved Row {idx+1} (contact #{row_cnt}) -> Col F (Tel 1): {t1_val or '-'} | Col G (Tel 2): {t2_val or '-'}")

                        if not close_modals_and_return_to_ekeyin_page(page):
                            add_log("FAILED: Could not return cleanly to eKey-in page. Retrying close...")
                            close_modals_and_return_to_ekeyin_page(page)
                    else:
                        add_log(f"FAILED: 'Select Another Contact' button not found for {clean_nric}.")
                        close_modals_and_return_to_ekeyin_page(page)

                completed_in_session += 1
                current_done = already_done + completed_in_session
                remaining = len(pending_indices) - completed_in_session
                elapsed = time.time() - batch_start_time
                avg_sec = elapsed / max(1, completed_in_session)
                eta_sec = int(avg_sec * remaining)
                eta_str = f"{eta_sec // 60}m {eta_sec % 60}s remaining" if remaining > 0 else "Completed!"

                with state_lock:
                    state["progress"] = {
                        "current": current_done,
                        "total": total_rows,
                        "percent": int((current_done / max(1, total_rows)) * 100),
                        "eta": eta_str
                    }
                cid_val = str(df.iloc[idx, 0]).strip() if len(df.columns) > 0 else ""
                ord_val = str(df.iloc[idx, 1]).strip() if len(df.columns) > 1 else ""
                id_entry = {"customer_id": cid_val, "order_no": ord_val, "nric": clean_nric, "saved": True} if row_saved_this_iter else None
                emit_live_progress(file_label, current_done, total_rows, saved_in_session, clean_nric, session_code, new_id_entry=id_entry)

                _record_row_outcome(row_saved_this_iter)
                _check_s2_stall()

            watchdog_stop_event.set()
            add_log(f"Session finished! Saved to {output_filename}")
            play_ding()
            save_enriched_excel(df, output_filepath)
            open_path_os(output_filepath)
            try:
                browser.close()
            except Exception:
                pass
    except _S2StallWatchdogStop as st_err:
        run_outcome = "stalled"
        error_trace = str(st_err)
        add_log(f"⏱️ {error_trace}")
        with state_lock:
            state["status_mode"] = "stalled"
            state["status_alert"] = f"Stalled >2m (Auto-Stopped) — saved {saved_in_session} enriched rows."
        play_alert_bell("Glass")
        if output_filepath and df is not None:
            try:
                with state_lock:
                    state["latest_df"] = df.copy()
                    state["latest_output_file"] = output_filepath
                save_enriched_excel(df, output_filepath)
                open_path_os(output_filepath)
                add_log(f"[System] Saved & opened partial Excel: {output_filename}")
            except Exception:
                pass
    except _S2SkipLimitStop as sk_err:
        run_outcome = "skip_limit"
        error_trace = str(sk_err)
        add_log(f"🔔 {error_trace}")
        with state_lock:
            state["status_mode"] = "skip_limit"
            state["status_alert"] = f"Auto-Stopped (30 consecutive skips) — saved {saved_in_session} enriched rows."
        if output_filepath and df is not None:
            try:
                with state_lock:
                    state["latest_df"] = df.copy()
                    state["latest_output_file"] = output_filepath
                save_enriched_excel(df, output_filepath)
                open_path_os(output_filepath)
                add_log(f"[System] Saved & opened partial Excel: {output_filename}")
            except Exception:
                pass
    except InterruptedError:
        if stall_triggered_event.is_set():
            run_outcome = "stalled"
            error_trace = (
                f"S2 stalled for >2 minutes (120s) without progress. "
                f"Auto-stopped & saved partial Excel ({output_filename}) with {saved_in_session} enriched rows."
            )
            add_log(f"⏱️ {error_trace}")
            with state_lock:
                state["status_mode"] = "stalled"
                state["status_alert"] = f"Stalled >2m (Auto-Stopped) — saved {saved_in_session} enriched rows."
            play_alert_bell("Glass")
        else:
            run_outcome = "paused"
            add_log("Extraction stopped safely by user. Saving & revealing Excel...")
        if output_filepath and df is not None:
            try:
                with state_lock:
                    state["latest_df"] = df.copy()
                    state["latest_output_file"] = output_filepath
                save_enriched_excel(df, output_filepath)
                open_path_os(output_filepath)
            except Exception:
                pass
    except Exception as e:
        run_outcome = "error"
        error_trace = traceback.format_exc()
        add_log(f"FAILED with error: {e}")
        with state_lock:
            state["status_mode"] = "error"
            state["status_alert"] = f"Stopped with error — saved {saved_in_session} enriched rows."
        if output_filepath and df is not None:
            try:
                save_enriched_excel(df, output_filepath)
                open_path_os(output_filepath)
            except Exception:
                pass
    finally:
        watchdog_stop_event.set()
        if caffeinate_proc:
            try:
                caffeinate_proc.terminate()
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
        if run_outcome == "stalled":
            emit_telemetry("stalled", "Stalled", file_label, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, error_trace=error_trace, send_telegram=True, session_code=session_code, recent_ids=rem_ids)
        elif run_outcome == "skip_limit":
            emit_telemetry("skip_limit", "Stopped", file_label, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, error_trace=error_trace, send_telegram=True, session_code=session_code, recent_ids=rem_ids)
        elif run_outcome == "paused":
            emit_telemetry("stopped", "Stopped", file_label, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, send_telegram=True, session_code=session_code, recent_ids=rem_ids)
        elif run_outcome == "error":
            emit_telemetry("error", "Error", file_label, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, error_trace=error_trace, send_telegram=True, session_code=session_code, recent_ids=rem_ids)
        else:
            emit_telemetry("completed", "Completed", file_label, current=current_done, total=total_rows, saved=saved_in_session, current_item=last_nric, send_telegram=True, session_code=session_code, recent_ids=rem_ids)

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

  <section class="card stagger" style="--i:2">
    <div class="card-head">
      <div class="card-title">Excel Input &amp; Controls</div>
    </div>
    <div class="s1-handoff">
      <div class="s1-handoff-head">
        <span class="s1-handoff-title">Quick-Load from S1 Exports <span class="s1-count-pill" id="s1CountPill">Scanning...</span></span>
        <button class="s1-refresh-btn" onclick="refreshS1Exports(true)">Refresh</button>
      </div>
      <select id="s1ExportSelect" class="form-control s1-select">
        <option value="">Loading recent S1_*.xlsx exports...</option>
      </select>
      <div class="s1-btn-row">
        <button id="loadS1Btn" class="btn btn-s1-load" onclick="loadSelectedS1()">Load Selected S1 File</button>
        <button id="autoLoadS1Btn" class="btn btn-s1-latest" onclick="loadLatestS1()">Auto-Load Latest S1 Export</button>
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
    <div class="btn-grid">
      <button id="copyGSheetsBtn" class="btn btn-sheets" onclick="copyForGoogleSheets()">Copy Rows for Google Sheets</button>
      <button class="btn btn-outline" style="width:100%;" onclick="openExcelFolder()">Open Excel Folder</button>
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
async function refreshS1Exports(manual = false) {
  try {
    const res = await fetch('/api/s1_exports');
    const data = await res.json();
    const files = (data && data.files) ? data.files : [];
    document.getElementById('s1CountPill').textContent = `${files.length} found`;

    const sig = JSON.stringify(files.map(f => f.path + ':' + f.mtime));
    const sel = document.getElementById('s1ExportSelect');
    const prevVal = sel.value;
    if (sig !== lastS1Sig) {
      lastS1Sig = sig;
      if (!files.length) {
        sel.innerHTML = '<option value="">No S1_*.xlsx exports found yet</option>';
      } else {
        sel.innerHTML = files.map(f =>
          `<option value="${escapeHtml(f.path)}">${escapeHtml(f.filename)} · ${escapeHtml(f.modified)}</option>`
        ).join('');
        if (prevVal && files.some(f => f.path === prevVal)) {
          sel.value = prevVal;
        }
      }
    }
    if (manual) {
      showToast(`Found ${files.length} recent S1 export${files.length === 1 ? '' : 's'}.`, 'info', 2200);
    }
  } catch (e) {}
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
    const sel = document.getElementById('s1ExportSelect');
    if (out.path) sel.value = out.path;
    showToast(`Loaded ${out.filename} — ${out.total_rows} rows (${out.pending_rows} ready to enrich)!`, 'success', 3600);
    fetchStatus();
  } catch (e) {
    showToast('Failed to load S1 export.', 'error', 3000);
  }
}

async function loadSelectedS1() {
  const path = document.getElementById('s1ExportSelect').value;
  if (!path) {
    showToast('No S1 export selected.', 'warn', 2600);
    return;
  }
  await _loadS1Payload({ path });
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
    text = 'Stopped (30 Skips)';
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
    showToast(data.status_alert || 'S2 stopped automatically — partial Excel saved.', 'error', 5500);
  }
  lastStatusKey = mode;
}

function classifyLog(line) {
  if (line.includes('Saved Row') || line.includes('Session finished')) return 'ok';
  if (line.includes('FAILED') || line.includes('🛑')) return 'err';
  if (line.includes('⚠️') || line.includes('⏱️') || line.includes('🔔') || line.includes('Stopped') || line.includes('New Customer')) return 'warn';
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

function renderHistory(files) {
  const list = Array.isArray(files) ? files : [];
  document.getElementById('histCount').textContent = `${list.length} file${list.length === 1 ? '' : 's'}`;
  const sig = JSON.stringify(list);
  if (sig === lastHistorySig) return;
  lastHistorySig = sig;

  const box = document.getElementById('historyList');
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
    const res = await fetch('/api/check_update');
    const data = await res.json();
    if (!data.ok) {
      showToast(data.error || 'Could not check for updates.', 'error', 3400);
      return;
    }
    if (data.update_available) {
      pendingUpdateInfo = data;
      document.getElementById('updateModalDesc').textContent =
        `Update v${data.current_version} → v${data.latest_version} is ready. Your license.txt, telemetry_config.json, and Excel_Files/ stay untouched.`;
      const notesEl = document.getElementById('updateNotesBox');
      if (data.notes) {
        notesEl.textContent = data.notes;
        notesEl.style.display = 'block';
      } else {
        notesEl.style.display = 'none';
      }
      document.getElementById('updateFeedback').textContent = '';
      document.getElementById('applyUpdateBtn').disabled = false;
      document.getElementById('applyUpdateBtn').textContent = 'Download & Restart';
      document.getElementById('updateModal').classList.add('open');
      showToast(`Update v${data.latest_version} available!`, 'info', 3000);
    } else {
      showToast(data.message || `Up to date (v${data.current_version}).`, 'success', 3200);
    }
  } catch (e) {
    showToast('Update check failed — verify local server connection.', 'error', 3000);
  } finally {
    if (btn) { btn.disabled = false; btn.textContent = 'Check for Update'; }
  }
}

async function applyPendingUpdate() {
  if (!pendingUpdateInfo || !pendingUpdateInfo.download_url) return;
  const btn = document.getElementById('applyUpdateBtn');
  const fb = document.getElementById('updateFeedback');
  btn.disabled = true;
  btn.textContent = 'Updating...';
  fb.style.color = '#6ee7b7';
  fb.textContent = 'Downloading & verifying new S2 engine...';
  try {
    const res = await fetch('/api/apply_update', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ download_url: pendingUpdateInfo.download_url, version: pendingUpdateInfo.latest_version })
    });
    const out = await res.json();
    if (out.ok) {
      fb.style.color = '#34d399';
      fb.textContent = out.message || 'Updated! Restarting S2...';
      showToast(out.message || 'Update installed — restarting S2...', 'success', 4000);
      setTimeout(() => { window.location.reload(); }, 2800);
    } else {
      fb.style.color = '#fb7185';
      fb.textContent = out.error || 'Update failed.';
      showToast(out.error || 'Update failed.', 'error', 3600);
      btn.disabled = false;
      btn.textContent = 'Download & Restart';
    }
  } catch (e) {
    fb.style.color = '#fb7185';
    fb.textContent = 'Network error applying update.';
    btn.disabled = false;
    btn.textContent = 'Download & Restart';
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
      startBtn.disabled = !data.license.valid;
    }

    const p = data.progress || { current: 0, total: 0, percent: 0, eta: '--' };
    animateCounter('current', 'mCurrent', p.current || 0);
    animateCounter('total', 'mTotal', p.total || 0);
    animateCounter('pct', ['mPct', 'mPctRight'], p.percent || 0);
    document.getElementById('etaText').textContent = p.eta === 'Waiting to start...' ? '--' : (p.eta || '--');
    document.getElementById('progressText').textContent = (!data.is_running && data.status_alert)
      ? data.status_alert
      : (p.total > 0 ? `${p.current} of ${p.total} rows processed` : 'Ready to enrich');
    const frac = Math.max(0, Math.min(1, (Number(p.percent) || 0) / 100));
    document.getElementById('progressBar').style.transform = `scaleX(${frac})`;

    updateLiveStatusPill(data);
    syncLogs(data.logs || []);
    renderHistory(data.history || []);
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
setInterval(() => refreshS1Exports(false), 10000);
</script>
</body>
</html>
"""

class ThreadedHTTPServer(ThreadingMixIn, HTTPServer):
    daemon_threads = True

class RequestHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args): pass
    def _send_json(self, data, status=200):
        raw = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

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
            lp = os.path.join(BASE_DIR, "s2_icon.jpg.jpeg")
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
            target_df = None
            with state_lock:
                if state.get("current_df") is not None:
                    target_df = state["current_df"].copy()
                elif state.get("latest_df") is not None:
                    target_df = state["latest_df"].copy()
            if target_df is None:
                hist = sorted([fn for fn in os.listdir(EXCEL_DIR) if fn.endswith(".xlsx") and not fn.startswith("~$")], reverse=True)
                if hist:
                    target_df = pd.read_excel(os.path.join(EXCEL_DIR, hist[0]), dtype=str).fillna("")
            if target_df is None:
                self._send_json({"ok": False, "error": "No extracted rows available yet."}, 404)
                return
            target_df = ensure_seven_columns(target_df)
            lines = []
            for row_vals in target_df.itertuples(index=False):
                out_cells = []
                for idx_c, raw_v in enumerate(row_vals[:7]):
                    v = "" if raw_v is None else str(raw_v).strip()
                    if v.lower() == "nan":
                        v = ""
                    if idx_c == 3 and v:
                        v = "'" + _normalize_malaysian_ic(v)
                    elif idx_c in (5, 6) and v:
                        v = "'" + _normalize_malaysian_phone(v)
                    elif idx_c in (0, 1) and v and v.isdigit():
                        v = "'" + v
                    out_cells.append(v)
                lines.append("\t".join(out_cells))
            self._send_json({"ok": True, "tsv": "\n".join(lines), "count": len(lines)})
        elif parsed.path == "/api/s1_exports":
            self._send_json({"ok": True, "files": list_s1_exports()})
        elif parsed.path == "/api/status":
            history_files = []
            if os.path.exists(EXCEL_DIR):
                history_files = sorted([fn for fn in os.listdir(EXCEL_DIR) if fn.endswith(".xlsx") and not fn.startswith("~$")], reverse=True)
            self._send_json({
                "is_running": state["is_running"],
                "is_paused": state["is_paused"],
                "stop_requested": state["stop_requested"],
                "status_mode": state.get("status_mode", ""),
                "status_alert": state.get("status_alert", ""),
                "logs": list(state["logs"]),
                "progress": state["progress"],
                "license": verify_license(),
                "history": history_files,
                "uploaded_name": state.get("display_filename") or "",
                "version": _load_version_info().get("version", "1.0.0"),
            })
        elif parsed.path == "/api/check_update":
            self._send_json(check_for_update())
        elif parsed.path == "/api/download":
            filename = qs.get("file", [""])[0]
            safe_fn = os.path.basename(filename)
            filepath = os.path.join(EXCEL_DIR, safe_fn)
            if os.path.exists(filepath):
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
            if res["valid"] and DEVICE_ID not in OWNER_WHITELIST:
                with open(LICENSE_FILE, "w", encoding="utf-8") as f:
                    f.write(key_str)
            self._send_json(res)
        elif parsed.path == "/api/load_s1":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            target_path = None
            if body.get("latest"):
                exports = list_s1_exports(limit=1)
                if not exports:
                    self._send_json({"ok": False, "error": "No S1_*.xlsx exports found."}, 404)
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
            if not state["uploaded_filename"] or not os.path.exists(state["uploaded_filename"]):
                self._send_json({"ok": False, "error": "Please choose Excel file first."}, 400)
                return
            with state_lock:
                if state["is_running"]:
                    self._send_json({"ok": False, "error": "Already running."})
                    return
                state["is_running"] = True
                state["stop_requested"] = False
            threading.Thread(target=extraction_worker, args=(state["uploaded_filename"],), daemon=True).start()
            self._send_json({"ok": True})
        elif parsed.path == "/api/stop":
            play_ding()
            with state_lock:
                state["stop_requested"] = True
                state["is_running"] = False
                # Instantly save and open Excel on stop
                if state["current_output_file"] and state["current_df"] is not None:
                    try:
                        save_enriched_excel(state["current_df"], state["current_output_file"])
                        open_path_os(state["current_output_file"])
                        add_log(f"Stopped & opened: {os.path.basename(state['current_output_file'])}")
                    except Exception:
                        pass
            self._send_json({"ok": True})
        elif parsed.path == "/api/open_folder":
            open_path_os(EXCEL_DIR)
            self._send_json({"ok": True})
        elif parsed.path == "/api/apply_update":
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length).decode("utf-8")) if length > 0 else {}
            res = apply_engine_update(body.get("download_url", ""), body.get("version", ""))
            self._send_json(res, 200 if res.get("ok") else 400)
        else:
            self.send_error(404)

if __name__ == "__main__":
    server = ThreadedHTTPServer(("127.0.0.1", PORT), RequestHandler)
    _active_http_server[0] = server
    print(f"Enricher Server running on http://127.0.0.1:{PORT}", flush=True)
    server.serve_forever()
